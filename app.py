#!/usr/bin/env python3
"""
Web UI for the broken link crawler.

    pip install flask requests beautifulsoup4 openpyxl
    python app.py
    -> open http://127.0.0.1:5000

The crawl runs in a background thread; the page polls for progress and
offers the Excel report for download when the crawl finishes or is stopped.
Keep this file next to broken_link_crawler.py.
"""
from __future__ import annotations

import argparse
import os
import tempfile
import threading
import time
import uuid
from datetime import datetime

from flask import Flask, abort, jsonify, request, send_file

from broken_link_crawler import Crawler, build_report, host_key

app = Flask(__name__)
JOBS: dict[str, "Job"] = {}
REPORT_DIR = tempfile.mkdtemp(prefix="broken-links-")
PROBLEM = ("Broken", "Blocked (check manually)")


class Job:
    def __init__(self, url: str, max_pages: int, workers: int, insecure: bool):
        self.id = uuid.uuid4().hex[:12]
        self.started = datetime.now()
        self.t0 = time.monotonic()
        self.duration = 0.0
        self.state = "running"  # running | done | stopped | error
        self.error = ""
        self.crawler = Crawler(url, max_pages, workers, timeout=15, delay=0,
                               verify_tls=not insecure)
        self.filename = f"broken-links-{host_key(url) or 'site'}-{self.started:%Y%m%d-%H%M}.xlsx"
        self.path = os.path.join(REPORT_DIR, f"{self.id}.xlsx")
        self.stats: dict = {}
        threading.Thread(target=self._run, daemon=True).start()

    def _run(self) -> None:
        try:
            self.crawler.run()
            self.duration = time.monotonic() - self.t0
            self.stats = build_report(self.crawler, self.path, self.started, self.duration)
            self.state = "stopped" if self.crawler.stop_requested else "done"
        except Exception as e:  # surface it in the UI rather than dying silently
            self.duration = time.monotonic() - self.t0
            self.error = f"{type(e).__name__}: {e}"
            self.state = "error"

    def snapshot(self) -> dict:
        c = self.crawler
        results = dict(c.results)          # copies: the crawl thread keeps writing
        links = list(c.links)
        counts = {"Broken": 0, "Blocked (check manually)": 0, "Redirect": 0, "OK": 0}
        for r in results.values():
            counts[r.verdict] += 1

        problems, seen = [], set()
        for l in links:
            r = results.get(l.target)
            if r is None or r.verdict not in PROBLEM or (l.source, l.target) in seen:
                continue
            seen.add((l.source, l.target))
            problems.append({
                "result": r.verdict, "url": l.target,
                "status": r.status if r.status is not None else r.error,
                "source": l.source, "text": l.text,
                "type": "Internal" if c.is_internal(l.target) else "External",
            })
        problems.sort(key=lambda p: (p["result"] != "Broken", p["url"], p["source"]))

        return {
            "id": self.id, "state": self.state, "error": self.error,
            "phase": c.phase, "site": c.start_url,
            "pages": len(c.pages_crawled), "max_pages": c.max_pages,
            "checked": len(results), "links_found": len(links),
            "to_check_total": c.to_check_total,
            "broken": counts["Broken"], "blocked": counts["Blocked (check manually)"],
            "redirects": counts["Redirect"], "ok": counts["OK"],
            "elapsed": round(self.duration or time.monotonic() - self.t0),
            "hit_page_limit": c.hit_page_limit,
            "problems_total": len(problems), "problems": problems[:500],
            "filename": self.filename,
        }


@app.get("/")
def index():
    return PAGE


@app.post("/api/start")
def start():
    data = request.get_json(force=True, silent=True) or {}
    url = (data.get("url") or "").strip()
    if not url:
        return jsonify(error="Enter a URL to crawl."), 400
    if "://" not in url:
        url = "https://" + url
    if not url.lower().startswith(("http://", "https://")) or not host_key(url):
        return jsonify(error="That doesn't look like a valid http(s) URL."), 400
    try:
        max_pages = max(1, min(int(data.get("max_pages") or 500), 50000))
        workers = max(1, min(int(data.get("workers") or 8), 32))
    except (TypeError, ValueError):
        return jsonify(error="Max pages and workers must be numbers."), 400
    job = Job(url, max_pages, workers, bool(data.get("insecure")))
    JOBS[job.id] = job
    return jsonify(id=job.id)


def get_job(job_id: str) -> Job:
    job = JOBS.get(job_id)
    if job is None:
        abort(404)
    return job


@app.get("/api/status/<job_id>")
def status(job_id):
    return jsonify(get_job(job_id).snapshot())


@app.post("/api/stop/<job_id>")
def stop(job_id):
    get_job(job_id).crawler.stop_requested = True
    return jsonify(ok=True)


@app.get("/api/download/<job_id>")
def download(job_id):
    job = get_job(job_id)
    if job.state not in ("done", "stopped") or not os.path.exists(job.path):
        abort(404)
    return send_file(job.path, as_attachment=True, download_name=job.filename)


PAGE = r"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Broken Link Crawler</title>
<style>
  :root { --ink:#16202e; --muted:#5d6b7e; --line:#dde3ea; --bg:#f5f7fa; --card:#fff;
          --accent:#1f4e8c; --bad:#b3261e; --bad-bg:#fbe9e7; --warn:#8a6100; --warn-bg:#fff4d1; --ok:#1b6e3c; }
  * { box-sizing:border-box; }
  body { margin:0; font:15px/1.5 system-ui,-apple-system,"Segoe UI",sans-serif; color:var(--ink); background:var(--bg); }
  main { max-width:1100px; margin:0 auto; padding:32px 20px 60px; }
  h1 { font-size:22px; margin:0 0 4px; }
  .sub { color:var(--muted); margin:0 0 24px; }
  .card { background:var(--card); border:1px solid var(--line); border-radius:10px; padding:20px; margin-bottom:18px; }
  form { display:grid; grid-template-columns:1fr 120px 110px; gap:12px; align-items:end; }
  label { display:block; font-size:12px; font-weight:600; color:var(--muted); margin-bottom:4px; }
  input[type=text], input[type=number] { width:100%; padding:9px 11px; border:1px solid #c4ccd6; border-radius:7px; font:inherit; }
  input:focus-visible, button:focus-visible, a:focus-visible { outline:2px solid var(--accent); outline-offset:2px; }
  .row2 { grid-column:1/-1; display:flex; gap:12px; align-items:center; flex-wrap:wrap; }
  .check { display:flex; gap:7px; align-items:center; color:var(--muted); font-size:13px; margin-right:auto; }
  .check label { margin:0; font-weight:400; font-size:13px; }
  button, .btn { font:inherit; font-weight:600; padding:9px 18px; border-radius:7px; border:1px solid transparent; cursor:pointer; text-decoration:none; display:inline-block; }
  .primary { background:var(--accent); color:#fff; }
  .ghost { background:#fff; border-color:#c4ccd6; color:var(--ink); }
  .dl { background:var(--ok); color:#fff; }
  button:disabled { opacity:.5; cursor:not-allowed; }
  .msg { color:var(--bad); font-size:13px; min-height:1em; margin:8px 0 0; }
  .statusline { display:flex; gap:10px; align-items:center; margin-bottom:10px; flex-wrap:wrap; }
  .statusline strong { font-size:15px; }
  .statusline .site { color:var(--muted); overflow-wrap:anywhere; }
  .bar { height:8px; background:#e6ebf1; border-radius:4px; overflow:hidden; margin-bottom:16px; }
  .bar > div { height:100%; width:0; background:var(--accent); transition:width .4s; }
  .stats { display:grid; grid-template-columns:repeat(6,1fr); gap:10px; }
  .stat { border:1px solid var(--line); border-radius:8px; padding:10px 12px; }
  .stat b { display:block; font-size:22px; font-variant-numeric:tabular-nums; }
  .stat span { font-size:12px; color:var(--muted); }
  .stat.bad b { color:var(--bad); } .stat.warn b { color:var(--warn); }
  .note { font-size:13px; color:var(--muted); margin:12px 0 0; }
  .tablehead { display:flex; justify-content:space-between; align-items:center; gap:12px; margin-bottom:10px; flex-wrap:wrap; }
  h2 { font-size:16px; margin:0; }
  .scroll { overflow-x:auto; }
  table { width:100%; border-collapse:collapse; font-size:13px; }
  th { text-align:left; font-size:12px; color:var(--muted); border-bottom:1px solid var(--line); padding:6px 8px; white-space:nowrap; }
  td { border-bottom:1px solid #eef1f5; padding:7px 8px; vertical-align:top; overflow-wrap:anywhere; }
  td a { color:var(--accent); }
  .pill { display:inline-block; padding:1px 8px; border-radius:10px; font-size:12px; font-weight:600; white-space:nowrap; }
  .pill.Broken { background:var(--bad-bg); color:var(--bad); }
  .pill.Blocked { background:var(--warn-bg); color:var(--warn); }
  .empty { color:var(--muted); padding:18px 8px; }
  [hidden] { display:none !important; }
  @media (max-width:760px) { form { grid-template-columns:1fr 1fr; } form > div:first-child { grid-column:1/-1; } .stats { grid-template-columns:repeat(3,1fr); } }
</style>
</head>
<body>
<main>
  <h1>Broken Link Crawler</h1>
  <p class="sub">Crawls every page on a site, checks internal and external links, and exports an Excel report.</p>

  <section class="card">
    <form id="form">
      <div><label for="url">Site URL</label><input type="text" id="url" placeholder="https://example.com" autocomplete="url" required></div>
      <div><label for="max">Max pages</label><input type="number" id="max" value="500" min="1" max="50000"></div>
      <div><label for="workers">Workers</label><input type="number" id="workers" value="8" min="1" max="32"></div>
      <div class="row2">
        <div class="check"><input type="checkbox" id="insecure"><label for="insecure">Skip TLS certificate check (local DDEV sites)</label></div>
        <button type="button" class="ghost" id="stop" hidden>Stop</button>
        <button type="submit" class="primary" id="start">Start crawl</button>
      </div>
    </form>
    <p class="msg" id="msg" role="alert"></p>
  </section>

  <section class="card" id="progress" hidden>
    <div class="statusline"><strong id="phase"></strong><span class="site" id="site"></span></div>
    <div class="bar"><div id="bar"></div></div>
    <div class="stats">
      <div class="stat"><b id="s-pages">0</b><span>Pages crawled</span></div>
      <div class="stat"><b id="s-checked">0</b><span>URLs checked</span></div>
      <div class="stat bad"><b id="s-broken">0</b><span>Broken</span></div>
      <div class="stat warn"><b id="s-blocked">0</b><span>Blocked</span></div>
      <div class="stat"><b id="s-redirects">0</b><span>Redirects</span></div>
      <div class="stat"><b id="s-elapsed">0s</b><span>Elapsed</span></div>
    </div>
    <p class="note" id="note" hidden></p>
  </section>

  <section class="card" id="results" hidden>
    <div class="tablehead">
      <h2 id="rtitle">Broken links</h2>
      <a class="btn dl" id="download" hidden>Download Excel report</a>
    </div>
    <div class="scroll">
      <table>
        <thead><tr><th>Result</th><th>Status</th><th>Link URL</th><th>Found on page</th><th>Link text</th><th>Type</th></tr></thead>
        <tbody id="rows"></tbody>
      </table>
      <p class="empty" id="empty">No broken links found so far.</p>
    </div>
  </section>
</main>

<script>
const $ = id => document.getElementById(id);
let jobId = null, timer = null;

$('form').addEventListener('submit', async e => {
  e.preventDefault();
  $('msg').textContent = '';
  const res = await fetch('/api/start', { method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify({ url:$('url').value, max_pages:$('max').value, workers:$('workers').value, insecure:$('insecure').checked }) });
  const data = await res.json();
  if (!res.ok) { $('msg').textContent = data.error || 'Could not start the crawl.'; return; }
  jobId = data.id;
  setRunning(true);
  $('progress').hidden = false; $('results').hidden = false; $('download').hidden = true;
  poll(); timer = setInterval(poll, 1000);
});

$('stop').addEventListener('click', async () => {
  $('stop').disabled = true; $('stop').textContent = 'Stopping…';
  await fetch('/api/stop/' + jobId, { method:'POST' });
});

function setRunning(on) {
  $('start').disabled = on; $('stop').hidden = !on;
  $('stop').disabled = false; $('stop').textContent = 'Stop';
}

function link(url) {
  const a = document.createElement('a');
  a.href = url; a.textContent = url; a.target = '_blank'; a.rel = 'noopener noreferrer';
  return a;
}
function cell(content) {
  const td = document.createElement('td');
  if (content instanceof Node) td.appendChild(content); else td.textContent = content ?? '';
  return td;
}

async function poll() {
  let s;
  try { s = await (await fetch('/api/status/' + jobId)).json(); }
  catch { $('msg').textContent = 'Lost contact with the crawler. Is app.py still running?'; return; }

  const running = s.state === 'running';
  $('phase').textContent = { running: s.phase + '…', done:'Finished', stopped:'Stopped early', error:'Failed' }[s.state];
  $('site').textContent = s.site;
  $('s-pages').textContent = s.pages; $('s-checked').textContent = s.checked;
  $('s-broken').textContent = s.broken; $('s-blocked').textContent = s.blocked;
  $('s-redirects').textContent = s.redirects;
  $('s-elapsed').textContent = s.elapsed < 60 ? s.elapsed + 's' : Math.floor(s.elapsed/60) + 'm ' + (s.elapsed%60) + 's';

  // The total isn't known until crawling ends, so the first phase fills to
  // 50% against the page limit at most; link checking fills the rest.
  let pct = 100;
  if (running) {
    pct = s.to_check_total
      ? 50 + 50 * Math.min(1, (s.checked - s.pages) / s.to_check_total)
      : Math.min(48, 50 * s.pages / s.max_pages + 3);
  }
  $('bar').style.width = pct + '%';

  const notes = [];
  if (s.hit_page_limit) notes.push('Stopped crawling at the ' + s.max_pages + '-page limit. Raise "Max pages" for full coverage.');
  if (s.blocked) notes.push('"Blocked" links returned 401/403/429 or kept timing out after retries, which usually means the site refused or throttled an automated check. Open them by hand.');
  if (s.state === 'error') notes.push(s.error);
  if (s.state === 'stopped') notes.push('The report covers only what was checked before stopping.');
  $('note').hidden = !notes.length; $('note').textContent = notes.join(' ');

  $('rtitle').textContent = 'Broken links (' + s.problems_total + ')' +
    (s.problems_total > s.problems.length ? ', showing first ' + s.problems.length : '');
  const rows = $('rows'); rows.replaceChildren();
  for (const p of s.problems) {
    const tr = document.createElement('tr');
    const pill = document.createElement('span');
    pill.className = 'pill ' + (p.result === 'Broken' ? 'Broken' : 'Blocked');
    pill.textContent = p.result === 'Broken' ? 'Broken' : 'Blocked';
    tr.append(cell(pill), cell(String(p.status)), cell(link(p.url)), cell(link(p.source)), cell(p.text), cell(p.type));
    rows.appendChild(tr);
  }
  $('empty').hidden = s.problems.length > 0;
  $('empty').textContent = running ? 'No broken links found so far.' : 'No broken links found.';

  if (!running) {
    clearInterval(timer); setRunning(false);
    if (s.state !== 'error') { $('download').href = '/api/download/' + jobId; $('download').hidden = false; }
  }
}
</script>
</body>
</html>
"""


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Broken link crawler web UI")
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--port", type=int, default=5000)
    args = ap.parse_args()
    print(f"Open http://{args.host}:{args.port} in your browser (Ctrl+C to quit)")
    app.run(host=args.host, port=args.port, threaded=True)
