#!/usr/bin/env python3
"""
Broken link crawler with Excel report.

Crawls every page on the starting site, checks every link it finds
(internal and external), and writes an .xlsx report.

Usage:
    python broken_link_crawler.py https://example.com
    python broken_link_crawler.py https://example.com -o report.xlsx --max-pages 500

Requires:
    pip install requests beautifulsoup4 openpyxl
"""
from __future__ import annotations

import argparse
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from datetime import datetime
from urllib.parse import urldefrag, urljoin, urlparse

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

SKIP_SCHEMES = ("mailto:", "tel:", "javascript:", "data:", "sms:", "callto:", "#")
# Statuses that usually mean "the site refused a bot", not "the link is dead".
BLOCKED_STATUSES = {401, 403, 429, 999}
# Errors that mean "the server was too slow or busy", not "the link is dead".
SLOW_ERRORS = {"Read timed out", "Connection timed out"}
# Retry these after a pause (seconds), since busy sites throttle bursts of requests.
RETRY_STATUSES = {429, 502, 503, 504}
RETRY_WAITS = (2, 5)
# After the crawl, timed-out links are re-checked one by one with these settings.
RECHECK_PAUSE = 1
RECHECK_TIMEOUT = 30
# Present as a regular desktop Chrome browser; many sites block obvious bot user agents.
USER_AGENT = ("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
              "(KHTML, like Gecko) Chrome/142.0.0.0 Safari/537.36")
BROWSER_HEADERS = {
    "User-Agent": USER_AGENT,
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,"
              "image/avif,image/webp,image/apng,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "Accept-Encoding": "gzip, deflate",
    "Upgrade-Insecure-Requests": "1",
    "Sec-Ch-Ua": '"Chromium";v="142", "Google Chrome";v="142", "Not_A Brand";v="99"',
    "Sec-Ch-Ua-Mobile": "?0",
    "Sec-Ch-Ua-Platform": '"macOS"',
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "none",
    "Sec-Fetch-User": "?1",
}


@dataclass
class Result:
    """Outcome of requesting one URL."""
    url: str
    status: int | None = None
    error: str = ""
    final_url: str = ""
    content_type: str = ""
    elapsed_ms: int = 0
    html: str | None = None  # only kept for internal HTML pages

    @property
    def verdict(self) -> str:
        if self.status is None:
            return "Blocked (check manually)" if self.error in SLOW_ERRORS else "Broken"
        if self.status in BLOCKED_STATUSES:
            return "Blocked (check manually)"
        if self.status >= 400:
            return "Broken"
        if self.final_url and self.final_url != self.url:
            return "Redirect"
        return "OK"


@dataclass
class LinkRef:
    """One <a href> occurrence: where it was found and where it points."""
    source: str
    target: str
    text: str


def host_key(url: str) -> str:
    host = (urlparse(url).hostname or "").lower()
    return host[4:] if host.startswith("www.") else host


def clean(url: str) -> str:
    return urldefrag(url.strip())[0]


class Crawler:
    def __init__(self, start_url: str, max_pages: int, workers: int,
                 timeout: float, delay: float, verify_tls: bool):
        self.start_url = clean(start_url)
        self.site = host_key(self.start_url)
        self.max_pages = max_pages
        self.workers = workers
        self.timeout = timeout
        self.delay = delay
        self.session = requests.Session()
        self.session.headers.update(BROWSER_HEADERS)
        self.session.verify = verify_tls
        adapter = requests.adapters.HTTPAdapter(pool_connections=workers, pool_maxsize=workers)
        self.session.mount("http://", adapter)
        self.session.mount("https://", adapter)

        self.results: dict[str, Result] = {}
        self.links: list[LinkRef] = []
        self.pages_crawled: list[str] = []
        self.hit_page_limit = False
        self.stop_requested = False  # set from another thread to end early
        self.phase = "Crawling pages"
        self.to_check_total = 0

    def is_internal(self, url: str) -> bool:
        return host_key(url) == self.site

    # ---- HTTP -----------------------------------------------------------
    def fetch(self, url: str, want_body: bool) -> Result | None:
        """GET internal pages (we need the HTML); HEAD externals, falling
        back to GET because many servers reject or mishandle HEAD."""
        if self.stop_requested:
            return None
        res = Result(url=url)
        if self.delay:
            time.sleep(self.delay)
        start = time.monotonic()
        try:
            r = self._request_with_retries(url, want_body)
            res.status = r.status_code
            res.final_url = clean(r.url)
            res.content_type = r.headers.get("Content-Type", "").split(";")[0].strip()
            # Only download the body when it is HTML on our own site.
            if want_body and "html" in res.content_type and self.is_internal(res.final_url):
                res.html = r.text
            r.close()
        except requests.exceptions.SSLError:
            res.error = "SSL certificate error"
        except requests.exceptions.ConnectTimeout:
            res.error = "Connection timed out"
        except requests.exceptions.ReadTimeout:
            res.error = "Read timed out"
        except requests.exceptions.TooManyRedirects:
            res.error = "Too many redirects"
        except requests.exceptions.ConnectionError as e:
            msg = str(e)
            res.error = ("DNS lookup failed" if "Name or service not known" in msg
                         or "getaddrinfo" in msg or "NameResolution" in msg
                         else "Connection failed")
        except requests.exceptions.RequestException as e:
            res.error = type(e).__name__
        res.elapsed_ms = int((time.monotonic() - start) * 1000)
        return res

    def _request(self, url: str, want_body: bool) -> requests.Response:
        if want_body:
            return self.session.get(url, timeout=self.timeout, allow_redirects=True, stream=True)
        r = self.session.head(url, timeout=self.timeout, allow_redirects=True)
        if r.status_code >= 400 or r.status_code == 204:
            r.close()
            r = self.session.get(url, timeout=self.timeout, allow_redirects=True, stream=True)
        return r

    def _request_with_retries(self, url: str, want_body: bool) -> requests.Response:
        """Busy sites often stall or throttle a burst of requests, so a
        timeout or 429/5xx gets retried after a pause before we give up."""
        for wait in (*RETRY_WAITS, None):
            try:
                r = self._request(url, want_body)
            except (requests.exceptions.Timeout, requests.exceptions.ConnectionError) as e:
                if wait is None or self.stop_requested or isinstance(e, requests.exceptions.SSLError):
                    raise
            else:
                if r.status_code not in RETRY_STATUSES or wait is None or self.stop_requested:
                    return r
                r.close()
            time.sleep(wait)

    # ---- HTML -----------------------------------------------------------
    def extract_links(self, page_url: str, html: str) -> list[LinkRef]:
        soup = BeautifulSoup(html, "html.parser")
        base_tag = soup.find("base", href=True)
        base = urljoin(page_url, base_tag["href"]) if base_tag else page_url
        found = []
        for a in soup.find_all("a", href=True):
            href = a["href"].strip()
            if not href or href.lower().startswith(SKIP_SCHEMES):
                continue
            target = clean(urljoin(base, href))
            if urlparse(target).scheme not in ("http", "https"):
                continue
            text = " ".join(a.get_text(" ", strip=True).split())
            if not text:
                img = a.find("img")
                text = f"[image] {img.get('alt', '')}".strip() if img else "[no text]"
            found.append(LinkRef(page_url, target, text[:200]))
        return found

    # ---- Crawl ----------------------------------------------------------
    def run(self) -> None:
        frontier = [self.start_url]
        queued = {self.start_url}
        external: set[str] = set()

        with ThreadPoolExecutor(max_workers=self.workers) as pool:
            # Phase 1: crawl internal pages breadth-first.
            while frontier and not self.stop_requested:
                room = self.max_pages - len(self.pages_crawled)
                if room <= 0:
                    self.hit_page_limit = True
                    break
                batch, frontier = frontier[:room], frontier[room:]
                next_level = []
                for res in pool.map(lambda u: self.fetch(u, want_body=True), batch):
                    if res is None:
                        continue
                    self.results[res.url] = res
                    self.pages_crawled.append(res.url)
                    self._progress(res)
                    if res.html is None:
                        continue
                    for link in self.extract_links(res.final_url or res.url, res.html):
                        link.source = res.url
                        self.links.append(link)
                        if link.target in queued or link.target in external:
                            continue
                        if self.is_internal(link.target):
                            queued.add(link.target)
                            next_level.append(link.target)
                        else:
                            external.add(link.target)
                    res.html = None  # free memory
                frontier.extend(next_level)

            # Internal links found but never fetched (page limit): check them
            # without crawling further, so the report is still complete.
            leftovers = [u for u in frontier if u not in self.results]
            to_check = leftovers + sorted(external)
            self.phase = "Checking external links"
            self.to_check_total = len(to_check)
            print(f"\nChecking {len(to_check)} remaining links "
                  f"({len(external)} external)...", file=sys.stderr)
            for res in pool.map(lambda u: self.fetch(u, want_body=False), to_check):
                if res is None:
                    continue
                self.results[res.url] = res
                self._progress(res)

        self._recheck_slow(queued)

    def _recheck_slow(self, queued: set[str]) -> None:
        """Busy sites stall when hit with many parallel requests, so links
        that timed out get one more try, one at a time, gently paced."""
        slow = [u for u, r in self.results.items()
                if r.error in SLOW_ERRORS or r.status in RETRY_STATUSES]
        if not slow or self.stop_requested:
            return
        crawled = set(self.pages_crawled)
        normal_timeout = self.timeout
        self.timeout = max(normal_timeout, RECHECK_TIMEOUT)
        print(f"\nRe-checking {len(slow)} slow links one at a time...", file=sys.stderr)
        try:
            while slow and not self.stop_requested:
                url = slow.pop(0)
                self.phase = f"Re-checking slow links ({len(slow)} left)"
                time.sleep(RECHECK_PAUSE)
                res = self.fetch(url, want_body=url in crawled)
                if res is None:
                    break
                self.results[url] = res
                self._progress(res)
                if res.html is None:
                    continue
                # A page that failed during the crawl had its links skipped;
                # record them now and check any we have not seen yet.
                for link in self.extract_links(res.final_url or url, res.html):
                    link.source = url
                    self.links.append(link)
                    if link.target not in self.results and link.target not in queued:
                        queued.add(link.target)
                        slow.append(link.target)
                res.html = None
        finally:
            self.timeout = normal_timeout

    def _progress(self, res: Result) -> None:
        mark = res.status if res.status is not None else res.error
        print(f"[{len(self.results):>5}] {mark}  {res.url}", file=sys.stderr)


# ---- Excel report -------------------------------------------------------
HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")
FILLS = {
    "Broken": PatternFill("solid", fgColor="F8CBAD"),
    "Blocked (check manually)": PatternFill("solid", fgColor="FFE699"),
    "Redirect": PatternFill("solid", fgColor="DDEBF7"),
}


def write_sheet(ws, headers, rows, widths, verdict_col=None):
    ws.append(headers)
    for cell in ws[1]:
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(vertical="center")
    for row in rows:
        ws.append(row)
        if verdict_col is not None:
            fill = FILLS.get(row[verdict_col])
            if fill:
                ws.cell(row=ws.max_row, column=verdict_col + 1).fill = fill
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions


def build_report(c: Crawler, path: str, started: datetime, duration: float) -> dict:
    def link_row(l: LinkRef):
        r = c.results.get(l.target)
        if r is None:
            return None
        return [
            r.verdict,
            l.target,
            r.status if r.status is not None else "",
            r.error,
            l.source,
            l.text,
            "Internal" if c.is_internal(l.target) else "External",
            r.final_url if r.final_url != r.url else "",
        ]

    # De-duplicate identical (source, target) pairs, keeping the first text.
    seen, rows = set(), []
    for l in c.links:
        key = (l.source, l.target)
        if key in seen:
            continue
        seen.add(key)
        row = link_row(l)
        if row:
            rows.append(row)

    order = {"Broken": 0, "Blocked (check manually)": 1, "Redirect": 2, "OK": 3}
    rows.sort(key=lambda r: (order[r[0]], r[1], r[4]))
    problems = [r for r in rows if r[0] in ("Broken", "Blocked (check manually)")]

    counts = {k: 0 for k in order}
    for r in c.results.values():
        counts[r.verdict] += 1
    broken_urls = {r[1] for r in rows if r[0] == "Broken"}
    pages_affected = {r[4] for r in rows if r[0] == "Broken"}
    # The start URL itself has no referring link; surface it if it failed.
    start_res = c.results.get(c.start_url)
    if start_res and start_res.verdict == "Broken":
        problems.insert(0, ["Broken", c.start_url, start_res.status or "", start_res.error,
                            "(start URL)", "", "Internal", ""])
        broken_urls.add(c.start_url)

    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    summary = [
        ("Broken link report", ""),
        ("Site", c.start_url),
        ("Run at", started.strftime("%Y-%m-%d %H:%M")),
        ("Duration (seconds)", round(duration, 1)),
        ("", ""),
        ("Pages crawled", len(c.pages_crawled)),
        ("Unique URLs checked", len(c.results)),
        ("Link occurrences", len(rows)),
        ("", ""),
        ("Broken URLs (unique)", len(broken_urls)),
        ("Pages containing a broken link", len(pages_affected)),
        ("Blocked - check manually (unique)", counts["Blocked (check manually)"]),
        ("Redirected (unique)", counts["Redirect"]),
        ("OK (unique)", counts["OK"]),
    ]
    if c.hit_page_limit:
        summary += [("", ""), ("Note", f"Stopped crawling at the {c.max_pages}-page limit; "
                                       "raise --max-pages for full coverage.")]
    for row in summary:
        ws.append(row)
    ws["A1"].font = Font(bold=True, size=14)
    for r in range(2, ws.max_row + 1):
        ws.cell(row=r, column=1).font = Font(bold=True)
        ws.cell(row=r, column=2).alignment = Alignment(horizontal="left")
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 70

    headers = ["Result", "Link URL", "HTTP status", "Error", "Found on page",
               "Link text", "Type", "Redirects to"]
    widths = [24, 60, 12, 24, 60, 40, 10, 60]
    write_sheet(wb.create_sheet("Broken links"), headers, problems, widths, verdict_col=0)
    write_sheet(wb.create_sheet("All links"), headers, rows, widths, verdict_col=0)

    page_rows = []
    for u in c.pages_crawled:
        r = c.results[u]
        page_rows.append([u, r.status if r.status is not None else "", r.verdict,
                          r.content_type, r.elapsed_ms, r.error])
    write_sheet(wb.create_sheet("Pages crawled"),
                ["Page URL", "HTTP status", "Result", "Content type", "Response (ms)", "Error"],
                page_rows, [70, 12, 24, 24, 14, 24], verdict_col=2)

    wb.save(path)
    return {"broken": len(broken_urls), "blocked": counts["Blocked (check manually)"],
            "pages": len(c.pages_crawled), "urls": len(c.results)}


def main() -> int:
    p = argparse.ArgumentParser(description="Crawl a site and export a broken link report to Excel.")
    p.add_argument("url", help="Start URL, e.g. https://example.com")
    p.add_argument("-o", "--output", help="Output .xlsx path (default: broken-links-<host>-<date>.xlsx)")
    p.add_argument("--max-pages", type=int, default=500, help="Max internal pages to crawl (default 500)")
    p.add_argument("--workers", type=int, default=8, help="Concurrent requests (default 8)")
    p.add_argument("--timeout", type=float, default=15, help="Per-request timeout in seconds (default 15)")
    p.add_argument("--delay", type=float, default=0, help="Pause before each request, per worker, in seconds")
    p.add_argument("--insecure", action="store_true", help="Skip TLS certificate verification (e.g. local DDEV sites)")
    args = p.parse_args()

    url = args.url if "://" in args.url else "https://" + args.url
    if args.insecure:
        import urllib3
        urllib3.disable_warnings()

    started = datetime.now()
    out = args.output or f"broken-links-{host_key(url) or 'site'}-{started:%Y%m%d-%H%M}.xlsx"
    crawler = Crawler(url, args.max_pages, args.workers, args.timeout, args.delay, not args.insecure)

    t0 = time.monotonic()
    try:
        crawler.run()
    except KeyboardInterrupt:
        print("\nInterrupted - writing a partial report.", file=sys.stderr)
    stats = build_report(crawler, out, started, time.monotonic() - t0)

    print(f"\nPages crawled: {stats['pages']}   URLs checked: {stats['urls']}")
    print(f"Broken: {stats['broken']}   Blocked (check manually): {stats['blocked']}")
    print(f"Report: {out}")
    return 1 if stats["broken"] else 0


if __name__ == "__main__":
    sys.exit(main())
