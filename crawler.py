"""
crawler.py
==========
BFS web crawler that starts from a seed URL and follows internal links up to
a configurable depth.

Responsibilities
----------------
- Fetch pages with a polite delay (configurable, default 1 s)
- Respect <meta name="robots" content="noindex/nofollow"> hints
- Extract all same-domain anchor hrefs
- Return a list of PageResult objects ordered by discovery sequence

License-safe dependencies
--------------------------
- requests       (Apache 2.0)
- beautifulsoup4 (MIT)
- lxml           (BSD)        — used as the BS4 HTML parser
"""

from __future__ import annotations

import logging
import time
import urllib.robotparser
from collections import deque
from dataclasses import dataclass, field
from typing import List, Optional, Set
from urllib.parse import urljoin, urlparse, urldefrag

import requests
from bs4 import BeautifulSoup

logger = logging.getLogger(__name__)

# ── Constants ──────────────────────────────────────────────────────────────────

DEFAULT_DELAY_SEC   = 1.0          # polite crawl delay between requests
DEFAULT_TIMEOUT_SEC = 15           # per-request timeout
MAX_CONTENT_BYTES   = 5 * 1024 * 1024  # skip pages > 5 MB

SKIP_EXTENSIONS = {
    ".pdf", ".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp",
    ".mp4", ".mp3", ".wav", ".zip", ".tar", ".gz", ".exe",
    ".css", ".js", ".ico",
}

USER_AGENT = (
    "WebCrawlerRAG/1.0 (+https://github.com/local/webcrawler-rag; "
    "educational-use-only)"
)


# ── Data model ─────────────────────────────────────────────────────────────────

@dataclass
class PageResult:
    """Holds the raw data for a single crawled page."""

    url:         str
    depth:       int
    title:       str               = ""
    raw_html:    str               = ""
    plain_text:  str               = ""
    meta_desc:   str               = ""
    status_code: Optional[int]     = None
    error:       Optional[str]     = None
    child_urls:  List[str]         = field(default_factory=list)


# ── Helpers ────────────────────────────────────────────────────────────────────

def _normalise_url(url: str, base: str = "") -> Optional[str]:
    """
    Resolve relative → absolute, strip fragment, normalise trailing slash.
    Returns None if the URL should be skipped.
    """
    try:
        full, _ = urldefrag(urljoin(base, url))
        parsed  = urlparse(full)

        # must be http / https
        if parsed.scheme not in ("http", "https"):
            return None

        # skip binary / asset extensions
        path_lower = parsed.path.lower()
        if any(path_lower.endswith(ext) for ext in SKIP_EXTENSIONS):
            return None

        return full.rstrip("/") or full
    except Exception:
        return None


def _same_domain(url: str, base_domain: str) -> bool:
    """True if *url* belongs to the same registered domain as *base_domain*."""
    host = urlparse(url).netloc.lower()
    base = base_domain.lower()
    # allow subdomains: 'docs.example.com' ⊆ 'example.com'
    return host == base or host.endswith("." + base)


def _extract_base_domain(url: str) -> str:
    return urlparse(url).netloc.lower()


def _build_robots_parser(base_url: str, session: requests.Session) -> urllib.robotparser.RobotFileParser:
    """Fetch and parse robots.txt for the given origin."""
    parsed   = urlparse(base_url)
    robots_url = f"{parsed.scheme}://{parsed.netloc}/robots.txt"
    rp = urllib.robotparser.RobotFileParser(url=robots_url)
    try:
        resp = session.get(robots_url, timeout=DEFAULT_TIMEOUT_SEC, headers={"User-Agent": USER_AGENT})
        if resp.status_code == 200:
            rp.parse(resp.text.splitlines())
            logger.debug("robots.txt loaded from %s", robots_url)
        else:
            rp.allow_all = True
    except Exception:
        rp.allow_all = True
    return rp


def _extract_page_data(
    url: str,
    html: str,
    link_text_filter: Optional[str] = None,
) -> tuple[str, str, str, List[str]]:
    """
    Parse HTML with BS4 and return (title, plain_text, meta_description, hrefs).
    Removes script / style / nav / footer / header noise from body text.

    Parameters
    ----------
    url : str
        Absolute URL of the page being parsed (used to resolve relative hrefs).
    html : str
        Raw HTML source of the page.
    link_text_filter : str, optional
        When provided, only ``<a>`` tags whose **visible text** contains this
        string (case-insensitive substring match) are included in the returned
        ``hrefs`` list.  Useful for restricting the crawl to links that belong
        to a specific button or navigation tab (e.g. ``"Explore Programs"``).
    """
    soup = BeautifulSoup(html, "lxml")

    # ── title ──
    title_tag = soup.find("title")
    title = title_tag.get_text(strip=True) if title_tag else urlparse(url).path or url

    # ── meta description ──
    meta_desc = ""
    meta_tag = soup.find("meta", attrs={"name": lambda n: n and n.lower() == "description"})
    if meta_tag and meta_tag.get("content"):
        meta_desc = meta_tag["content"].strip()

    # ── plain text — remove noisy tags ──
    for tag in soup(["script", "style", "nav", "footer", "header",
                      "aside", "form", "noscript", "iframe"]):
        tag.decompose()

    body = soup.find("body") or soup
    plain_text = " ".join(body.get_text(separator=" ", strip=True).split())

    # ── href links ──
    # Normalise filter: collapse internal whitespace, lowercase, strip trailing 's'
    # so "Explore Programs" matches "Explore  Program", "Explore Program", etc.
    if link_text_filter:
        filter_lower = " ".join(link_text_filter.lower().split())
        # Build a list of filter variants to try (singular/plural tolerance)
        _filter_variants = {filter_lower, filter_lower.rstrip("s")}
    else:
        filter_lower     = None
        _filter_variants = set()

    def _text_matches(candidate: str) -> bool:
        """Return True if any filter variant is a substring of the normalised candidate."""
        norm = " ".join(candidate.lower().split())
        return any(v in norm for v in _filter_variants)

    hrefs: List[str] = []
    for a_tag in soup.find_all("a", href=True):
        # Apply anchor-text filter when requested
        if filter_lower is not None:
            anchor_text = a_tag.get_text(separator=" ", strip=True)
            # Also check title / aria-label attributes for icon-only buttons
            aria_label  = (a_tag.get("aria-label") or "")
            tag_title   = (a_tag.get("title") or "")
            if not (_text_matches(anchor_text)
                    or _text_matches(aria_label)
                    or _text_matches(tag_title)):
                continue  # skip links that don't match the requested text

        norm = _normalise_url(a_tag["href"], base=url)
        if norm:
            hrefs.append(norm)

    # ── check meta robots nofollow ──
    robots_meta = soup.find("meta", attrs={"name": lambda n: n and n.lower() == "robots"})
    if robots_meta:
        content = (robots_meta.get("content") or "").lower()
        if "nofollow" in content:
            hrefs = []          # honour nofollow
        # note: noindex is handled by caller

    return title, plain_text, meta_desc, hrefs


def _is_noindex(html: str) -> bool:
    """Return True if the page has <meta name='robots' content='...noindex...'>."""
    soup = BeautifulSoup(html, "lxml")
    tag  = soup.find("meta", attrs={"name": lambda n: n and n.lower() == "robots"})
    if tag:
        return "noindex" in (tag.get("content") or "").lower()
    return False


# ── Main crawler ───────────────────────────────────────────────────────────────

class WebCrawler:
    """
    BFS crawler parameterised by seed URL and max depth.

    Usage::

        crawler = WebCrawler(seed_url="https://example.com", max_depth=2)
        results = crawler.crawl()

        # Only follow links whose anchor text contains "Explore Programs"
        crawler = WebCrawler(
            seed_url="https://example.com",
            max_depth=3,
            link_text_filter="Explore Programs",
        )
        results = crawler.crawl()
    """

    def __init__(
        self,
        seed_url:    str,
        max_depth:   int   = 2,
        delay_sec:   float = DEFAULT_DELAY_SEC,
        timeout_sec: int   = DEFAULT_TIMEOUT_SEC,
        same_domain_only: bool = True,
        link_text_filter: Optional[str] = None,
        section_links_only: bool = False,
    ):
        self.seed_url           = _normalise_url(seed_url, base=seed_url) or seed_url
        self.max_depth          = max(0, int(max_depth))
        self.delay_sec          = max(0.0, float(delay_sec))
        self.timeout_sec        = int(timeout_sec)
        self.same_domain_only   = same_domain_only
        self.link_text_filter   = link_text_filter.strip() if link_text_filter else None
        self.section_links_only = section_links_only
        self.base_domain        = _extract_base_domain(self.seed_url)

        self._session = requests.Session()
        self._session.headers.update({"User-Agent": USER_AGENT})

        self._visited:  Set[str]       = set()
        self._results:  List[PageResult] = []
        self._rp:       urllib.robotparser.RobotFileParser = _build_robots_parser(
            self.seed_url, self._session
        )

    # ── Public API ─────────────────────────────────────────────────────────────

    def crawl(self) -> List[PageResult]:
        """
        Execute the crawl and return an ordered list of PageResult objects.
        Pages with errors are still included (with error set) for transparency.

        Two modes
        ---------
        Normal BFS (``section_links_only=False``)
            Standard breadth-first crawl up to ``max_depth``.  At every depth,
            only links whose anchor text matches ``link_text_filter`` (if set)
            are enqueued.

        Section-links-only (``section_links_only=True``)
            1. Fetch the seed page (depth 0).
            2. Collect every link on that page whose anchor text matches
               ``link_text_filter`` (all links if filter is not set).
               This is the "catalogue" pass — it captures every program link
               visible under a button/section on the homepage.
            3. Fetch each of those pages exactly once (depth 1).
               No further recursion is performed.
            Use this to scrape every individual program page linked from a
            category section such as "Explore Programs".
        """
        logger.info(
            "Starting crawl: seed=%s  max_depth=%d  link_text_filter=%r  section_links_only=%s",
            self.seed_url, self.max_depth, self.link_text_filter, self.section_links_only,
        )

        if self.section_links_only:
            return self._crawl_section_links()
        return self._crawl_bfs()

    def _crawl_bfs(self) -> List[PageResult]:
        """Standard BFS crawl up to max_depth."""
        queue: deque[tuple[str, int]] = deque([(self.seed_url, 0)])
        self._visited.add(self.seed_url)

        while queue:
            url, depth = queue.popleft()
            result = self._fetch_page(url, depth)
            self._results.append(result)

            # enqueue children only if we haven't reached max depth
            if depth < self.max_depth and not result.error:
                for child_url in result.child_urls:
                    if child_url not in self._visited:
                        if self.same_domain_only and not _same_domain(child_url, self.base_domain):
                            continue
                        self._visited.add(child_url)
                        queue.append((child_url, depth + 1))

            # polite delay
            if queue:
                time.sleep(self.delay_sec)

        logger.info("Crawl complete: %d pages fetched", len(self._results))
        return self._results

    def _crawl_section_links(self) -> List[PageResult]:
        """
        Fetch seed page → collect all matched links → fetch each linked page once.

        The seed page result is NOT included in the returned list (it is a
        navigation page, not a content page).  Only the linked program/content
        pages are returned.
        """
        # ── Step A: fetch seed to discover program links ──────────────────────
        logger.info("[section-links] Fetching seed page to discover links: %s", self.seed_url)
        self._visited.add(self.seed_url)
        seed_result = self._fetch_page(self.seed_url, depth=0)

        # Collect unique program URLs from the seed page
        program_urls: List[str] = []
        seen_prog: set[str] = set()
        for child_url in seed_result.child_urls:
            if child_url in seen_prog:
                continue
            if self.same_domain_only and not _same_domain(child_url, self.base_domain):
                continue
            seen_prog.add(child_url)
            program_urls.append(child_url)

        logger.info(
            "[section-links] Found %d unique program links on seed page (filter=%r)",
            len(program_urls), self.link_text_filter,
        )

        if not program_urls:
            logger.warning("[section-links] No matching links found — returning seed page only.")
            return [seed_result]

        # ── Step B: fetch each program page ────────────────────────────────────
        for prog_url in program_urls:
            if prog_url in self._visited:
                continue
            self._visited.add(prog_url)
            time.sleep(self.delay_sec)
            result = self._fetch_page(prog_url, depth=1)
            self._results.append(result)

        logger.info("[section-links] Crawl complete: %d program pages fetched", len(self._results))
        return self._results

    # ── Private helpers ────────────────────────────────────────────────────────

    def _fetch_page(self, url: str, depth: int) -> PageResult:
        """Fetch a single URL and return a populated PageResult."""
        logger.info("[depth=%d] Fetching: %s", depth, url)
        result = PageResult(url=url, depth=depth)

        # ── robots.txt check ──
        if not self._rp.can_fetch(USER_AGENT, url):
            result.error = "Blocked by robots.txt"
            logger.debug("Skipped (robots.txt): %s", url)
            return result

        try:
            resp = self._session.get(
                url,
                timeout=self.timeout_sec,
                stream=True,
                allow_redirects=True,
            )
            result.status_code = resp.status_code
            resp.raise_for_status()

            content_type = resp.headers.get("Content-Type", "")
            if "text/html" not in content_type and "application/xhtml" not in content_type:
                result.error = f"Non-HTML content-type: {content_type}"
                return result

            # Detect encoding from Content-Type header BEFORE consuming the
            # stream (resp.apparent_encoding is unavailable after iter_content).
            detected_encoding = resp.encoding or "utf-8"
            ct_lower = content_type.lower()
            if "charset=" in ct_lower:
                try:
                    detected_encoding = ct_lower.split("charset=")[-1].split(";")[0].strip()
                except Exception:
                    pass

            # guard against huge pages
            content_bytes = b""
            for chunk in resp.iter_content(chunk_size=65536):
                content_bytes += chunk
                if len(content_bytes) > MAX_CONTENT_BYTES:
                    result.error = "Page exceeds 5 MB size limit — skipped"
                    return result

            html = content_bytes.decode(detected_encoding, errors="replace")
            result.raw_html = html

            if _is_noindex(html):
                logger.debug("noindex meta found — text extracted but no child links: %s", url)

            title, plain_text, meta_desc, hrefs = _extract_page_data(
                url, html, link_text_filter=self.link_text_filter
            )
            result.title      = title
            result.plain_text = plain_text
            result.meta_desc  = meta_desc
            result.child_urls = hrefs if not _is_noindex(html) else []

        except requests.exceptions.HTTPError as exc:
            result.error = f"HTTP {exc.response.status_code}: {exc}"
        except requests.exceptions.ConnectionError as exc:
            result.error = f"Connection error: {exc}"
        except requests.exceptions.Timeout:
            result.error = f"Timeout after {self.timeout_sec}s"
        except Exception as exc:
            result.error = f"Unexpected error: {exc}"

        if result.error:
            logger.warning("Error fetching %s — %s", url, result.error)

        return result
