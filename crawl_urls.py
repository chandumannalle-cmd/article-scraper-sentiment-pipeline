#!/usr/bin/env python3
"""
crawl_urls.py
=============

Part 1 of the Article Scraper & Sentiment Pipeline.

What this script does
---------------------
1. Reads the WordPress sitemap index of https://insights.article-pipeline.com/.
2. Recursively downloads every *post* sitemap (post-sitemap.xml,
   post-sitemap2.xml, ...).  A WordPress REST-API fallback and an
   HTML-listing fallback are also implemented in case the sitemap is
   temporarily unavailable.
3. Normalises, filters and de-duplicates the discovered article URLs.
4. Writes ``Input.xlsx`` with exactly two columns:

       URL_ID | URL

   ``URL_ID`` starts at 1 and is a plain integer.

The script is deliberately polite: it uses a descriptive User-Agent,
an HTTP retry policy, a configurable delay between requests and detailed
progress logging.

Usage
-----
    python crawl_urls.py                 # collect 600 URLs (default)
    python crawl_urls.py --limit 0       # collect every URL found
    python crawl_urls.py --limit 1000    # collect up to 1000 URLs
    python crawl_urls.py --help

Only ``requests``, ``beautifulsoup4``, ``pandas``, ``openpyxl`` and
``tqdm`` are required (see requirements.txt).
"""

from __future__ import annotations

import argparse
import logging
import re
import sys
import time
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Iterable, List, Optional, Sequence, Tuple
from urllib.parse import urldefrag, urljoin, urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

PROJECT_ROOT = Path(__file__).resolve().parent

BASE_URL = "https://insights.article-pipeline.com"
SITEMAP_INDEX_URL = f"{BASE_URL}/sitemap_index.xml"

DEFAULT_OUTPUT = PROJECT_ROOT / "Input.xlsx"
DEFAULT_LOG_FILE = PROJECT_ROOT / "crawl_urls.log"

DEFAULT_LIMIT = 600          # project requirement: at least 600 articles
DEFAULT_MIN_URLS = 600
DEFAULT_TIMEOUT = 30.0       # seconds (read timeout)
DEFAULT_DELAY = 0.5          # seconds between HTTP requests
DEFAULT_RETRIES = 5

# A descriptive but browser-compatible User-Agent is the most reliable
# combination for a public WordPress site.  Please put your own contact
# address in the comment if you re-use this script.
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0 Safari/537.36 "
    "(compatible; ArticleScraperSentimentPipeline/1.0; educational data extraction)"
)

# Sitemaps that contain posts.  Yoast SEO normally names them
# post-sitemap.xml, post-sitemap2.xml, post-sitemap3.xml, ...
POST_SITEMAP_RE = re.compile(r"/post-sitemap\d*\.xml$", re.IGNORECASE)

# Segments that identify non-article pages.
EXCLUDED_SEGMENTS = {
    "about",
    "about-us",
    "author",
    "careers",
    "category",
    "comments",
    "contact",
    "contact-us",
    "cookie-policy",
    "feed",
    "login",
    "page",
    "portfolio",
    "privacy",
    "privacy-policy",
    "register",
    "search",
    "services",
    "sitemap",
    "solutions",
    "tag",
    "terms",
    "terms-and-conditions",
    "thank-you",
    "wp-admin",
    "wp-content",
    "wp-includes",
    "wp-json",
    "wp-login",
    "xmlrpc.php",
}

EXCLUDED_FILE_EXTENSIONS = {
    ".7z",
    ".avi",
    ".css",
    ".csv",
    ".doc",
    ".docx",
    ".gif",
    ".gz",
    ".ico",
    ".jpeg",
    ".jpg",
    ".js",
    ".json",
    ".mov",
    ".mp3",
    ".mp4",
    ".pdf",
    ".png",
    ".ppt",
    ".pptx",
    ".rar",
    ".rss",
    ".svg",
    ".tar",
    ".webp",
    ".xls",
    ".xlsx",
    ".xml",
    ".zip",
}

LOGGER = logging.getLogger("crawl_urls")


# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------

def setup_logging(log_file: Path, verbose: bool = False) -> None:
    """Configure console + file logging once."""
    level = logging.DEBUG if verbose else logging.INFO
    LOGGER.setLevel(level)
    LOGGER.handlers.clear()

    formatter = logging.Formatter(
        "%(asctime)s | %(levelname)-8s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    console = logging.StreamHandler(sys.stdout)
    console.setLevel(level)
    console.setFormatter(formatter)
    LOGGER.addHandler(console)

    try:
        file_handler = logging.FileHandler(log_file, mode="a", encoding="utf-8")
        file_handler.setLevel(logging.DEBUG)
        file_handler.setFormatter(formatter)
        LOGGER.addHandler(file_handler)
    except OSError as exc:  # e.g. read-only folder
        LOGGER.warning("Could not open log file %s: %s", log_file, exc)

    # Keep third-party loggers quiet.
    logging.getLogger("urllib3").setLevel(logging.WARNING)
    logging.getLogger("requests").setLevel(logging.WARNING)


# ---------------------------------------------------------------------------
# HTTP client
# ---------------------------------------------------------------------------

class PoliteClient:
    """A small requests wrapper with retries and a polite delay."""

    def __init__(
        self,
        *,
        delay: float = DEFAULT_DELAY,
        timeout: float = DEFAULT_TIMEOUT,
        retries: int = DEFAULT_RETRIES,
        user_agent: str = USER_AGENT,
    ) -> None:
        self.delay = max(0.0, delay)
        self.timeout = timeout
        self._last_request_at = 0.0
        self.session = self._build_session(retries=retries, user_agent=user_agent)

    @staticmethod
    def _build_session(retries: int, user_agent: str) -> requests.Session:
        session = requests.Session()

        # Retry transient failures and rate limits.  404 is *not* retried.
        retry = Retry(
            total=max(1, retries),
            connect=max(1, retries),
            read=max(1, retries),
            status=max(1, retries),
            backoff_factor=1.0,
            status_forcelist=(429, 500, 502, 503, 504),
            allowed_methods=frozenset({"GET", "HEAD"}),
            respect_retry_after_header=True,
            raise_on_status=False,
        )
        adapter = HTTPAdapter(
            max_retries=retry,
            pool_connections=10,
            pool_maxsize=10,
        )
        session.mount("https://", adapter)
        session.mount("http://", adapter)

        session.headers.update(
            {
                "User-Agent": user_agent,
                "Accept": (
                    "text/html,application/xhtml+xml,application/xml;q=0.9,"
                    "image/avif,image/webp,*/*;q=0.8"
                ),
                "Accept-Language": "en-US,en;q=0.9",
                "Connection": "keep-alive",
            }
        )
        return session

    def _wait(self) -> None:
        if self.delay <= 0:
            return
        elapsed = time.monotonic() - self._last_request_at
        remaining = self.delay - elapsed
        if remaining > 0:
            time.sleep(remaining)

    def get(self, url: str, **kwargs) -> requests.Response:
        """GET a URL, raising ``requests.HTTPError`` for 4xx/5xx responses."""
        self._wait()
        try:
            response = self.session.get(
                url,
                timeout=(10, self.timeout),
                allow_redirects=True,
                **kwargs,
            )
            response.raise_for_status()
            return response
        finally:
            self._last_request_at = time.monotonic()

    def close(self) -> None:
        self.session.close()


# ---------------------------------------------------------------------------
# Sitemap parsing
# ---------------------------------------------------------------------------

class SitemapError(RuntimeError):
    """Raised when a sitemap cannot be parsed."""


def _local_name(tag: str) -> str:
    """Return an XML tag name without its namespace."""
    return tag.rsplit("}", 1)[-1].lower()


def parse_sitemap(xml_bytes: bytes) -> Tuple[str, List[str]]:
    """
    Parse a sitemap document.

    Returns
    -------
    (kind, locations)
        ``kind`` is ``"index"``, ``"urlset"`` or ``"unknown"``.
        ``locations`` contains every ``<loc>`` value in document order.
    """
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError as exc:
        raise SitemapError(f"Invalid XML sitemap: {exc}") from exc

    kind = _local_name(root.tag)
    if kind == "sitemapindex":
        kind = "index"
    elif kind == "urlset":
        kind = "urlset"
    else:
        kind = "unknown"

    locations: List[str] = []
    for child in list(root):
        # A <sitemap> or <url> element normally has exactly one <loc>.
        for element in child.iter():
            if _local_name(element.tag) == "loc" and element.text:
                locations.append(element.text.strip())
                break
    return kind, locations


def fetch_sitemap(client: PoliteClient, url: str) -> Tuple[str, List[str]]:
    """Download and parse one sitemap, returning its kind and locations."""
    LOGGER.debug("Fetching sitemap: %s", url)
    response = client.get(url)
    return parse_sitemap(response.content)


def collect_from_sitemaps(client: PoliteClient) -> List[str]:
    """Collect post URLs from the sitemap index (with a safe fallback)."""
    sitemap_urls: List[str] = []

    try:
        kind, locations = fetch_sitemap(client, SITEMAP_INDEX_URL)
        LOGGER.info("Sitemap index: found %d child sitemaps", len(locations))

        if kind == "index":
            post_maps = [u for u in locations if POST_SITEMAP_RE.search(urlparse(u).path)]
            if not post_maps:
                # Defensive fallback for a non-standard sitemap naming scheme.
                post_maps = [
                    u
                    for u in locations
                    if not re.search(
                        r"(page|category|tag|author|template)-sitemap", u, re.IGNORECASE
                    )
                ]

            for sitemap_url in post_maps:
                try:
                    child_kind, child_locations = fetch_sitemap(client, sitemap_url)
                    LOGGER.info(
                        "  %s -> %d URLs (%s)",
                        sitemap_url.rsplit("/", 1)[-1],
                        len(child_locations),
                        child_kind,
                    )
                    sitemap_urls.extend(child_locations)
                except (requests.RequestException, SitemapError) as exc:
                    LOGGER.warning("Could not read %s: %s", sitemap_url, exc)

        elif kind == "urlset":
            sitemap_urls.extend(locations)
        else:
            LOGGER.warning("Unexpected sitemap root in %s", SITEMAP_INDEX_URL)

    except (requests.RequestException, SitemapError) as exc:
        LOGGER.warning("Sitemap index unavailable (%s). Trying known sitemaps.", exc)

    # Fallback 1: try the well-known numbered post sitemaps directly.
    if not sitemap_urls:
        for page_number in range(1, 21):
            suffix = "" if page_number == 1 else str(page_number)
            url = f"{BASE_URL}/post-sitemap{suffix}.xml"
            try:
                kind, locations = fetch_sitemap(client, url)
            except requests.HTTPError as exc:
                status = getattr(exc.response, "status_code", None)
                LOGGER.info("Stopping sitemap probe at %s (HTTP %s)", url, status)
                break
            except (requests.RequestException, SitemapError) as exc:
                LOGGER.warning("Could not read %s: %s", url, exc)
                break
            if kind not in {"urlset", "index"}:
                break
            sitemap_urls.extend(locations)
            LOGGER.info("  post-sitemap%s.xml -> %d URLs", suffix, len(locations))

    return sitemap_urls


# ---------------------------------------------------------------------------
# Fallback collectors
# ---------------------------------------------------------------------------

def collect_from_rest_api(client: PoliteClient, max_pages: int = 60) -> List[str]:
    """
    Fallback: use the public WordPress REST API.

    /wp-json/wp/v2/posts?per_page=100&page=N&_fields=link
    """
    urls: List[str] = []
    endpoint = f"{BASE_URL}/wp-json/wp/v2/posts"

    for page in range(1, max_pages + 1):
        try:
            response = client.get(
                endpoint,
                params={
                    "per_page": 100,
                    "page": page,
                    "_fields": "link",
                },
            )
        except requests.HTTPError as exc:
            status = getattr(exc.response, "status_code", None)
            if status in {400, 404}:
                break
            LOGGER.warning("REST API page %d failed (HTTP %s)", page, status)
            break
        except requests.RequestException as exc:
            LOGGER.warning("REST API page %d failed: %s", page, exc)
            break

        try:
            payload = response.json()
        except ValueError:
            LOGGER.warning("REST API returned non-JSON content; stopping.")
            break

        if not isinstance(payload, list) or not payload:
            break

        for item in payload:
            link = item.get("link") if isinstance(item, dict) else None
            if link:
                urls.append(link)

        total_pages = int(response.headers.get("X-WP-TotalPages", "0") or 0)
        LOGGER.info("  REST API page %d/%s -> %d links", page, total_pages or "?", len(payload))

        if total_pages and page >= total_pages:
            break
        if len(payload) < 100:
            break

    return urls


def collect_from_html_listing(client: PoliteClient, max_pages: int = 20) -> List[str]:
    """
    Last-resort fallback: read the standard WordPress paginated listing
    (``/page/2/``, ``/page/3/``, ...) and follow post-title links.
    """
    urls: List[str] = []
    title_selectors = (
        "h1.entry-title a, h2.entry-title a, h3.entry-title a, "
        "h4.entry-title a, .td-module-title a, .entry-title a"
    )

    for page in range(1, max_pages + 1):
        listing_url = BASE_URL + "/" if page == 1 else f"{BASE_URL}/page/{page}/"
        try:
            response = client.get(listing_url)
        except requests.RequestException as exc:
            LOGGER.info("HTML listing stopped at page %d: %s", page, exc)
            break

        soup = BeautifulSoup(response.content, "html.parser")
        links = []
        for anchor in soup.select(title_selectors):
            href = anchor.get("href")
            if href:
                links.append(urljoin(BASE_URL, href))

        if not links:
            break
        urls.extend(links)
        LOGGER.info("  HTML listing page %d -> %d links", page, len(links))

    return urls


# ---------------------------------------------------------------------------
# URL normalisation and filtering
# ---------------------------------------------------------------------------

def normalize_article_url(raw_url: str) -> Optional[str]:
    """
    Return a canonical article URL, or ``None`` if the URL should be skipped.

    Rules
    -----
    * keep only insights.article-pipeline.com URLs;
    * drop fragments, query strings, duplicate slashes and ``www.``;
    * drop category/tag/author/page/feed/sitemap/static pages;
    * drop files such as images, PDFs and XML documents.
    """
    if not raw_url:
        return None

    raw_url = raw_url.strip()
    if raw_url.startswith("//"):
        raw_url = "https:" + raw_url

    url, _fragment = urldefrag(raw_url)
    parsed = urlparse(url)

    if parsed.scheme.lower() not in {"http", "https"}:
        return None

    host = parsed.netloc.lower()
    if host.startswith("www."):
        host = host[4:]
    if host != "insights.article-pipeline.com":
        return None

    path = re.sub(r"/{2,}", "/", parsed.path or "/")
    lower_path = path.lower()

    if lower_path in {"", "/"}:
        return None

    if any(lower_path.endswith(ext) for ext in EXCLUDED_FILE_EXTENSIONS):
        return None

    if re.search(r"/page/\d+", lower_path):
        return None

    segments = [segment.lower() for segment in path.strip("/").split("/") if segment]
    if not segments:
        return None
    if any(segment in EXCLUDED_SEGMENTS for segment in segments):
        return None
    if segments[-1] in {"amp", "feed"}:
        return None

    # Canonical form used by the site: lowercase-safe HTTPS, trailing slash.
    canonical_path = "/" + "/".join(segments) + "/"
    return f"{BASE_URL}{canonical_path}"


def deduplicate_urls(urls: Iterable[str]) -> List[str]:
    """Normalise, filter and de-duplicate URLs while preserving order."""
    unique: List[str] = []
    seen = set()

    for raw_url in urls:
        canonical = normalize_article_url(raw_url)
        if not canonical:
            continue
        key = canonical.rstrip("/").lower()
        if key in seen:
            continue
        seen.add(key)
        unique.append(canonical)

    return unique


# ---------------------------------------------------------------------------
# Output
# ---------------------------------------------------------------------------

def write_input_xlsx(urls: Sequence[str], output_path: Path) -> pd.DataFrame:
    """Write URL_ID/URL to an Excel file and return the DataFrame."""
    dataframe = pd.DataFrame(
        {
            "URL_ID": list(range(1, len(urls) + 1)),
            "URL": list(urls),
        }
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)

    # Write to a temporary file first so a crash cannot leave a corrupt
    # Input.xlsx behind.
    temp_path = output_path.with_name(output_path.stem + "_tmp" + output_path.suffix)
    try:
        with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
            dataframe.to_excel(writer, index=False, sheet_name="Sheet1")
            worksheet = writer.sheets["Sheet1"]
            worksheet.freeze_panes = "A2"
            worksheet.column_dimensions["A"].width = 10
            worksheet.column_dimensions["B"].width = 110
        temp_path.replace(output_path)
    finally:
        if temp_path.exists():
            try:
                temp_path.unlink()
            except OSError:
                pass

    return dataframe


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Collect unique article URLs from insights.article-pipeline.com",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=DEFAULT_OUTPUT,
        help="Output Excel file.",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=DEFAULT_LIMIT,
        help="Maximum number of URLs to write. Use 0 for all discovered URLs.",
    )
    parser.add_argument(
        "--min-urls",
        type=int,
        default=DEFAULT_MIN_URLS,
        help="Warn if fewer than this many URLs are found.",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=DEFAULT_DELAY,
        help="Polite delay between HTTP requests, in seconds.",
    )
    parser.add_argument(
        "--timeout",
        type=float,
        default=DEFAULT_TIMEOUT,
        help="HTTP read timeout, in seconds.",
    )
    parser.add_argument(
        "--retries",
        type=int,
        default=DEFAULT_RETRIES,
        help="Number of HTTP retries for transient failures.",
    )
    parser.add_argument(
        "--log-file",
        type=Path,
        default=DEFAULT_LOG_FILE,
        help="Log file path.",
    )
    parser.add_argument(
        "-v",
        "--verbose",
        action="store_true",
        help="Enable debug logging.",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = build_arg_parser().parse_args(argv)
    setup_logging(args.log_file, verbose=args.verbose)

    LOGGER.info("=" * 72)
    LOGGER.info("ArticlePipeline URL crawler")
    LOGGER.info("Target site : %s", BASE_URL)
    LOGGER.info("Output      : %s", args.output)
    LOGGER.info("=" * 72)

    client = PoliteClient(
        delay=args.delay,
        timeout=args.timeout,
        retries=args.retries,
    )

    # How many URLs do we actually need?  A small --limit used for testing
    # should not trigger unnecessary fallback requests.
    target_count = (
        min(args.min_urls, args.limit) if args.limit and args.limit > 0 else args.min_urls
    )

    try:
        # 1) Sitemaps are the most complete and bandwidth-friendly source.
        raw_urls = collect_from_sitemaps(client)
        urls = deduplicate_urls(raw_urls)
        LOGGER.info("Valid unique article URLs from sitemaps: %d", len(urls))

        # 2) If the sitemap was incomplete, supplement with the REST API.
        if len(urls) < target_count:
            LOGGER.info("Sitemap supplied too few URLs; trying the WordPress REST API...")
            rest_urls = collect_from_rest_api(client)
            combined = deduplicate_urls(list(urls) + rest_urls)
            LOGGER.info("After REST API supplement: %d unique URLs", len(combined))
            urls = combined

        # 3) Last resort: paginated HTML listing.
        if len(urls) < target_count:
            LOGGER.info("Still too few URLs; trying the paginated HTML listing...")
            html_urls = collect_from_html_listing(client)
            combined = deduplicate_urls(list(urls) + html_urls)
            LOGGER.info("After HTML supplement: %d unique URLs", len(combined))
            urls = combined

    finally:
        client.close()

    if args.limit and args.limit > 0:
        urls = urls[: args.limit]

    if not urls:
        LOGGER.error("No article URLs were found. Check your network connection.")
        return 2

    # When testing with a small --limit, do not demand the full 600 URLs.
    required_minimum = (
        min(args.min_urls, args.limit) if args.limit and args.limit > 0 else args.min_urls
    )

    if len(urls) < required_minimum:
        LOGGER.warning(
            "Only %d URLs were found (requested minimum: %d). "
            "Input.xlsx will still be written.",
            len(urls),
            required_minimum,
        )

    dataframe = write_input_xlsx(urls, args.output)
    LOGGER.info("Saved %d unique URLs to %s", len(dataframe), args.output)
    LOGGER.info("First 5 rows:")
    for row in dataframe.head(5).itertuples(index=False):
        LOGGER.info("  %-5s %s", row.URL_ID, row.URL)
    LOGGER.info("Last row: URL_ID=%s URL=%s", dataframe.iloc[-1]["URL_ID"], dataframe.iloc[-1]["URL"])
    LOGGER.info("Done. Next step: python solution.py")

    return 0 if len(urls) >= required_minimum else 1


if __name__ == "__main__":
    raise SystemExit(main())
