#!/usr/bin/env python3
"""
Article Scraper & Sentiment Pipeline
=======================================================

End-to-end pipeline for web article scraping and NLP/text analysis.

What this script does
---------------------
1. Reads the article sitemap of https://insights.article-pipeline.com/
2. Writes URL_ID / URL rows to Input.xlsx (default: 600 articles)
3. Downloads each article and saves only the article title + article body
   to articles/<URL_ID>.txt
4. Cleans the text with the supplied StopWords lists, scores it with the
   supplied MasterDictionary positive/negative word lists, and computes the
   variables described in Text Analysis.docx
5. Writes the final result to Output Data Structure.xlsx using the exact
   column order from the supplied template.

Typical usage
-------------
    python solution.py
    python solution.py --limit 600 --workers 8
    python solution.py --refresh-urls --rescrape
    python solution.py --skip-scrape

Dependencies
------------
    pip install -r requirements.txt

Author: Senior Data / Python Engineer
"""

from __future__ import annotations

import argparse
import concurrent.futures
import logging
import re
import threading
import time
import unicodedata
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Sequence
from urllib.parse import urlparse

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent
INPUT_XLSX = BASE_DIR / "Input.xlsx"
OUTPUT_XLSX = BASE_DIR / "Output Data Structure.xlsx"
ARTICLES_DIR = BASE_DIR / "articles"
STOPWORDS_DIR = BASE_DIR / "StopWords"
DICTIONARY_DIR = BASE_DIR / "MasterDictionary"

SITE_BASE = "https://insights.article-pipeline.com"
SITEMAP_INDEX = f"{SITE_BASE}/sitemap_index.xml"

DEFAULT_LIMIT = 600
DEFAULT_WORKERS = 8
REQUEST_TIMEOUT = (10, 45)  # (connect, read) seconds

OUTPUT_COLUMNS = [
    "URL_ID",
    "URL",
    "POSITIVE SCORE",
    "NEGATIVE SCORE",
    "POLARITY SCORE",
    "SUBJECTIVITY SCORE",
    "AVG SENTENCE LENGTH",
    "PERCENTAGE OF COMPLEX WORDS",
    "FOG INDEX",
    "AVG NUMBER OF WORDS PER SENTENCE",
    "COMPLEX WORD COUNT",
    "WORD COUNT",
    "SYLLABLE PER WORD",
    "PERSONAL PRONOUNS",
    "AVG WORD LENGTH",
]

METRIC_COLUMNS = OUTPUT_COLUMNS[2:]
COUNT_COLUMNS = {
    "POSITIVE SCORE",
    "NEGATIVE SCORE",
    "COMPLEX WORD COUNT",
    "WORD COUNT",
    "PERSONAL PRONOUNS",
}
FLOAT_COLUMNS = set(METRIC_COLUMNS) - COUNT_COLUMNS

# NLTK is used for sentence splitting. The tokenizer below is deliberately
# regex based so that hyphenated words and contractions stay intact.
try:
    import nltk
    from nltk.tokenize import RegexpTokenizer, sent_tokenize
except Exception:  # pragma: no cover - only reached if NLTK is not installed
    nltk = None
    sent_tokenize = None
    RegexpTokenizer = None

WORD_PATTERN = r"[^\W_]+(?:['’\-][^\W_]+)*"
if RegexpTokenizer is not None:
    _WORD_TOKENIZER = RegexpTokenizer(WORD_PATTERN)
else:
    _WORD_TOKENIZER = None
_WORD_FALLBACK_RE = re.compile(WORD_PATTERN, re.UNICODE)
_SENTENCE_FALLBACK_RE = re.compile(r"(?<=[.!?])\s+|\n+")

PRONOUN_RE = re.compile(r"\b(I|we|my|ours|us)\b", re.IGNORECASE)
# "i.e." and roman-numeral list markers ("i)", "ii.") are not personal pronouns.
PRONOUN_ABBREVIATION_RE = re.compile(r"\bi\.e\.?", re.IGNORECASE)
PRONOUN_LIST_MARKER_RE = re.compile(
    r"(?m)^\s*(?:i|ii|iii|iv|v|vi|vii|viii|ix|x)[.)]\s*",
    re.IGNORECASE,
)
VOWELS = set("aeiou")

LOGGER = logging.getLogger("article-pipeline")


# ---------------------------------------------------------------------------
# Small data containers
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class InputRow:
    url_id: int
    url: str


@dataclass(frozen=True)
class ScrapedArticle:
    url: str
    title: str
    body: str


# ---------------------------------------------------------------------------
# Input / dependency handling
# ---------------------------------------------------------------------------

def configure_logging() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)-7s | %(message)s",
        datefmt="%H:%M:%S",
    )


def read_text_file(path: Path) -> str:
    """Read a text file that may be UTF-8, cp1252 or latin-1 encoded."""
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return path.read_text(encoding=encoding)
        except UnicodeDecodeError:
            continue
    return path.read_text(encoding="utf-8", errors="replace")


def ensure_supplied_assets() -> None:
    """
    Make sure StopWords/ and MasterDictionary/ are available.

    The project ships them as zip files, so we extract them automatically
    when the folders are missing. This keeps the script runnable from a fresh
    copy of the project.
    """
    asset_specs = [
        ("StopWords*.zip", STOPWORDS_DIR),
        ("MasterDictionary*.zip", DICTIONARY_DIR),
    ]

    for zip_pattern, target_dir in asset_specs:
        has_txt = target_dir.exists() and any(target_dir.glob("*.txt"))
        if has_txt:
            continue

        zip_files = sorted(BASE_DIR.glob(zip_pattern))
        if not zip_files:
            raise FileNotFoundError(
                f"'{target_dir.name}' is missing and no matching zip file was found. "
                f"Place {target_dir.name}/ next to solution.py."
            )

        for zip_path in zip_files:
            LOGGER.info("Extracting %s", zip_path.name)
            with zipfile.ZipFile(zip_path) as archive:
                archive.extractall(BASE_DIR)

        if not target_dir.exists():
            raise FileNotFoundError(f"Could not extract {target_dir.name} from {zip_path.name}")


def load_stopwords() -> set[str]:
    """Load every supplied stop-word list into one lowercase set."""
    stopwords: set[str] = set()
    for path in sorted(STOPWORDS_DIR.glob("*.txt")):
        for raw_line in read_text_file(path).splitlines():
            line = raw_line.strip()
            if not line or line.startswith("#"):
                continue
            # Files use the form "WORD  | Category".
            word = line.split("|", 1)[0].strip().lower()
            if word:
                stopwords.add(word)
    LOGGER.info("Loaded %s stop words", len(stopwords))
    return stopwords


def load_sentiment_dictionary(path: Path, stopwords: set[str]) -> set[str]:
    """Load positive/negative words, excluding anything in the stop-word lists."""
    words: set[str] = set()
    for raw_line in read_text_file(path).splitlines():
        word = raw_line.strip().lower()
        if not word or word.startswith("#"):
            continue
        if word not in stopwords:
            words.add(word)
    return words


def load_analysis_resources() -> tuple[set[str], set[str], set[str]]:
    stopwords = load_stopwords()
    positive = load_sentiment_dictionary(
        DICTIONARY_DIR / "positive-words.txt", stopwords
    )
    negative = load_sentiment_dictionary(
        DICTIONARY_DIR / "negative-words.txt", stopwords
    )
    LOGGER.info(
        "Loaded sentiment dictionary: %s positive, %s negative words",
        len(positive),
        len(negative),
    )
    return stopwords, positive, negative


def prepare_nltk() -> None:
    """Download the small punkt models once, if they are not already present."""
    if nltk is None or sent_tokenize is None:
        LOGGER.warning("NLTK is not available; using regex sentence splitting.")
        return

    for package in ("punkt", "punkt_tab"):
        try:
            nltk.data.find(f"tokenizers/{package}")
        except LookupError:
            try:
                LOGGER.info("Downloading NLTK package: %s", package)
                nltk.download(package, quiet=True)
            except Exception:
                LOGGER.warning(
                    "Could not download NLTK package '%s'; regex fallback will be used.",
                    package,
                )


# ---------------------------------------------------------------------------
# Scraping
# ---------------------------------------------------------------------------

_thread_local = threading.local()


def get_session() -> requests.Session:
    """One requests session per worker thread (requests sessions are not thread-safe)."""
    session = getattr(_thread_local, "session", None)
    if session is not None:
        return session

    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/125.0.0.0 Safari/537.36"
            ),
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
            "Accept-Language": "en-US,en;q=0.9",
            "Connection": "keep-alive",
        }
    )
    retry = Retry(
        total=3,
        connect=3,
        read=3,
        backoff_factor=0.5,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=frozenset({"GET"}),
    )
    adapter = HTTPAdapter(max_retries=retry, pool_connections=16, pool_maxsize=16)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    _thread_local.session = session
    return session


def fetch_sitemap_urls() -> list[str]:
    """Return all article URLs from the site's post sitemaps, in order."""
    session = get_session()
    LOGGER.info("Reading sitemap index: %s", SITEMAP_INDEX)

    try:
        response = session.get(SITEMAP_INDEX, timeout=REQUEST_TIMEOUT)
        response.raise_for_status()
    except Exception as exc:
        LOGGER.warning("Sitemap index unavailable (%s); trying post-sitemap.xml", exc)
        sitemap_locations = [f"{SITE_BASE}/post-sitemap.xml"]
    else:
        sitemap_locations = re.findall(
            r"<loc>\s*(.*?)\s*</loc>", response.text, flags=re.IGNORECASE | re.DOTALL
        )
        sitemap_locations = [loc.strip() for loc in sitemap_locations if "post-sitemap" in loc]

    if not sitemap_locations:
        sitemap_locations = [f"{SITE_BASE}/post-sitemap.xml"]

    def sitemap_sort_key(url: str) -> tuple[int, str]:
        match = re.search(r"post-sitemap(\d*)\.xml", url)
        suffix = match.group(1) if match else ""
        return (int(suffix) if suffix else 1, url)

    article_urls: list[str] = []
    seen: set[str] = set()

    for sitemap_url in sorted(set(sitemap_locations), key=sitemap_sort_key):
        try:
            response = session.get(sitemap_url, timeout=REQUEST_TIMEOUT)
            response.raise_for_status()
        except Exception as exc:
            LOGGER.warning("Could not read %s: %s", sitemap_url, exc)
            continue

        locations = re.findall(
            r"<loc>\s*(.*?)\s*</loc>", response.text, flags=re.IGNORECASE | re.DOTALL
        )
        added = 0
        for raw_url in locations:
            url = raw_url.strip()
            parsed = urlparse(url)
            if parsed.netloc.lower() not in {"insights.article-pipeline.com", "www.insights.article-pipeline.com"}:
                continue
            if url in seen:
                continue
            seen.add(url)
            article_urls.append(url)
            added += 1
        LOGGER.info("Found %s article URLs in %s", added, Path(urlparse(sitemap_url).path).name)

    LOGGER.info("Total unique article URLs available: %s", len(article_urls))
    return article_urls


def normalize_text(text: str) -> str:
    """Normalize unicode and whitespace without destroying paragraph breaks."""
    text = unicodedata.normalize("NFKC", text)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = text.replace("\xa0", " ")
    text = re.sub(r"[\u200b-\u200d\ufeff]", "", text)
    text = "".join(
        char for char in text
        if char in "\n\t" or ord(char) >= 32
    )
    text = re.sub(r"[ \t\f\v]+", " ", text)
    text = re.sub(r" *\n *", "\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def extract_article(html: str) -> tuple[str, str] | None:
    """
    Extract only the article title and article body.

    The site uses the tagDiv "Newspaper" theme. Article content lives inside
    div.td-post-content; the page header, menus, footer and sidebar are outside
    that container, so they are never included.
    """
    soup = BeautifulSoup(html, "lxml")

    title_element = soup.select_one("h1.entry-title") or soup.select_one("h1")
    content_element = (
        soup.select_one("div.td-post-content")
        or soup.select_one("div.entry-content")
        or soup.select_one("article .td-post-content")
        or soup.select_one("article")
    )

    if content_element is None:
        return None

    # Remove non-content tags.
    for selector in (
        "script",
        "style",
        "noscript",
        "iframe",
        "form",
        "nav",
        "aside",
        "button",
        "svg",
        "canvas",
        "video",
        "audio",
        "source",
        "picture",
    ):
        for tag in content_element.select(selector):
            tag.decompose()

    # Remove common advertising / sharing / related-post blocks that can sit
    # inside the article container.
    unwanted_markers = (
        "advertisement",
        "adsbygoogle",
        "td-a-rec",
        "td-adspot",
        "sharedaddy",
        "jp-relatedposts",
        "yarpp",
        "related-post",
        "social-share",
        "share-buttons",
        "newsletter",
        "subscribe",
        "breadcrumb",
        "post-tags",
        "author-box",
        "comments",
        "cookie",
        "popup",
        "modal",
    )
    for tag in list(content_element.find_all(True)):
        if getattr(tag, "decomposed", False):
            continue
        classes = " ".join(tag.get("class") or []).lower()
        if classes and any(marker in classes for marker in unwanted_markers):
            tag.decompose()

    title = ""
    if title_element is not None:
        title = normalize_text(title_element.get_text(" ", strip=True))
    if not title and soup.title is not None:
        page_title = normalize_text(soup.title.get_text(" ", strip=True))
        title = re.sub(r"\s*[-|]\s*ArticlePipeline.*$", "", page_title, flags=re.IGNORECASE).strip()

    body = normalize_text(content_element.get_text("\n", strip=True))

    # Some posts repeat the H1 as the first line of the content container.
    if title and body:
        first_line = body.split("\n", 1)[0].strip()
        if first_line.casefold() == title.casefold():
            body = body.split("\n", 1)[1].strip() if "\n" in body else ""

    if not body:
        return None
    return title, body


def fetch_article(url: str) -> ScrapedArticle | None:
    """Fetch one article, returning None instead of raising on failure."""
    try:
        response = get_session().get(url, timeout=REQUEST_TIMEOUT)
        response.raise_for_status()
    except Exception as exc:
        LOGGER.debug("Fetch failed for %s: %s", url, exc)
        return None

    if not response.encoding or response.encoding.lower() == "iso-8859-1":
        response.encoding = response.apparent_encoding or "utf-8"

    try:
        extracted = extract_article(response.text)
    except Exception as exc:
        LOGGER.debug("Parse failed for %s: %s", url, exc)
        return None

    if extracted is None:
        LOGGER.debug("No article content found at %s", url)
        return None

    title, body = extracted
    return ScrapedArticle(url=url, title=title, body=body)


def scrape_article_list(urls: Sequence[str], limit: int, workers: int) -> list[ScrapedArticle]:
    """
    Scrape URLs concurrently while keeping the final order identical to the
    sitemap order. Failed pages are skipped and later URLs fill the gap.
    """
    results: list[ScrapedArticle] = []
    chunk_size = max(workers * 5, 20)

    with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as pool:
        for start in range(0, len(urls), chunk_size):
            if len(results) >= limit:
                break

            chunk = list(urls[start : start + chunk_size])
            future_to_url = {
                pool.submit(fetch_article, url): url for url in chunk
            }
            completed: dict[str, ScrapedArticle] = {}

            for future in concurrent.futures.as_completed(future_to_url):
                url = future_to_url[future]
                try:
                    article = future.result()
                except Exception as exc:  # defensive: a worker must never kill the run
                    LOGGER.debug("Worker exception for %s: %s", url, exc)
                    article = None
                if article is not None:
                    completed[url] = article

            for url in chunk:
                if url in completed and len(results) < limit:
                    results.append(completed[url])

            LOGGER.info(
                "Scraped %s/%s articles (processed %s URLs)",
                len(results),
                limit,
                min(start + len(chunk), len(urls)),
            )

    if len(results) < limit:
        LOGGER.warning(
            "Only %s of the requested %s articles could be scraped.",
            len(results),
            limit,
        )
    return results


# ---------------------------------------------------------------------------
# Excel helpers
# ---------------------------------------------------------------------------

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
HEADER_ALIGNMENT = Alignment(horizontal="center", vertical="center", wrap_text=True)
THIN_BORDER = Border(
    left=Side(style="thin", color="D9E1F2"),
    right=Side(style="thin", color="D9E1F2"),
    top=Side(style="thin", color="D9E1F2"),
    bottom=Side(style="thin", color="D9E1F2"),
)


def style_worksheet(worksheet, widths: dict[str, float]) -> None:
    for cell in worksheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = HEADER_ALIGNMENT
        cell.border = THIN_BORDER

    worksheet.row_dimensions[1].height = 32
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

    for column_letter, width in widths.items():
        worksheet.column_dimensions[column_letter].width = width

    for row in worksheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top")
            cell.border = THIN_BORDER


def write_input_excel(rows: Sequence[InputRow], path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Sheet1"
    worksheet.append(["URL_ID", "URL"])

    for row in rows:
        worksheet.append([row.url_id, row.url])
        worksheet.cell(row=worksheet.max_row, column=1).number_format = "0"

    style_worksheet(worksheet, {"A": 10, "B": 110})
    workbook.save(path)
    LOGGER.info("Wrote %s input URLs to %s", len(rows), path.name)


def read_input_excel(path: Path) -> list[InputRow]:
    if not path.exists():
        return []

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        worksheet = workbook.active
        header_cells = next(worksheet.iter_rows(min_row=1, max_row=1), None)
        if header_cells is None:
            return []

        header = [
            str(cell.value).strip().upper() if cell.value is not None else ""
            for cell in header_cells
        ]
        if "URL_ID" not in header or "URL" not in header:
            return []

        id_index = header.index("URL_ID")
        url_index = header.index("URL")

        rows: list[InputRow] = []
        for values in worksheet.iter_rows(min_row=2, values_only=True):
            if values is None or len(values) <= max(id_index, url_index):
                continue
            raw_id, raw_url = values[id_index], values[url_index]
            if raw_url is None:
                continue
            url = str(raw_url).strip()
            if not url.lower().startswith(("http://", "https://")):
                continue
            try:
                url_id = int(float(raw_id))
            except (TypeError, ValueError):
                continue
            rows.append(InputRow(url_id=url_id, url=url))

        rows.sort(key=lambda item: item.url_id)
        return rows
    finally:
        workbook.close()


def write_output_excel(rows: Sequence[InputRow], metrics: Sequence[dict[str, Any]], path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Sheet1"
    worksheet.append(OUTPUT_COLUMNS)

    for input_row, values in zip(rows, metrics):
        record = [input_row.url_id, input_row.url]
        record.extend(values[column] for column in METRIC_COLUMNS)
        worksheet.append(record)

    style_worksheet(
        worksheet,
        {
            "A": 10,
            "B": 65,
            "C": 14,
            "D": 14,
            "E": 14,
            "F": 17,
            "G": 17,
            "H": 24,
            "I": 12,
            "J": 28,
            "K": 17,
            "L": 12,
            "M": 16,
            "N": 17,
            "O": 15,
        },
    )

    for row_index in range(2, worksheet.max_row + 1):
        worksheet.cell(row=row_index, column=1).number_format = "0"
        for column_index, column_name in enumerate(OUTPUT_COLUMNS, start=1):
            cell = worksheet.cell(row=row_index, column=column_index)
            if column_name in COUNT_COLUMNS:
                cell.number_format = "0"
            elif column_name in FLOAT_COLUMNS:
                cell.number_format = "0.000000"

    workbook.save(path)
    LOGGER.info("Wrote %s analysed rows to %s", len(rows), path.name)


# ---------------------------------------------------------------------------
# Article file handling
# ---------------------------------------------------------------------------

def article_path(url_id: int, articles_dir: Path = ARTICLES_DIR) -> Path:
    return articles_dir / f"{url_id}.txt"


def save_article(article: ScrapedArticle, url_id: int, articles_dir: Path) -> None:
    articles_dir.mkdir(parents=True, exist_ok=True)
    path = article_path(url_id, articles_dir)
    content = f"{article.title}\n\n{article.body}\n"
    path.write_text(content, encoding="utf-8", newline="\n")


def read_article(url_id: int, articles_dir: Path) -> tuple[str, str]:
    path = article_path(url_id, articles_dir)
    if not path.exists():
        return "", ""

    text = path.read_text(encoding="utf-8", errors="replace")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    lines = text.split("\n")
    title = lines[0].strip() if lines else ""
    body = "\n".join(lines[1:]).strip()
    return title, body


def scrape_missing_articles(
    rows: Sequence[InputRow],
    workers: int,
    articles_dir: Path,
    force: bool,
) -> int:
    """Download any article text files that do not exist yet (or all, if force)."""
    pending = [
        row for row in rows
        if force or not article_path(row.url_id, articles_dir).exists()
    ]
    if not pending:
        LOGGER.info("All %s article text files are already present.", len(rows))
        return 0

    LOGGER.info("Downloading %s missing article(s) with %s workers...", len(pending), workers)
    articles_dir.mkdir(parents=True, exist_ok=True)
    completed = 0

    with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as pool:
        future_to_row = {
            pool.submit(fetch_article, row.url): row for row in pending
        }
        for future in concurrent.futures.as_completed(future_to_row):
            row = future_to_row[future]
            try:
                article = future.result()
            except Exception as exc:
                LOGGER.debug("Worker exception for %s: %s", row.url, exc)
                article = None

            if article is not None:
                save_article(article, row.url_id, articles_dir)
                completed += 1
            else:
                LOGGER.warning("Could not extract article %s (%s)", row.url_id, row.url)

            if completed and completed % 25 == 0:
                LOGGER.info("Saved %s/%s article files", completed, len(pending))

    LOGGER.info("Saved %s/%s article files", completed, len(pending))
    return completed


# ---------------------------------------------------------------------------
# Text analysis
# ---------------------------------------------------------------------------

def split_sentences(text: str) -> list[str]:
    text = normalize_text(text)
    if not text:
        return []

    if sent_tokenize is not None:
        try:
            raw_sentences = sent_tokenize(text)
        except Exception:
            raw_sentences = _SENTENCE_FALLBACK_RE.split(text)
    else:
        raw_sentences = _SENTENCE_FALLBACK_RE.split(text)

    sentences: list[str] = []
    for sentence in raw_sentences:
        sentence = sentence.strip()
        if sentence and re.search(r"[^\W_]", sentence, flags=re.UNICODE):
            sentences.append(sentence)
    return sentences


def tokenize_words(text: str) -> list[str]:
    if _WORD_TOKENIZER is not None:
        try:
            return _WORD_TOKENIZER.tokenize(text)
        except Exception:
            pass
    return _WORD_FALLBACK_RE.findall(text)


def syllable_count(word: str) -> int:
    """
    Count syllables as described in Text Analysis.docx.

    We count vowels (a, e, i, o, u). For words ending in "es" or "ed", the
    final "e" is not counted as a syllable.
    """
    letters = re.sub(r"[^a-z]", "", word.lower())
    if not letters:
        return 0

    count = sum(1 for character in letters if character in VOWELS)
    if letters.endswith(("es", "ed")) and count > 0:
        count -= 1
    return count


def count_personal_pronouns(text: str) -> int:
    """
    Count I, we, my, ours and us.

    The regex is case-insensitive so sentence-initial "We" is counted, but the
    all-uppercase country abbreviation "US" is explicitly excluded.
    """
    cleaned_text = PRONOUN_ABBREVIATION_RE.sub(" ", text)
    cleaned_text = PRONOUN_LIST_MARKER_RE.sub(" ", cleaned_text)

    total = 0
    for match in PRONOUN_RE.finditer(cleaned_text):
        word = match.group(1)
        if word == "US":
            continue
        # "i)" list markers are also not pronouns.
        if word.lower() == "i" and cleaned_text[match.end() : match.end() + 1] in ")]}":
            continue
        total += 1
    return total


def analyze_article(
    title: str,
    body: str,
    stopwords: set[str],
    positive_words: set[str],
    negative_words: set[str],
) -> dict[str, Any]:
    text = f"{title}\n\n{body}".strip()

    raw_tokens = tokenize_words(text)
    tokens = [
        token.lower() for token in raw_tokens
        if token.lower() not in stopwords
    ]
    # A token made only of punctuation cannot happen with our tokenizer, but
    # this guard keeps the analysis safe if the tokenizer is swapped out.
    tokens = [token for token in tokens if re.search(r"[^\W_]", token, flags=re.UNICODE)]

    word_count = len(tokens)
    sentence_count = len(split_sentences(title)) + len(split_sentences(body))
    if sentence_count == 0:
        sentence_count = 1

    positive_score = sum(1 for token in tokens if token in positive_words)
    negative_score = sum(1 for token in tokens if token in negative_words)

    polarity_score = (positive_score - negative_score) / (
        positive_score + negative_score + 0.000001
    )
    subjectivity_score = (positive_score + negative_score) / (word_count + 0.000001)

    syllables = [syllable_count(token) for token in tokens]
    total_syllables = sum(syllables)
    complex_word_count = sum(1 for count in syllables if count > 2)

    average_sentence_length = word_count / sentence_count
    percentage_complex_words = complex_word_count / word_count if word_count else 0.0
    fog_index = 0.4 * (average_sentence_length + percentage_complex_words)
    syllable_per_word = total_syllables / word_count if word_count else 0.0
    average_word_length = (
        sum(len(token) for token in tokens) / word_count if word_count else 0.0
    )
    personal_pronouns = count_personal_pronouns(text)

    return {
        "POSITIVE SCORE": positive_score,
        "NEGATIVE SCORE": negative_score,
        "POLARITY SCORE": polarity_score,
        "SUBJECTIVITY SCORE": subjectivity_score,
        "AVG SENTENCE LENGTH": average_sentence_length,
        "PERCENTAGE OF COMPLEX WORDS": percentage_complex_words,
        "FOG INDEX": fog_index,
        "AVG NUMBER OF WORDS PER SENTENCE": average_sentence_length,
        "COMPLEX WORD COUNT": complex_word_count,
        "WORD COUNT": word_count,
        "SYLLABLE PER WORD": syllable_per_word,
        "PERSONAL PRONOUNS": personal_pronouns,
        "AVG WORD LENGTH": average_word_length,
    }


def empty_metrics() -> dict[str, Any]:
    return {
        "POSITIVE SCORE": 0,
        "NEGATIVE SCORE": 0,
        "POLARITY SCORE": 0.0,
        "SUBJECTIVITY SCORE": 0.0,
        "AVG SENTENCE LENGTH": 0.0,
        "PERCENTAGE OF COMPLEX WORDS": 0.0,
        "FOG INDEX": 0.0,
        "AVG NUMBER OF WORDS PER SENTENCE": 0.0,
        "COMPLEX WORD COUNT": 0,
        "WORD COUNT": 0,
        "SYLLABLE PER WORD": 0.0,
        "PERSONAL PRONOUNS": 0,
        "AVG WORD LENGTH": 0.0,
    }


# ---------------------------------------------------------------------------
# Main pipeline
# ---------------------------------------------------------------------------

def build_argument_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Extract ArticlePipeline Insights articles and compute text analytics.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=DEFAULT_LIMIT,
        help="Number of article URLs to use (600 or more satisfies the brief).",
    )
    parser.add_argument(
        "--workers",
        type=int,
        default=DEFAULT_WORKERS,
        help="Concurrent download workers.",
    )
    parser.add_argument(
        "--refresh-urls",
        action="store_true",
        help="Rebuild Input.xlsx from the live sitemap.",
    )
    parser.add_argument(
        "--rescrape",
        action="store_true",
        help="Re-download article text even if articles/<URL_ID>.txt already exists.",
    )
    parser.add_argument(
        "--skip-scrape",
        action="store_true",
        help="Only analyse existing article files; never touch the network.",
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=INPUT_XLSX,
        help="Input workbook path.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=OUTPUT_XLSX,
        help="Output workbook path.",
    )
    parser.add_argument(
        "--articles-dir",
        type=Path,
        default=ARTICLES_DIR,
        help="Directory used for the per-article .txt files.",
    )
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    configure_logging()
    args = build_argument_parser().parse_args(argv)

    workers = max(1, min(args.workers, 16))
    limit = args.limit if args.limit > 0 else DEFAULT_LIMIT

    start_time = time.time()
    LOGGER.info("Starting ArticlePipeline extraction and text analysis")

    try:
        ensure_supplied_assets()
        prepare_nltk()
        stopwords, positive_words, negative_words = load_analysis_resources()
    except Exception as exc:
        LOGGER.error("Setup failed: %s", exc)
        return 1

    # ------------------------------------------------------------------
    # 1. URL list
    # ------------------------------------------------------------------
    rows: list[InputRow] = []

    if args.skip_scrape:
        rows = read_input_excel(args.input)
        if not rows:
            LOGGER.error(
                "--skip-scrape was used but %s contains no valid URL rows.",
                args.input.name,
            )
            return 1
        LOGGER.info("Offline mode: reusing %s URLs from %s", len(rows), args.input.name)
        if limit > 0 and len(rows) > limit:
            rows = rows[:limit]
    else:
        if not args.refresh_urls:
            rows = read_input_excel(args.input)
            if rows:
                LOGGER.info("Reusing %s URLs from %s", len(rows), args.input.name)

        if not rows:
            LOGGER.info("Collecting article URLs from the live sitemap...")
            try:
                sitemap_urls = fetch_sitemap_urls()
            except Exception as exc:
                LOGGER.error("Could not read the sitemap: %s", exc)
                return 1

            if not sitemap_urls:
                LOGGER.error("No article URLs were found in the sitemap.")
                return 1

            scraped = scrape_article_list(sitemap_urls, limit=limit, workers=workers)
            if not scraped:
                LOGGER.error("No articles could be scraped.")
                return 1

            rows = [
                InputRow(url_id=index, url=article.url)
                for index, article in enumerate(scraped, start=1)
            ]
            write_input_excel(rows, args.input)

            for row, article in zip(rows, scraped):
                save_article(article, row.url_id, args.articles_dir)

            LOGGER.info("Saved the first %s scraped article files.", len(scraped))

        # A custom --limit is honoured even when the workbook already exists.
        if limit > 0 and len(rows) > limit:
            rows = rows[:limit]

    if not rows:
        LOGGER.error("Nothing to analyse: no valid URL rows were found.")
        return 1

    # If the URL list is older than the article files, fill the gaps.
    if not args.skip_scrape:
        scrape_missing_articles(
            rows,
            workers=workers,
            articles_dir=args.articles_dir,
            force=args.rescrape and not args.refresh_urls,
        )

    # ------------------------------------------------------------------
    # 2. Analysis
    # ------------------------------------------------------------------
    LOGGER.info("Analysing %s articles...", len(rows))
    metrics: list[dict[str, Any]] = []
    missing = 0

    for row in rows:
        title, body = read_article(row.url_id, args.articles_dir)
        if not title and not body:
            missing += 1
            LOGGER.warning("Article file missing for URL_ID %s; writing zero values.", row.url_id)
            metrics.append(empty_metrics())
            continue
        metrics.append(
            analyze_article(title, body, stopwords, positive_words, negative_words)
        )

    if missing:
        LOGGER.warning("%s article file(s) were missing during analysis.", missing)

    # ------------------------------------------------------------------
    # 3. Output
    # ------------------------------------------------------------------
    args.output.parent.mkdir(parents=True, exist_ok=True)
    write_output_excel(rows, metrics, args.output)

    elapsed = time.time() - start_time
    LOGGER.info(
        "Finished: %s rows, %s missing article files, %.1f seconds",
        len(rows),
        missing,
        elapsed,
    )
    LOGGER.info("Output: %s", args.output.resolve())
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
