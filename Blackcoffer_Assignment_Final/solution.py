#!/usr/bin/env python3
"""
solution.py
===========

Part 2 of the Blackcoffer "Data Extraction and Text Analysis" assignment.

Pipeline
--------
1. Read ``Input.xlsx`` (URL_ID, URL).
2. Download every article and extract only its title + main article body.
   Each article is stored in ``extracted_articles/<URL_ID>.txt``.
3. Load the custom stop-word files and the positive/negative dictionaries.
4. Compute every variable exactly as specified in the assignment.
5. Write ``Output Data Structure.xlsx`` and ``Output Data Structure.csv``.

The script is resumable: an existing, non-empty ``extracted_articles/<ID>.txt``
is re-used unless ``--overwrite`` is supplied.  Dead links and HTTP errors are
logged to ``failed_urls.csv`` and produce an all-zero row instead of crashing
the whole run.

Usage
-----
    python solution.py
    python solution.py --limit 5                 # quick smoke test
    python solution.py --overwrite               # re-download everything
    python solution.py --help

Required packages: requests, beautifulsoup4, pandas, openpyxl, nltk, tqdm.
"""

from __future__ import annotations

import argparse
import logging
import re
import string
import sys
import time
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Set, Tuple

import nltk
import pandas as pd
import requests
from bs4 import BeautifulSoup, Comment, NavigableString, Tag
from nltk.corpus import stopwords as nltk_stopword_corpus
from nltk.tokenize import sent_tokenize, word_tokenize
from requests.adapters import HTTPAdapter
from tqdm import tqdm
from urllib3.util.retry import Retry

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

PROJECT_ROOT = Path(__file__).resolve().parent

DEFAULT_INPUT = PROJECT_ROOT / "Input.xlsx"
DEFAULT_OUTPUT_XLSX = PROJECT_ROOT / "Output Data Structure.xlsx"
DEFAULT_OUTPUT_CSV = PROJECT_ROOT / "Output Data Structure.csv"
DEFAULT_ARTICLES_DIR = PROJECT_ROOT / "extracted_articles"
DEFAULT_STOPWORDS_DIR = PROJECT_ROOT / "StopWords"
DEFAULT_MASTER_DIR = PROJECT_ROOT / "MasterDictionary"
DEFAULT_FAILURES_CSV = PROJECT_ROOT / "failed_urls.csv"
DEFAULT_LOG_FILE = PROJECT_ROOT / "solution.log"

DEFAULT_DELAY = 0.5
DEFAULT_TIMEOUT = 30.0
DEFAULT_RETRIES = 5
DEFAULT_MIN_ARTICLE_WORDS = 10

MASTER_POSITIVE_FILE = "positive-words.txt"
MASTER_NEGATIVE_FILE = "negative-words.txt"

STOPWORD_FILES = (
    "StopWords_Auditor.txt",
    "StopWords_Currencies.txt",
    "StopWords_DatesandNumbers.txt",
    "StopWords_Generic.txt",
    "StopWords_GenericLong.txt",
    "StopWords_Geographic.txt",
    "StopWords_Names.txt",
)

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

INTEGER_COLUMNS = {
    "URL_ID",
    "POSITIVE SCORE",
    "NEGATIVE SCORE",
    "COMPLEX WORD COUNT",
    "WORD COUNT",
    "PERSONAL PRONOUNS",
}

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0 Safari/537.36 "
    "(compatible; BlackcofferAssignment/1.0; educational data extraction)"
)

PERSONAL_PRONOUN_RE = re.compile(r"\b(I|we|We|my|My|ours|Ours|us)\b")

# Tokens that NLTK produces for English contractions.  They are not real
# dictionary words and would otherwise inflate WORD COUNT.
CONTRACTION_FRAGMENTS = {"n't", "'s", "'re", "'ve", "'ll", "'d", "'m"}

TOKEN_EDGE_CHARS = string.punctuation + "“”‘’«»—–…·•"

# Common page furniture that must never be treated as article text.
SKIP_TAGS = {
    "script",
    "style",
    "noscript",
    "template",
    "svg",
    "iframe",
    "form",
    "button",
    "input",
    "select",
    "textarea",
    "nav",
    "footer",
    "aside",
    "head",
}

REMOVE_SELECTORS = (
    ".sharedaddy",
    ".jp-relatedposts",
    ".jp-relatedposts-headline",
    ".sd-sharing",
    ".sd-social",
    ".td-post-sharing",
    ".td-social-sharing",
    ".td-post-source-tags",
    ".td-post-next-prev",
    ".td-post-author-name",
    ".td-author-name",
    ".author-box",
    ".author-bio",
    ".related-posts",
    ".td_block_related_posts",
    ".crp_related",
    ".yarpp-related",
    ".comments",
    "#comments",
    ".comment-respond",
    ".newsletter",
    ".subscribe",
    ".wp-block-buttons",
    ".wp-block-social-links",
    ".post-navigation",
    ".nav-links",
    ".breadcrumb",
    ".breadcrumbs",
    ".cookie",
    ".advertisement",
    ".ad-container",
    ".td-post-header",
    ".entry-header",
    "img",
    "picture",
    "source",
)

# Removes elements whose class/id strongly suggests sharing, navigation,
# related content, author bio, advertising, etc.
BAD_ATTR_RE = re.compile(
    r"(?:^|[\s_-])(?:"
    r"related|share|sharing|social|author(?:-bio|-box)?|comment|"
    r"newsletter|subscribe|advert|promo|sidebar|breadcrumb|cookie|"
    r"tags?|post-navigation|pagination|yarpp|wppr|crp"
    r")(?:$|[\s_-])",
    re.IGNORECASE,
)

CONTENT_SELECTORS = (
    "article .td-post-content",
    "article .entry-content",
    "article .post-content",
    ".td-post-content",
    ".entry-content",
    ".post-content",
    "article",
    "main article",
    "main",
)

BLOCK_TAGS = {
    "h1",
    "h2",
    "h3",
    "h4",
    "h5",
    "h6",
    "p",
    "li",
    "blockquote",
    "pre",
    "figcaption",
    "tr",
    "dt",
    "dd",
}
HEADING_TAGS = {"h1", "h2", "h3", "h4", "h5", "h6"}

JUNK_LINE_PATTERNS = (
    r"^advertisement$",
    r"^advertisements?$",
    r"^share(?:\s+(?:this|on|article|post))?\s*:?$",
    r"^share\s*:?$",
    r"^tweet$",
    r"^related(?:\s+(?:articles?|posts?|content))?\s*:?$",
    r"^more from author$",
    r"^more stories$",
    r"^you (?:may|might) also like$",
    r"^recommended(?: for you)?$",
    r"^also read$",
    r"^read more$",
    r"^tags?\s*:?$",
    r"^posted (?:on|in)\b.*$",
    r"^leave a (?:reply|comment)$",
    r"^comments?$",
    r"^about the author$",
    r"^author bio$",
    r"^disclaimer$",
    r"^subscribe\b.*$",
    r"^sign up\b.*$",
    r"^follow us\b.*$",
    r"^copyright\b.*$",
    r"^all rights reserved\.?$",
    r"^the post .* appeared first on .*$",
    r"^blackcoffer insights\b.*$",
    r"^contact\b.*\b(?:e-?mail|whatsapp|linkedin|reach me)\b.*$",
    r"^.*\bplease reach me\b.*$",
    r"^.*\b(?:e-?mail)\s*:\s*\S+@\S+.*$",
    r"^.*\bwa\.me/.*$",
)
JUNK_LINE_RES = tuple(re.compile(pattern, re.IGNORECASE) for pattern in JUNK_LINE_PATTERNS)

CONTRACTION_PATTERNS = (
    (re.compile(r"\bcan't\b", re.IGNORECASE), "cannot"),
    (re.compile(r"\bwon't\b", re.IGNORECASE), "will not"),
    (re.compile(r"\bshan't\b", re.IGNORECASE), "shall not"),
    (re.compile(r"n't\b", re.IGNORECASE), " not"),
    (re.compile(r"'re\b", re.IGNORECASE), " are"),
    (re.compile(r"'ve\b", re.IGNORECASE), " have"),
    (re.compile(r"'ll\b", re.IGNORECASE), " will"),
    (re.compile(r"'d\b", re.IGNORECASE), " would"),
    (re.compile(r"'m\b", re.IGNORECASE), " am"),
    (re.compile(r"'s\b", re.IGNORECASE), " is"),
)

LOGGER = logging.getLogger("solution")


# ---------------------------------------------------------------------------
# Logging / errors
# ---------------------------------------------------------------------------

class ResourceError(RuntimeError):
    """Raised when a required dictionary/stop-word file is missing."""


class ArticleExtractionError(RuntimeError):
    """Raised when a page does not contain usable article text."""


def setup_logging(log_file: Path, verbose: bool = False) -> None:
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
    except OSError as exc:
        LOGGER.warning("Could not open log file %s: %s", log_file, exc)

    logging.getLogger("urllib3").setLevel(logging.WARNING)
    logging.getLogger("requests").setLevel(logging.WARNING)


# ---------------------------------------------------------------------------
# NLTK setup
# ---------------------------------------------------------------------------

NLTK_REQUIRED_RESOURCES = (
    ("tokenizers/punkt", "punkt"),
    ("corpora/stopwords", "stopwords"),
)
# NLTK >= 3.9 uses punkt_tab internally; NLTK 3.8 does not need it.
NLTK_OPTIONAL_RESOURCES = (("tokenizers/punkt_tab", "punkt_tab"),)


def _missing_nltk_resources(resources) -> List[str]:
    missing: List[str] = []
    for resource_path, package in resources:
        try:
            nltk.data.find(resource_path)
        except LookupError:
            missing.append(package)
    return missing


def ensure_nltk_data() -> None:
    """Make sure the NLTK resources used by this script are present."""
    missing_packages = _missing_nltk_resources(NLTK_REQUIRED_RESOURCES)
    missing_optional = _missing_nltk_resources(NLTK_OPTIONAL_RESOURCES)

    packages_to_download = list(dict.fromkeys(missing_packages + missing_optional))
    if packages_to_download:
        LOGGER.info("Downloading missing NLTK data: %s", ", ".join(packages_to_download))
        for package in packages_to_download:
            try:
                nltk.download(package, quiet=True)
            except Exception as exc:  # network/proxy problems
                LOGGER.debug("NLTK download failed for %s: %s", package, exc)

    still_missing = _missing_nltk_resources(NLTK_REQUIRED_RESOURCES)

    # Verify the tokenizers actually work.  This catches the NLTK 3.9+
    # punkt_tab requirement without breaking NLTK 3.8 installations.
    try:
        sent_tokenize("Tokenizer check.")
        word_tokenize("Tokenizer check.")
    except LookupError:
        try:
            nltk.download("punkt_tab", quiet=True)
            sent_tokenize("Tokenizer check.")
            word_tokenize("Tokenizer check.")
        except LookupError:
            still_missing.append("punkt_tab")

    if still_missing:
        raise RuntimeError(
            "Missing NLTK data: "
            + ", ".join(dict.fromkeys(still_missing))
            + ". Run: python -m nltk.downloader punkt punkt_tab stopwords"
        )


# ---------------------------------------------------------------------------
# File / dictionary loading
# ---------------------------------------------------------------------------

def read_text_file(path: Path) -> str:
    """Read a text file, tolerating UTF-8, UTF-8-BOM and latin-1/cp1252."""
    raw = path.read_bytes()
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    # latin-1 cannot fail, but keep a defensive return.
    return raw.decode("latin-1", errors="replace")


def load_master_dictionary(path: Path) -> Set[str]:
    """
    Load a Bing-Liu-style opinion lexicon.

    The Blackcoffer files are plain one-word-per-line lists using latin-1
    encoding.  Blank lines and comment lines starting with ';' or '#' are
    skipped.  Entries are lower-cased for case-insensitive matching.
    """
    words: Set[str] = set()
    for line in read_text_file(path).splitlines():
        line = line.strip().lstrip("\ufeff")
        if not line or line.startswith((";", "#")):
            continue
        words.add(line.lower())
    return words


def load_custom_stopwords(stopwords_dir: Path) -> Set[str]:
    """
    Read all seven custom stop-word files.

    Entries look like ``WORD | Description``; only the left-hand side is a
    stop word.  A few entries contain multiple words, so both the whole entry
    and its individual alphabetic tokens are added.
    """
    stopwords: Set[str] = set()

    for filename in STOPWORD_FILES:
        path = stopwords_dir / filename
        for line in read_text_file(path).splitlines():
            line = line.strip().lstrip("\ufeff")
            if not line or line.startswith((";", "#")):
                continue

            entry = line.split("|", 1)[0].strip().lower()
            if not entry:
                continue

            stopwords.add(entry)
            if " " in entry:
                for token in re.findall(r"[a-z]+(?:'[a-z]+)?", entry):
                    stopwords.add(token)

    return stopwords


def validate_resource_files(stopwords_dir: Path, master_dir: Path) -> None:
    """Fail early with a helpful message if any required file is missing."""
    required = [master_dir / MASTER_POSITIVE_FILE, master_dir / MASTER_NEGATIVE_FILE]
    required.extend(stopwords_dir / filename for filename in STOPWORD_FILES)

    missing = [str(path) for path in required if not path.is_file()]
    if missing:
        bullet_list = "\n  - " + "\n  - ".join(missing)
        raise ResourceError(
            "Required dictionary/stop-word files are missing:"
            + bullet_list
            + "\n\nPlace the supplied MasterDictionary/ and StopWords/ folders "
            "next to solution.py, or use --master-dir / --stopwords-dir."
        )

    empty = [str(path) for path in required if path.stat().st_size == 0]
    if empty:
        raise ResourceError("These resource files are empty:\n  - " + "\n  - ".join(empty))


def load_all_resources(
    stopwords_dir: Path,
    master_dir: Path,
) -> Tuple[Set[str], Set[str], Set[str]]:
    """
    Load and prepare the three word sets.

    Returns
    -------
    (positive_words, negative_words, custom_stopwords)
        Positive/negative words already have the custom stop words removed,
        exactly as required by the assignment.
    """
    custom_stopwords = load_custom_stopwords(stopwords_dir)
    positive_words = load_master_dictionary(master_dir / MASTER_POSITIVE_FILE)
    negative_words = load_master_dictionary(master_dir / MASTER_NEGATIVE_FILE)

    positive_words -= custom_stopwords
    negative_words -= custom_stopwords

    return positive_words, negative_words, custom_stopwords


# ---------------------------------------------------------------------------
# Text normalisation and NLP metrics
# ---------------------------------------------------------------------------

def normalize_text(text: str) -> str:
    """Light, lossless text cleanup that preserves sentence boundaries."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = unicodedata.normalize("NFC", text)
    text = text.replace("\xa0", " ").replace("’", "'").replace("‘", "'")

    cleaned_lines: List[str] = []
    for line in text.split("\n"):
        line = re.sub(r"[ \t\f\v]+", " ", line).strip()
        cleaned_lines.append(line)

    text = "\n".join(cleaned_lines)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def expand_contractions(text: str) -> str:
    """
    Expand common English contractions before tokenisation.

    This prevents NLTK's ``n't`` / ``'s`` fragments from being counted as
    separate words while still using ``nltk.word_tokenize`` as required.
    """
    for pattern, replacement in CONTRACTION_PATTERNS:
        text = pattern.sub(replacement, text)
    return text


def normalize_word_token(token: str) -> Optional[str]:
    """
    Return a word token without surrounding punctuation.

    Pure punctuation/number tokens, URLs, e-mail addresses, path/code
    fragments and NLTK contraction fragments are rejected; ordinary words
    (including internal hyphens and apostrophes) are preserved.
    """
    raw = token.strip()
    if not raw:
        return None
    if raw.startswith(("'", "’")) or raw.lower() in CONTRACTION_FRAGMENTS:
        return None

    cleaned = raw.strip(TOKEN_EDGE_CHARS)
    if not cleaned:
        return None
    if not any(character.isalpha() for character in cleaned):
        return None

    # Page furniture such as URLs, e-mail addresses and code snippets is not
    # prose and would badly distort word length / syllable metrics.
    if (
        re.search(r"https?://|www\.|[@/\\]", raw, re.IGNORECASE)
        or re.match(r"^https?$", cleaned, re.IGNORECASE)
        or re.search(
            r"\.(?:com|org|net|io|co|in|us|uk|gov|edu|ai|app|dev|info|biz)\b",
            cleaned,
            re.IGNORECASE,
        )
        or "=" in cleaned
        or "_" in cleaned
        or len(cleaned) > 45
    ):
        return None

    return cleaned


def count_syllables(word: str) -> int:
    """
    Count syllables using the assignment's rule.

    Count each vowel (a, e, i, o, u, y), subtract one syllable when the word
    ends in "es" or "ed", and never return less than 1 for a valid word.
    """
    letters = re.sub(r"[^a-z]", "", word.lower())
    if not letters:
        return 0

    syllables = sum(1 for character in letters if character in "aeiouy")
    if letters.endswith(("es", "ed")):
        syllables -= 1

    return max(1, syllables)


@dataclass(frozen=True)
class TextMetrics:
    """The fourteen assignment variables for one article."""

    positive_score: int
    negative_score: int
    polarity_score: float
    subjectivity_score: float
    avg_sentence_length: float
    percentage_complex_words: float
    fog_index: float
    avg_words_per_sentence: float
    complex_word_count: int
    word_count: int
    syllable_per_word: float
    personal_pronouns: int
    avg_word_length: float

    def as_dict(self) -> Dict[str, float]:
        return {
            "POSITIVE SCORE": self.positive_score,
            "NEGATIVE SCORE": self.negative_score,
            "POLARITY SCORE": self.polarity_score,
            "SUBJECTIVITY SCORE": self.subjectivity_score,
            "AVG SENTENCE LENGTH": self.avg_sentence_length,
            "PERCENTAGE OF COMPLEX WORDS": self.percentage_complex_words,
            "FOG INDEX": self.fog_index,
            "AVG NUMBER OF WORDS PER SENTENCE": self.avg_words_per_sentence,
            "COMPLEX WORD COUNT": self.complex_word_count,
            "WORD COUNT": self.word_count,
            "SYLLABLE PER WORD": self.syllable_per_word,
            "PERSONAL PRONOUNS": self.personal_pronouns,
            "AVG WORD LENGTH": self.avg_word_length,
        }


def analyze_text(
    text: str,
    positive_words: Set[str],
    negative_words: Set[str],
    custom_stopwords: Set[str],
    english_stopwords: Set[str],
) -> TextMetrics:
    """
    Compute the exact assignment variables for one article.

    Key distinctions required by the brief
    --------------------------------------
    * Sentiment words use lower-case, punctuation-cleaned tokens that are
      *not* in the custom StopWords/ folder.
    * WORD COUNT uses lower-case, punctuation-cleaned tokens that are *not*
      in NLTK's English stop-word list.
    * Language metrics (sentence length, complex words, syllables, word
      length) use all valid word tokens, not the stop-word-filtered ones.

    Zero-length or all-punctuation documents return all-zero metrics.
    """
    if not text or not text.strip():
        return TextMetrics(0, 0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0, 0, 0.0, 0, 0.0)

    original_text = normalize_text(text)
    analysis_text = expand_contractions(original_text)

    sentences = sent_tokenize(analysis_text)
    raw_tokens = word_tokenize(analysis_text)

    word_tokens: List[str] = []
    for raw_token in raw_tokens:
        token = normalize_word_token(raw_token)
        if token is not None:
            word_tokens.append(token)

    lower_tokens = [token.lower() for token in word_tokens]

    total_words = len(lower_tokens)
    total_sentences = len(sentences)

    # --- Sentiment tokens: custom stop words -------------------------------
    sentiment_tokens = [
        token for token in lower_tokens if token not in custom_stopwords
    ]
    total_cleaned_words = len(sentiment_tokens)

    positive_score = sum(1 for token in sentiment_tokens if token in positive_words)
    negative_score = sum(1 for token in sentiment_tokens if token in negative_words)

    polarity_score = (positive_score - negative_score) / (
        (positive_score + negative_score) + 0.000001
    )
    subjectivity_score = (positive_score + negative_score) / (
        total_cleaned_words + 0.000001
    )

    # --- Language metrics: all valid words --------------------------------
    avg_sentence_length = (
        total_words / total_sentences if total_sentences else 0.0
    )
    avg_words_per_sentence = avg_sentence_length  # assignment defines it identically

    syllables_per_token = [count_syllables(token) for token in word_tokens]
    complex_word_count = sum(
        1 for syllables in syllables_per_token if syllables > 2
    )
    percentage_complex_words = (
        complex_word_count / total_words if total_words else 0.0
    )

    fog_index = 0.4 * (avg_sentence_length + percentage_complex_words)

    # --- WORD COUNT: NLTK English stop words ------------------------------
    word_count = sum(1 for token in lower_tokens if token not in english_stopwords)

    # --- Syllables / word length -----------------------------------------
    total_syllables = sum(syllables_per_token)
    syllable_per_word = total_syllables / total_words if total_words else 0.0

    avg_word_length = (
        sum(len(token) for token in word_tokens) / total_words
        if total_words
        else 0.0
    )

    # --- Personal pronouns (case-sensitive, original text) ----------------
    personal_pronouns = len(PERSONAL_PRONOUN_RE.findall(original_text))

    return TextMetrics(
        positive_score=positive_score,
        negative_score=negative_score,
        polarity_score=polarity_score,
        subjectivity_score=subjectivity_score,
        avg_sentence_length=avg_sentence_length,
        percentage_complex_words=percentage_complex_words,
        fog_index=fog_index,
        avg_words_per_sentence=avg_words_per_sentence,
        complex_word_count=complex_word_count,
        word_count=word_count,
        syllable_per_word=syllable_per_word,
        personal_pronouns=personal_pronouns,
        avg_word_length=avg_word_length,
    )


# ---------------------------------------------------------------------------
# Article scraping / extraction
# ---------------------------------------------------------------------------

class ArticleScraper:
    """Polite HTTP client for article pages."""

    def __init__(
        self,
        *,
        delay: float = DEFAULT_DELAY,
        timeout: float = DEFAULT_TIMEOUT,
        retries: int = DEFAULT_RETRIES,
    ) -> None:
        self.delay = max(0.0, delay)
        self.timeout = timeout
        self._last_request_at = 0.0
        self.session = self._build_session(retries)

    @staticmethod
    def _build_session(retries: int) -> requests.Session:
        session = requests.Session()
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
                "User-Agent": USER_AGENT,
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

    def fetch_html(self, url: str) -> bytes:
        """Download a page and return its raw bytes."""
        self._wait()
        try:
            response = self.session.get(
                url,
                timeout=(10, self.timeout),
                allow_redirects=True,
            )
            response.raise_for_status()

            content_type = response.headers.get("Content-Type", "").lower()
            if content_type and not any(
                marker in content_type for marker in ("html", "xml")
            ):
                raise ArticleExtractionError(
                    f"Unexpected Content-Type for {url}: {content_type}"
                )

            return response.content
        finally:
            self._last_request_at = time.monotonic()

    def close(self) -> None:
        self.session.close()


def extract_title(soup: BeautifulSoup, url: str) -> str:
    """Extract a clean article title, with sensible metadata fallbacks."""
    title = ""

    selectors = (
        "h1.entry-title",
        "article h1",
        "main h1",
        "h1",
    )
    for selector in selectors:
        node = soup.select_one(selector)
        if node:
            candidate = node.get_text(" ", strip=True)
            if candidate:
                title = candidate
                break

    if not title:
        for attributes in (
            {"property": "og:title"},
            {"name": "twitter:title"},
        ):
            meta = soup.find("meta", attrs=attributes)
            if meta and meta.get("content"):
                title = str(meta["content"]).strip()
                break

    if not title and soup.title:
        title = soup.title.get_text(" ", strip=True)

    title = re.sub(r"\s+", " ", title).strip()
    # Remove the site name suffix, e.g. "Article - Blackcoffer Insights".
    title = re.sub(
        r"\s*[|\-–—]\s*(?:Blackcoffer(?:\s+Insights)?|Insights)\s*$",
        "",
        title,
        flags=re.IGNORECASE,
    ).strip()

    if not title:
        slug = url.rstrip("/").rsplit("/", 1)[-1]
        title = slug.replace("-", " ").replace("_", " ").title()

    return title


def choose_content(soup: BeautifulSoup) -> Optional[Tag]:
    """
    Pick the most article-like content container.

    The first selector that yields a reasonably long block wins; otherwise
    the longest candidate is used.
    """
    candidates: List[Tuple[object, int]] = []
    seen = set()

    for selector in CONTENT_SELECTORS:
        for node in soup.select(selector):
            node_identity = id(node)
            if node_identity in seen:
                continue
            seen.add(node_identity)
            text_length = len(node.get_text(" ", strip=True))
            candidates.append((node, text_length))
            if text_length >= 300:
                return node

    if not candidates:
        return None
    return max(candidates, key=lambda item: item[1])[0]


def clean_content_container(content: Tag) -> None:
    """Remove navigation, sharing, related-post, author-bio and ad blocks."""
    # Exact known selectors.
    for selector in REMOVE_SELECTORS:
        for node in content.select(selector):
            node.decompose()

    # Tags that never contain article prose.
    for node in content.find_all(
        ["script", "style", "noscript", "iframe", "form", "button", "input", "nav", "footer", "aside"]
    ):
        node.decompose()

    # Attribute-based removal (handles new/unknown theme class names).
    for node in list(content.find_all(True)):
        if node.parent is None:
            continue
        classes = " ".join(node.get("class", []) or [])
        element_id = node.get("id") or ""
        attribute_text = f"{classes} {element_id}".strip()
        if attribute_text and BAD_ATTR_RE.search(attribute_text):
            node.decompose()


def _clean_line(text: str) -> str:
    text = text.replace("\xa0", " ").replace("\u200b", "")
    text = re.sub(r"\s+", " ", text).strip()
    return text


def collect_text_blocks(content: Tag) -> List[str]:
    """
    Walk a BeautifulSoup subtree and collect paragraph-like blocks.

    Collecting block-level elements (instead of one giant ``get_text`` call)
    keeps paragraphs/headings separate, which improves sentence tokenisation.
    """
    blocks: List[str] = []

    def add_block(text: str, *, is_heading: bool = False) -> None:
        text = _clean_line(text)
        if not text:
            return
        if any(pattern.match(text) for pattern in JUNK_LINE_RES):
            return
        if is_heading and text[-1] not in ".!?;:":
            text += "."
        if blocks and blocks[-1] == text:
            return
        blocks.append(text)

    def walk(node: object) -> None:
        if isinstance(node, Comment):
            return
        if isinstance(node, NavigableString):
            add_block(str(node))
            return

        name = getattr(node, "name", None)
        if not name:
            return
        if name in SKIP_TAGS:
            return

        if name in BLOCK_TAGS:
            add_block(node.get_text(" ", strip=True), is_heading=name in HEADING_TAGS)
            return

        # If this element contains block children, recurse into them;
        # otherwise take the element's complete inline text.
        if node.find(BLOCK_TAGS):
            for child in node.children:
                walk(child)
        else:
            add_block(node.get_text(" ", strip=True))

    walk(content)
    return blocks


def extract_article(
    html: bytes,
    url: str,
    *,
    min_article_words: int = DEFAULT_MIN_ARTICLE_WORDS,
) -> Tuple[str, str]:
    """
    Extract ``(title, body)`` from an article page.

    Raises
    ------
    ArticleExtractionError
        If no usable article body can be found or the body is too short.
    """
    soup = BeautifulSoup(html, "html.parser")

    # Remove scripts/styles before doing anything else.
    for node in soup.find_all(
        ["script", "style", "noscript", "template", "svg", "iframe"]
    ):
        node.decompose()

    title = extract_title(soup, url)

    content = choose_content(soup)
    if content is None:
        raise ArticleExtractionError(f"No content container found for {url}")

    clean_content_container(content)
    blocks = collect_text_blocks(content)

    # Remove a duplicated title at the top of the body.
    if blocks and title:
        if re.sub(r"[^a-z0-9]+", "", blocks[0].lower()) == re.sub(
            r"[^a-z0-9]+", "", title.lower()
        ):
            blocks.pop(0)

    body = strip_trailing_author_boilerplate("\n".join(blocks).strip())
    word_count = len(re.findall(r"[A-Za-z]+", body))

    # Fallback: some pages hide the body in an unusual container.
    if word_count < min_article_words:
        for fallback_selector in ("article", "main"):
            fallback = soup.select_one(fallback_selector)
            if fallback is None:
                continue
            clean_content_container(fallback)
            fallback_blocks = collect_text_blocks(fallback)
            fallback_body = "\n".join(fallback_blocks).strip()
            fallback_words = len(re.findall(r"[A-Za-z]+", fallback_body))
            if fallback_words > word_count:
                body = fallback_body
                word_count = fallback_words
            if word_count >= min_article_words:
                break

    if word_count < min_article_words:
        raise ArticleExtractionError(
            f"Article body too short for {url} ({word_count} words)"
        )

    return title, body


# Trailing author/company contact blocks that are not part of the article.
TRAILING_BOILERPLATE_RES = tuple(
    re.compile(pattern, re.IGNORECASE)
    for pattern in (
        r"^here are my contact details:?$",
        r"^skype:\s*asbidyarthy\b",
        r"^telegram:\s*@asbidyarthy\b",
        r"^whatsapp:\s*\+?91[\s-]*9717367468\b",
        r"^for project discussions and daily updates\b",
        r"^(?:name:\s*)?ajay bidyarthy$",
        r"^firm name:\s*blackcoffer\b",
        r"^founder\s*&\s*ceo\s*\|\s*blackcoffer\b",
        r"^blackcoffer is an?\b.{0,100}\b(?:firm|company)\b",
        r"^this project was done by the blackcoffer team\b",
        r"^youtube explanation\.?$",
    )
)
TRAILING_HEADING_RE = re.compile(
    r"^(?:\d+\s*[.)-]?\s*)?(?:contact(?:\s+details|\s+us)?|connect|about\s+us|"
    r"point\s+of\s+contact|author(?:\s+bio)?|about\s+the\s+author)\.?:?$",
    re.IGNORECASE,
)


def strip_trailing_author_boilerplate(text: str) -> str:
    """
    Drop a trailing author contact/bio block from saved article text.

    Several posts end with the author's contact card ("Here are my contact
    details", Skype/WhatsApp/Telegram handles) or a proposal footer
    ("Point of Contact", "About Us").  Those lines are page furniture, not
    article prose, so they are removed.  The search is restricted to the last
    40 lines and never leaves a suspiciously short document.
    """
    if not text or not text.strip():
        return text

    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    signal_index: Optional[int] = None

    for index in range(max(0, len(lines) - 40), len(lines)):
        candidate = _clean_line(lines[index]).lower()
        if not candidate:
            continue
        if any(pattern.search(candidate) for pattern in TRAILING_BOILERPLATE_RES):
            signal_index = index
            break

    if signal_index is None:
        # A page can end with a dangling "Contact Details." heading even when
        # the contact card itself was not captured.
        trailing = len(lines)
        while trailing > 0:
            candidate = _clean_line(lines[trailing - 1])
            if not candidate:
                trailing -= 1
                continue
            if TRAILING_HEADING_RE.match(candidate):
                trailing -= 1
                continue
            break
        if trailing < len(lines):
            cleaned = "\n".join(lines[:trailing]).rstrip()
            if len(cleaned) >= 100:
                return cleaned
        return text

    cutoff = signal_index
    while cutoff > 0:
        previous = _clean_line(lines[cutoff - 1])
        if not previous:
            cutoff -= 1
            continue
        if TRAILING_HEADING_RE.match(previous) or re.match(
            r"^(?:name:\s*)?ajay bidyarthy$", previous, re.IGNORECASE
        ):
            cutoff -= 1
            continue
        break

    cleaned = "\n".join(lines[:cutoff]).rstrip()
    if len(cleaned) < 100:
        return text
    return cleaned


def build_article_text(title: str, body: str) -> str:
    """
    Combine title and body into the text stored in extracted_articles/.

    A terminal period is added to the title when needed so that sentence
    tokenisation does not merge the title with the first body sentence.
    """
    title = title.strip()
    if title and title[-1] not in ".!?":
        title += "."

    if title and body:
        return f"{title}\n\n{body.strip()}"
    return (title or body).strip()


def write_text_atomic(path: Path, text: str) -> None:
    """Write UTF-8 text atomically to avoid half-written article files."""
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + ".tmp")
    temporary.write_text(text, encoding="utf-8")
    temporary.replace(path)


# ---------------------------------------------------------------------------
# Input/output helpers
# ---------------------------------------------------------------------------

def read_input_file(input_path: Path) -> pd.DataFrame:
    """Read and validate Input.xlsx."""
    if not input_path.is_file():
        raise FileNotFoundError(
            f"Input file not found: {input_path}\n"
            "Run 'python crawl_urls.py' first, or pass --input."
        )

    dataframe = pd.read_excel(input_path, engine="openpyxl")
    dataframe.columns = [str(column).strip() for column in dataframe.columns]

    missing_columns = [
        column for column in ("URL_ID", "URL") if column not in dataframe.columns
    ]
    if missing_columns:
        raise ValueError(
            f"{input_path} must contain URL_ID and URL columns; "
            f"missing: {', '.join(missing_columns)}"
        )

    dataframe = dataframe[["URL_ID", "URL"]].copy()
    dataframe["URL_ID"] = pd.to_numeric(dataframe["URL_ID"], errors="coerce")
    dataframe = dataframe.dropna(subset=["URL_ID", "URL"])
    dataframe["URL"] = dataframe["URL"].astype(str).str.strip()
    dataframe = dataframe[dataframe["URL"] != ""]
    dataframe["URL_ID"] = dataframe["URL_ID"].astype(int)

    # Duplicate URLs would produce duplicate rows in the final output.
    dataframe = dataframe.drop_duplicates(subset=["URL"], keep="first")
    dataframe = dataframe.sort_values("URL_ID", kind="stable").reset_index(drop=True)

    if dataframe.empty:
        raise ValueError(f"{input_path} does not contain any usable rows.")

    return dataframe


def write_outputs(
    dataframe: pd.DataFrame,
    xlsx_path: Path,
    csv_path: Path,
) -> None:
    """Write the final Excel and CSV outputs with the exact required columns."""
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    csv_path.parent.mkdir(parents=True, exist_ok=True)

    # --- Excel ------------------------------------------------------------
    temporary_xlsx = xlsx_path.with_name(
        xlsx_path.stem + "_tmp" + xlsx_path.suffix
    )
    try:
        with pd.ExcelWriter(temporary_xlsx, engine="openpyxl") as writer:
            dataframe.to_excel(writer, index=False, sheet_name="Sheet1")
            worksheet = writer.sheets["Sheet1"]
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for column_index, column_name in enumerate(dataframe.columns, start=1):
                letter = worksheet.cell(row=1, column=column_index).column_letter
                if column_name == "URL":
                    worksheet.column_dimensions[letter].width = 90
                    continue
                if column_name == "URL_ID":
                    worksheet.column_dimensions[letter].width = 10
                else:
                    worksheet.column_dimensions[letter].width = max(
                        14, min(28, len(column_name) + 4)
                    )

                if column_name in INTEGER_COLUMNS:
                    number_format = "0"
                else:
                    number_format = "0.000000"

                for row_index in range(2, len(dataframe) + 2):
                    worksheet.cell(
                        row=row_index, column=column_index
                    ).number_format = number_format

        temporary_xlsx.replace(xlsx_path)
    finally:
        if temporary_xlsx.exists():
            try:
                temporary_xlsx.unlink()
            except OSError:
                pass

    # --- CSV (plain UTF-8 keeps the header name exactly "URL_ID") --------
    temporary_csv = csv_path.with_name(csv_path.stem + "_tmp" + csv_path.suffix)
    try:
        dataframe.to_csv(temporary_csv, index=False, encoding="utf-8")
        temporary_csv.replace(csv_path)
    finally:
        if temporary_csv.exists():
            try:
                temporary_csv.unlink()
            except OSError:
                pass


def write_failures(failures: Sequence[Dict[str, object]], path: Path) -> None:
    """Always write failed_urls.csv, even when there were no failures."""
    dataframe = pd.DataFrame(failures, columns=["URL_ID", "URL", "ERROR"])
    path.parent.mkdir(parents=True, exist_ok=True)
    dataframe.to_csv(path, index=False, encoding="utf-8")


# ---------------------------------------------------------------------------
# Main pipeline
# ---------------------------------------------------------------------------

def process_articles(
    input_df: pd.DataFrame,
    *,
    articles_dir: Path,
    positive_words: Set[str],
    negative_words: Set[str],
    custom_stopwords: Set[str],
    english_stopwords: Set[str],
    scraper: ArticleScraper,
    overwrite: bool,
    min_article_words: int,
) -> Tuple[pd.DataFrame, List[Dict[str, object]]]:
    """
    Scrape/resume articles, compute metrics and return (output_df, failures).
    """
    articles_dir.mkdir(parents=True, exist_ok=True)
    rows: List[Dict[str, object]] = []
    failures: List[Dict[str, object]] = []

    total = len(input_df)
    processed = 0
    downloaded = 0
    reused = 0

    for record in tqdm(
        input_df.itertuples(index=False),
        total=total,
        desc="Articles",
        unit="url",
        file=sys.stderr,
    ):
        url_id = int(record.URL_ID)
        url = str(record.URL).strip()
        article_path = articles_dir / f"{url_id}.txt"

        text = ""
        try:
            if article_path.is_file() and article_path.stat().st_size > 5 and not overwrite:
                text = read_text_file(article_path)
                cleaned_text = strip_trailing_author_boilerplate(text)
                if cleaned_text != text:
                    write_text_atomic(article_path, cleaned_text)
                    text = cleaned_text
                reused += 1
            else:
                html = scraper.fetch_html(url)
                title, body = extract_article(
                    html,
                    url,
                    min_article_words=min_article_words,
                )
                text = build_article_text(title, body)
                if not text:
                    raise ArticleExtractionError(f"Empty article text for {url}")
                write_text_atomic(article_path, text)
                downloaded += 1
        except Exception as exc:  # noqa: BLE001 - one bad URL must not stop the run
            failures.append({"URL_ID": url_id, "URL": url, "ERROR": str(exc)})
            LOGGER.warning("Skipping URL_ID %s: %s", url_id, exc)
            LOGGER.debug("Traceback for URL_ID %s", url_id, exc_info=True)
            text = ""

        metrics = analyze_text(
            text,
            positive_words=positive_words,
            negative_words=negative_words,
            custom_stopwords=custom_stopwords,
            english_stopwords=english_stopwords,
        )

        row: Dict[str, object] = {"URL_ID": url_id, "URL": url}
        row.update(metrics.as_dict())
        rows.append(row)

        processed += 1
        if processed % 25 == 0 or processed == total:
            LOGGER.info(
                "Progress: %d/%d processed | downloaded=%d reused=%d failures=%d",
                processed,
                total,
                downloaded,
                reused,
                len(failures),
            )

    dataframe = pd.DataFrame(rows, columns=OUTPUT_COLUMNS)
    return dataframe, failures


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Extract articles and compute the Blackcoffer NLP variables.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT, help="Input Excel file.")
    parser.add_argument(
        "--output-xlsx",
        type=Path,
        default=DEFAULT_OUTPUT_XLSX,
        help="Final Excel output.",
    )
    parser.add_argument(
        "--output-csv",
        type=Path,
        default=DEFAULT_OUTPUT_CSV,
        help="Final CSV output.",
    )
    parser.add_argument(
        "--articles-dir",
        type=Path,
        default=DEFAULT_ARTICLES_DIR,
        help="Folder for <URL_ID>.txt article files.",
    )
    parser.add_argument(
        "--stopwords-dir",
        type=Path,
        default=DEFAULT_STOPWORDS_DIR,
        help="Folder containing the seven custom stop-word files.",
    )
    parser.add_argument(
        "--master-dir",
        type=Path,
        default=DEFAULT_MASTER_DIR,
        help="Folder containing positive-words.txt and negative-words.txt.",
    )
    parser.add_argument(
        "--failures-csv",
        type=Path,
        default=DEFAULT_FAILURES_CSV,
        help="CSV listing URLs that could not be scraped.",
    )
    parser.add_argument(
        "--log-file",
        type=Path,
        default=DEFAULT_LOG_FILE,
        help="Log file path.",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=0,
        help="Process only the first N rows (0 = all rows). Useful for testing.",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=DEFAULT_DELAY,
        help="Polite delay between article requests, in seconds.",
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
        "--min-article-words",
        type=int,
        default=DEFAULT_MIN_ARTICLE_WORDS,
        help="Reject pages with less article text than this.",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="Re-download articles even if extracted_articles/<ID>.txt exists.",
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
    LOGGER.info("Blackcoffer article extraction and NLP analysis")
    LOGGER.info("Input           : %s", args.input)
    LOGGER.info("Output Excel    : %s", args.output_xlsx)
    LOGGER.info("Output CSV      : %s", args.output_csv)
    LOGGER.info("Articles folder : %s", args.articles_dir)
    LOGGER.info("=" * 72)

    started_at = time.monotonic()

    try:
        validate_resource_files(args.stopwords_dir, args.master_dir)
        ensure_nltk_data()

        positive_words, negative_words, custom_stopwords = load_all_resources(
            args.stopwords_dir,
            args.master_dir,
        )
        english_stopwords = set(nltk_stopword_corpus.words("english"))

        LOGGER.info(
            "Resources loaded | positive=%d | negative=%d | custom-stopwords=%d | "
            "nltk-stopwords=%d",
            len(positive_words),
            len(negative_words),
            len(custom_stopwords),
            len(english_stopwords),
        )

        input_df = read_input_file(args.input)
        if args.limit and args.limit > 0:
            input_df = input_df.head(args.limit).copy()
        LOGGER.info("Articles to process: %d", len(input_df))

    except (ResourceError, RuntimeError, FileNotFoundError, ValueError) as exc:
        LOGGER.error("%s", exc)
        return 2

    scraper = ArticleScraper(
        delay=args.delay,
        timeout=args.timeout,
        retries=args.retries,
    )

    try:
        output_df, failures = process_articles(
            input_df,
            articles_dir=args.articles_dir,
            positive_words=positive_words,
            negative_words=negative_words,
            custom_stopwords=custom_stopwords,
            english_stopwords=english_stopwords,
            scraper=scraper,
            overwrite=args.overwrite,
            min_article_words=args.min_article_words,
        )
    finally:
        scraper.close()

    try:
        write_outputs(output_df, args.output_xlsx, args.output_csv)
        write_failures(failures, args.failures_csv)
    except OSError as exc:
        LOGGER.error(
            "Could not write the output files (is the Excel/CSV file open?): %s", exc
        )
        return 3

    elapsed = time.monotonic() - started_at
    LOGGER.info("-" * 72)
    LOGGER.info("Rows written      : %d", len(output_df))
    LOGGER.info("Failed URLs       : %d", len(failures))
    LOGGER.info("Elapsed time      : %.1f seconds", elapsed)
    LOGGER.info("Excel output      : %s", args.output_xlsx)
    LOGGER.info("CSV output        : %s", args.output_csv)
    if failures:
        LOGGER.info("Failure details   : %s", args.failures_csv)
    LOGGER.info("Done.")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
