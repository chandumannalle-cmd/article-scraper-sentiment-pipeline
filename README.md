# Article Scraper & Sentiment Pipeline

An end-to-end Python pipeline that scrapes web articles, extracts clean article text, and computes lexicon-based sentiment and readability metrics. The project reads a list of article URLs, saves each article as a plain-text file (title + body only), analyzes the text using custom stop-word lists and Loughran-McDonald-style positive/negative word dictionaries, and exports a structured Excel report.

> This repository contains the working pipeline code, input/output workbooks, extracted article text, and the dictionary/stop-word resources used by the analysis.

## Features

- **Automated article extraction** – Collects article URLs from a sitemap/index source (`crawl_urls.py`) and/or processes a provided `Input.xlsx` URL list.
- **Clean text scraping** – Downloads each page and extracts only the article **title** and **main body** content, stripping navigation, headers/footers, scripts, ads, and sharing widgets.
- **Resumable/idempotent runs** – Reuses existing `Input.xlsx` and existing `articles/<URL_ID>.txt` files; missing files are downloaded as needed.
- **Custom + NLTK stopword filtering** – Uses the supplied stop-word lists in `StopWords/` for sentiment cleaning and NLTK English stopwords for the `WORD COUNT` metric.
- **Lexicon-based sentiment scoring** – Computes positive/negative scores using the supplied `MasterDictionary/` word lists.
- **Readability analysis** – Computes sentence length, complex-word ratio, syllable density, and Gunning Fog Index.
- **Excel/CSV-friendly output** – Writes `Output Data Structure.xlsx` in the required column order with formatted numeric columns.

---

## Project Structure

```text
.
├── README.md
├── requirements.txt
├── .gitignore
├── solution.py                     # Main end-to-end extraction + NLP analysis pipeline
├── crawl_urls.py                   # URL collection utility (sitemap/REST/HTML fallback)
├── Input.xlsx                      # Input URL list (URL_ID, URL)
├── Output Data Structure.xlsx      # Final computed metrics
├── articles/                       # Extracted article text files (<URL_ID>.txt)
├── MasterDictionary/
│   ├── positive-words.txt
│   └── negative-words.txt
├── StopWords/
│   ├── StopWords_Auditor.txt
│   ├── StopWords_Currencies.txt
│   ├── StopWords_DatesandNumbers.txt
│   ├── StopWords_Generic.txt
│   ├── StopWords_GenericLong.txt
│   ├── StopWords_Geographic.txt
│   └── StopWords_Names.txt
├── MasterDictionary-20261209T182129Z-1-001.zip   # Original supplied dictionary archive
├── StopWords-20261209T182031Z-1-001.zip          # Original supplied stopwords archive
├── Objective.docx                  # Source project brief (reference)
└── Text Analysis.docx              # Source text-analysis definitions (reference)
```

---

## Methodology & Formulas

The analysis follows the text-analysis definitions implemented in `solution.py`.

### 1. Text extraction & cleaning

- Each page is parsed with `requests` + `BeautifulSoup`.
- Only the article title and article body container are kept (site header/nav/footer/sidebar and non-content blocks are excluded).
- Text is normalized (Unicode normalization, whitespace cleanup) before tokenization.
- Sentence tokenization uses NLTK `punkt`/`punkt_tab` (with a regex fallback).
- Word tokenization uses a regex tokenizer that preserves hyphenated words and contractions.

### 2. Stopword and dictionary preparation

- **Custom stopwords**: all files in `StopWords/` are loaded into a single lowercase stopword set.
- **Positive/Negative dictionaries**: words are loaded from `MasterDictionary/positive-words.txt` and `MasterDictionary/negative-words.txt` (lowercased). Words present in the custom stopword set are excluded from sentiment dictionaries.
- **NLTK English stopwords** are used when computing the cleaned `WORD COUNT` (per the implementation).

### 3. Sentiment metrics

Let:

- `Positive Score (P)` = number of cleaned tokens found in the positive dictionary
- `Negative Score (N)` = number of cleaned tokens found in the negative dictionary
- `Total Cleaned Words` = number of tokens remaining after cleaning/token filtering used for sentiment/word-count calculations

Formulas:

- **Positive Score**: `P = count(tokens in positive dictionary)`
- **Negative Score**: `N = count(tokens in negative dictionary)` (reported as a positive count)
- **Polarity Score**: `Polarity Score = (P - N) / ((P + N) + 0.000001)`
- **Subjectivity Score**: `Subjectivity Score = (P + N) / (Total Cleaned Words + 0.000001)`

### 4. Readability metrics

Let:

- `W` = total word count used for readability calculations
- `S` = number of sentences
- `Complex Words (C)` = words with syllable count **> 2**

Syllable counting rule (as implemented): count vowels (`a, e, i, o, u`) in the word; if the word ends with `es` or `ed`, subtract 1 from the syllable count (with a floor of 0). A word is **complex** when its syllable count is greater than 2.

Formulas:

- **Average Sentence Length (ASL)**: `ASL = W / S`
- **Percentage of Complex Words (PCW)**: `PCW = C / W`
- **Fog Index (Gunning Fog)**: `Fog Index = 0.4 * (ASL + PCW)`
- **Average Number of Words Per Sentence**: `W / S` (same as ASL in this implementation)
- **Complex Word Count**: `C`
- **Word Count**: total cleaned words (after stopword/punctuation filtering as implemented)
- **Syllable Per Word**: `Total Syllables / W`
- **Personal Pronouns**: count of `I, we, my, ours, us` (case-insensitive) with exclusions for `US` (country abbreviation), `i.e.`, and roman-numeral/list markers like `i)`.
- **Average Word Length**: `Sum of characters in cleaned words / W`

---

## Installation

### Prerequisites

- Python **3.9+** (3.10+ recommended)
- Internet access for scraping (not required for offline analysis when `articles/` and `Input.xlsx` already exist)

### Setup

```bash
# create and activate a virtual environment (recommended)
python -m venv .venv

# Windows
.venv\Scripts\activate

# macOS/Linux
# source .venv/bin/activate

# install dependencies
pip install -r requirements.txt

# download NLTK tokenizer data used by the pipeline
python -m nltk.downloader punkt punkt_tab stopwords
```

---

## Usage

### Run the full pipeline (scrape + analyze)

```bash
python solution.py
```

This will:

1. Load/validate the local dictionary and stopword resources.
2. Read `Input.xlsx` (or collect URLs if configured to refresh).
3. Download missing article text files into `articles/`.
4. Compute all metrics.
5. Write `Output Data Structure.xlsx`.

### Common options

```bash
# Rebuild Input.xlsx from the live sitemap/index and rescrape articles
python solution.py --refresh-urls --rescrape

# Recompute metrics only using existing local article files (no network)
python solution.py --skip-scrape

# Limit number of URLs/articles processed
python solution.py --limit 100

# Adjust concurrency for downloads
python solution.py --workers 8
```

### Collect URLs only (optional utility)

```bash
python crawl_urls.py
```

`crawl_urls.py` writes `Input.xlsx` with `URL_ID` and `URL` columns. The main analysis pipeline is `solution.py`.

---

## Output

The generated `Output Data Structure.xlsx` contains the following columns (in order):

- `URL_ID`
- `URL`
- `POSITIVE SCORE`
- `NEGATIVE SCORE`
- `POLARITY SCORE`
- `SUBJECTIVITY SCORE`
- `AVG SENTENCE LENGTH`
- `PERCENTAGE OF COMPLEX WORDS`
- `FOG INDEX`
- `AVG NUMBER OF WORDS PER SENTENCE`
- `COMPLEX WORD COUNT`
- `WORD COUNT`
- `SYLLABLE PER WORD`
- `PERSONAL PRONOUNS`
- `AVG WORD LENGTH`

---

## Notes / Troubleshooting

- **Excel file locked (Windows):** close `Input.xlsx` / `Output Data Structure.xlsx` before running the script.
- **NLTK data missing:** run `python -m nltk.downloader punkt punkt_tab stopwords`.
- **Partial scraping failures:** the pipeline logs warnings and continues; rerun to fill missing articles.
- **Large runs take time:** network scraping and parsing can take several minutes depending on site speed and rate limits.

---

## License / Usage

This repository is provided for educational and portfolio demonstration purposes. Review and comply with the target website's terms and robots policies before scraping.
