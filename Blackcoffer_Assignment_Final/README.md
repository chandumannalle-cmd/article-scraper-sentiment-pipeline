# Blackcoffer — Data Extraction & Text Analysis

An end-to-end, reproducible Python solution for the Blackcoffer assignment.

The project has two runnable scripts:

| Script | Purpose |
|---|---|
| `crawl_urls.py` | Collects at least 600 unique article URLs from `https://insights.blackcoffer.com/` and writes `Input.xlsx`. |
| `solution.py` | Downloads each article, extracts the title + main article body, computes the required NLP variables, and writes `Output Data Structure.xlsx` / `.csv`. |

---

## 1. Project structure

```text
Blackcoffer_Assignment/
│
├── crawl_urls.py                  # Part 1: URL crawler
├── solution.py                    # Part 2: scraping + NLP analysis
├── requirements.txt
├── README.md
│
├── MasterDictionary/
│   ├── positive-words.txt
│   └── negative-words.txt
│
├── StopWords/
│   ├── StopWords_Auditor.txt
│   ├── StopWords_Currencies.txt
│   ├── StopWords_DatesandNumbers.txt
│   ├── StopWords_Generic.txt
│   ├── StopWords_GenericLong.txt
│   ├── StopWords_Geographic.txt
│   └── StopWords_Names.txt
│
├── Input.xlsx                     # produced by crawl_urls.py
├── Output Data Structure.xlsx     # produced by solution.py
├── Output Data Structure.csv      # produced by solution.py
│
├── extracted_articles/            # <URL_ID>.txt for every article
│   ├── 1.txt
│   ├── 2.txt
│   └── ...
│
├── failed_urls.csv                # created by solution.py (header-only if none failed)
├── crawl_urls.log
└── solution.log
```

> **Note on the supplied resources.** The `MasterDictionary/` and `StopWords/`
> folders are included so the project runs out of the box. If Blackcoffer
> supplied the files to you separately, replace these copies with the original
> files. Keep the filenames exactly as shown — the scripts look them up by name.

---

## 2. Requirements and installation

**Python 3.9+** is recommended (tested with Python 3.14 on Windows).

### Windows (PowerShell / CMD)

```bat
cd path\to\Blackcoffer_Assignment

python -m venv .venv
.venv\Scripts\activate

python -m pip install --upgrade pip
pip install -r requirements.txt

python -m nltk.downloader punkt punkt_tab stopwords
```

### macOS / Linux

```bash
cd Blackcoffer_Assignment

python3 -m venv .venv
source .venv/bin/activate

python -m pip install --upgrade pip
pip install -r requirements.txt

python -m nltk.downloader punkt punkt_tab stopwords
```

`punkt`/`punkt_tab` are used by `sent_tokenize` and `word_tokenize`;
`stopwords` is used by `nltk.corpus.stopwords.words("english")`.

If the NLTK download fails because of a proxy, configure `HTTPS_PROXY` first or
download the data manually and place it in `%APPDATA%\nltk_data` (Windows) or
`~/nltk_data` (macOS/Linux).

---

## 3. Step 1 — Collect URLs (`crawl_urls.py`)

Run:

```bat
python crawl_urls.py
```

This creates `Input.xlsx` with exactly two columns:

| URL_ID | URL |
|---:|---|
| 1 | https://insights.blackcoffer.com/... |
| 2 | https://insights.blackcoffer.com/... |
| ... | ... |

### What the crawler does

1. Uses the sitemap index declared in `robots.txt`
   (`https://insights.blackcoffer.com/sitemap_index.xml`).
2. Recursively downloads the **post** sitemaps only
   (`post-sitemap.xml`, `post-sitemap2.xml`, …), ignoring pages, categories,
   tags, authors and templates.
3. Applies a WordPress REST-API fallback (`/wp-json/wp/v2/posts`) and a final
   paginated-HTML fallback if the sitemaps are unavailable or incomplete.
4. Normalises each URL (HTTPS, no query string, no fragment, trailing slash),
   removes non-article/static pages and de-duplicates the list.
5. Writes the first 600 unique URLs by default.

### Useful options

```bat
python crawl_urls.py --limit 0        # save every URL discovered (1000+)
python crawl_urls.py --limit 1000     # save up to 1000 URLs
python crawl_urls.py --delay 1.0      # slower and more polite
python crawl_urls.py --min-urls 600   # warn/exit non-zero if fewer than 600
python crawl_urls.py --output MyInput.xlsx
```

The crawler uses:

- a descriptive, browser-compatible `User-Agent`;
- `urllib3.Retry` for HTTP 429/5xx responses with exponential backoff and
  `Retry-After` support;
- a configurable delay between requests (default `0.5` seconds);
- a timestamped console log plus `crawl_urls.log`.

Verify the result:

```bat
python -c "import pandas as pd; d=pd.read_excel('Input.xlsx'); print(d.shape); print(d['URL'].nunique()); print(d.head())"
```

---

## 4. Step 2 — Extract articles and compute metrics (`solution.py`)

Run the full pipeline:

```bat
python solution.py
```

> The script writes to the required filename `Output Data Structure.xlsx`.
> If you need to preserve the original template, copy it somewhere safe before
> running the script.

Or do a quick smoke test on the first five rows first:

```bat
python solution.py --limit 5 --output-xlsx test_output.xlsx --output-csv test_output.csv
```

Then run the full job without `--limit`.

### What the script does

1. Reads `Input.xlsx` and validates `URL_ID` / `URL`.
2. Downloads each article with retries and a polite delay.
3. Extracts **only** the article `<h1>` title and the main body container
   (`article .td-post-content`, with fallbacks for other WordPress themes).
4. Removes navigation bars, headers, footers, sharing widgets, related posts,
   author bios, comments, newsletters, cookie banners, ads and sidebars.
5. Removes trailing author contact cards (for example “Here are my contact
   details”, Skype/WhatsApp/Telegram handles, or a “Point of Contact” footer)
   when they appear at the end of a post.
6. Saves the title + body as UTF-8 text in `extracted_articles/<URL_ID>.txt`.
7. Loads all seven custom stop-word files plus the two opinion lexicons.
8. Computes the variables in the exact order/formulas required.
9. Writes the final Excel and CSV outputs.

### Resumability and graceful failure

- If `extracted_articles/<URL_ID>.txt` already exists and is non-empty, the
  article is **reused** instead of downloaded again. This makes reruns fast and
  safe.
- Use `--overwrite` to force a fresh download of every article.
- A 404, timeout, SSL error, redirect loop or malformed page is logged to
  `failed_urls.csv`. The row is still written to the output with zero metrics,
  so `URL_ID` alignment is preserved; the run never crashes because of one URL.
- Progress is printed with `tqdm` and logged every 25 articles.

For 600 articles at the default delay, expect roughly 10–20 minutes on a
normal connection. The article cache means subsequent runs are almost
instantaneous. Re-scraping is only needed with `--overwrite`.

### Useful options

```bat
python solution.py --overwrite              # re-scrape everything
python solution.py --delay 1.0              # slower / more polite
python solution.py --limit 10               # first 10 rows only
python solution.py --input MyInput.xlsx --output-xlsx "My Output.xlsx"
python solution.py --articles-dir cache     # custom article cache
```

---

## 5. Methodology and exact formulas

### 5.1 Article scraping

The site is a WordPress site using the Newspaper/tagDiv theme. The primary
article body is:

```css
article .td-post-content
```

Fallback selectors are `article .entry-content`, `article .post-content`,
`.td-post-content`, `.entry-content`, `.post-content`, `article` and `main`.

Before text is collected, the script removes:

- `script`, `style`, `noscript`, `iframe`, `form`, `nav`, `footer`, `aside`;
- sharing/social widgets, related-post blocks, author boxes, comments,
  newsletters, cookie banners, ads, breadcrumbs, tag links and pagination;
- elements whose `class`/`id` contains related, share, social, author, comment,
  newsletter, advertise, promo, sidebar, breadcrumb, cookie, tags, navigation,
  `yarpp`, `wppr` or `crp`.

Paragraph-like block elements are collected separately, so headings and
paragraphs do not get merged into one giant sentence. Boilerplate lines such as
“Related Articles”, “Tags”, “Subscribe”, “About the author” and “The post …
appeared first on …” are filtered out. A trailing author contact/bio block
(“Here are my contact details”, Skype/Telegram handles, “Point of Contact”,
company address) is removed as well.

The final text stored in `extracted_articles/<ID>.txt` is:

```text
<article title>

<main article body>
```

A terminal period is added to the title when missing, so sentence tokenisation
does not merge the title with the first body sentence.

### 5.2 Dictionaries and stop words

- All files are read as bytes and decoded with `utf-8-sig`, `utf-8`, `cp1252`
  or `latin-1` fallbacks, so BOMs and legacy encodings are handled.
- Custom stop-word files use the format `WORD | Description`. Only the text
  before the first `|` is treated as the stop word.
- Master-dictionary comment lines (`;...`, `#...`) and blank lines are skipped.
- Words are lower-cased.
- The custom stop-word set is removed from both the positive and negative
  dictionaries before scoring, exactly as specified.

### 5.3 Tokenisation and variable definitions

All formulas are computed in this order:

| Variable | Formula / rule |
|---|---|
| **Tokenization** | `nltk.sent_tokenize` for sentences and `nltk.word_tokenize` for words. |
| **Cleaned tokens for sentiment** | Lower-cased word tokens, surrounding punctuation removed, contractions expanded and fragments removed, and any token in the custom `StopWords/` set excluded. |
| **POSITIVE SCORE** | Count of sentiment tokens that occur in the filtered positive dictionary. |
| **NEGATIVE SCORE** | Count of sentiment tokens that occur in the filtered negative dictionary (stored as a positive number). |
| **POLARITY SCORE** | `(Positive − Negative) / ((Positive + Negative) + 0.000001)` |
| **SUBJECTIVITY SCORE** | `(Positive + Negative) / (Total Cleaned Words + 0.000001)` |
| **AVG SENTENCE LENGTH** | `Total Words / Total Sentences` |
| **PERCENTAGE OF COMPLEX WORDS** | `Complex Word Count / Total Words` (decimal, **not** multiplied by 100) |
| **FOG INDEX** | `0.4 * (Average Sentence Length + Percentage of Complex Words)` |
| **AVG NUMBER OF WORDS PER SENTENCE** | `Total Words / Total Sentences` (the brief defines this identically to average sentence length) |
| **COMPLEX WORD COUNT** | Number of words with **more than 2** syllables. |
| **WORD COUNT** | Number of cleaned words after removing NLTK English stop words and punctuation. |
| **SYLLABLE PER WORD** | Total syllables / Total Words. Per word: count `a, e, i, o, u, y`; subtract 1 if the word ends in `es` or `ed`; minimum 1. |
| **PERSONAL PRONOUNS** | Count of case-sensitive matches for the personal-pronoun regex (defined immediately below this table). |
| **AVG WORD LENGTH** | Sum of characters in all words / Total Words. |

**Personal-pronoun regex (exact):**

```python
re.findall(r"\b(I|we|We|my|My|ours|Ours|us)\b", original_text)
```

It is deliberately case-sensitive: `US` (United States) is **not** counted,
while `us` is. The regex is applied to the original title + body text before
lower-casing.

**Total Words** (used by sentence length, complex words, syllables and word
length) = all valid prose word tokens containing at least one letter, after
removing surrounding punctuation. URLs, e-mail addresses and path/code
fragments are not prose and are excluded. This includes words that might later
be removed by a stop-word list. **Total Cleaned Words** (used by subjectivity)
= the sentiment tokens after removing the custom stop words.

Zero-length documents and pages with no text return zeroes rather than raising
a division-by-zero error. The `+ 0.000001` smoothing term is applied exactly as
required for polarity and subjectivity.

### 5.4 Output columns

The output contains exactly these columns, in this order:

```text
URL_ID, URL, POSITIVE SCORE, NEGATIVE SCORE, POLARITY SCORE,
SUBJECTIVITY SCORE, AVG SENTENCE LENGTH, PERCENTAGE OF COMPLEX WORDS,
FOG INDEX, AVG NUMBER OF WORDS PER SENTENCE, COMPLEX WORD COUNT,
WORD COUNT, SYLLABLE PER WORD, PERSONAL PRONOUNS, AVG WORD LENGTH
```

`Output Data Structure.csv` is written as plain UTF-8 so that `pandas.read_csv`
sees the header exactly as `URL_ID` (no BOM). All output values are ASCII, so
Excel opens it cleanly as well. `Output Data Structure.xlsx` has a frozen
header row, filters and readable column widths.

---

## 6. Verification

After a full run, run:

```bat
python -c "import pandas as pd; d=pd.read_excel('Output Data Structure.xlsx'); print(d.shape); print(list(d.columns)); print(d.head())"
```

Expected:

- `Input.xlsx`: at least 600 rows, 2 columns, unique URLs.
- `Output Data Structure.xlsx`: same number of rows as the processed input,
  15 columns in the exact order above.
- `extracted_articles/`: one `<URL_ID>.txt` per successfully downloaded article.

---

## 7. Troubleshooting

| Problem | Fix |
|---|---|
| `ModuleNotFoundError: No module named 'bs4'` | Activate the virtual environment and run `pip install -r requirements.txt`. |
| `LookupError: Resource punkt_tab not found` | Run `python -m nltk.downloader punkt punkt_tab stopwords`. |
| `Missing NLTK data` | Same as above. If behind a proxy, set `HTTPS_PROXY` first. |
| `Required dictionary/stop-word files are missing` | Make sure `MasterDictionary/` and `StopWords/` are next to `solution.py`, or pass `--master-dir` / `--stopwords-dir`. |
| HTTP 403 / 429 | Increase `--delay` (for example `--delay 1.5`), wait, and rerun. The scripts already retry 429/5xx responses. |
| `PermissionError` when writing the Excel output | Close the file in Excel before rerunning. |
| Fewer than 600 URLs | Run `python crawl_urls.py --limit 0`. The site may also have changed; the script logs how many post sitemaps it found. |
| Many failed URLs | Inspect `failed_urls.csv` and `solution.log`. Some old posts may genuinely be gone; the output still contains zero rows for them. |
| The article body looks too short | The site theme may have changed. Inspect the page HTML and update `CONTENT_SELECTORS` in `solution.py`. |
| Excel shows dates/IDs incorrectly | `URL_ID` is written as an integer; keep the output file as `.xlsx` or `.csv` rather than converting it through another tool. |

---

## 8. Final Google Drive submission folder

Create a folder (for example `Blackcoffer_Submission/`) and include exactly the
files requested by the brief:

```text
crawl_urls.py
solution.py
requirements.txt
README.md
Input.xlsx
Output Data Structure.xlsx
Output Data Structure.csv
```

The brief says: *“Do not include any other file in the deliverable.”* Therefore
do **not** upload the `MasterDictionary/`, `StopWords/` or `extracted_articles/`
folders, logs, caches, or test outputs. The dictionaries and stop-word files are
supplied by Blackcoffer; the script expects them next to itself (or via
`--master-dir` / `--stopwords-dir`). The article text files are reproduced
automatically when the evaluator runs `python solution.py`.

`failed_urls.csv` is a diagnostic file created by the run. In this run it
contains one genuinely text-free page, so it is useful evidence but is not part
of the official deliverable.

Before sharing, open the Google Drive folder link in an incognito window to
confirm that the recruiter/evaluator can access it without requesting
permission.

---

## 9. Notes and design choices

- **Sitemap-first crawling** is faster and gentler than paginating through the
  whole site, and gives canonical post URLs directly.
- **Title + body** are both analysed, as the assignment asks for "title and
  main article body text".
- **Custom stop words vs NLTK stop words** are kept separate on purpose: the
  brief specifies custom stop words for sentiment cleaning and NLTK English
  stop words for `WORD COUNT`.
- **No rounding** is applied to the computed variables; Excel merely formats the
  cells to six decimal places for readability. The underlying values retain
  full floating-point precision.
- **Failed URLs are kept** as zero rows so that `URL_ID` numbering stays
  aligned with `Input.xlsx`. They are also listed with their error message in
  `failed_urls.csv`.
- **The crawler and scraper are polite**: retries, backoff, a delay and a
  descriptive User-Agent are used. Please do not lower the delay aggressively.
