# Blackcoffer Insights — Data Extraction & Text Analytics

An end-to-end Python solution for the Blackcoffer test assignment.

The script collects article URLs from `https://insights.blackcoffer.com/`, extracts
only the article title and article body, saves each article as a text file named
after its `URL_ID`, performs the text analysis described in `Text Analysis.docx`,
and writes the final values to `Output Data Structure.xlsx` in the exact column
order required by the assignment.

---

## 1. What is included

| File / folder | Purpose |
|---|---|
| `solution.py` | The complete extraction + analysis program. |
| `requirements.txt` | Python dependencies. |
| `Input.xlsx` | Generated list of `URL_ID` / `URL` values. |
| `articles/` | One text file per article, named `<URL_ID>.txt`. |
| `Output Data Structure.xlsx` | Final analysis output in the required format. |
| `README.md` | This documentation. |
| `StopWords/`, `MasterDictionary/` | Supplied dictionaries, extracted automatically from the provided zip files if needed. |

The analysis uses the supplied stop-word lists and sentiment dictionaries. It does
not use an external sentiment API, so the result is fully reproducible.

---

## 2. Requirements

- Python **3.10 or newer**
- Internet access for the first extraction run
- The following Python packages:

```bash
pip install -r requirements.txt
```

If you prefer installing manually:

```bash
pip install requests beautifulsoup4 lxml openpyxl nltk
```

The script automatically downloads the small NLTK `punkt` / `punkt_tab`
sentence-tokenizer models on first use. If those downloads are unavailable, the
program falls back to a regex sentence splitter and still completes normally.

---

## 3. How to run

From the project folder:

```bash
python solution.py
```

That single command performs the full pipeline:

1. Reads the live sitemap if `Input.xlsx` is empty.
2. Scrapes **600** article URLs (the assignment asks for 600 or more).
3. Writes `Input.xlsx`.
4. Extracts the article title + body into `articles/<URL_ID>.txt`.
5. Computes every required variable.
6. Writes `Output Data Structure.xlsx`.

This submission is already fully populated: `Input.xlsx` contains 600 URLs and
`articles/` contains all 600 extracted text files. To reproduce the final
workbook offline (no network needed):

```bash
python solution.py --skip-scrape
```

To refresh everything from the live site:

```bash
python solution.py --refresh-urls --rescrape
```

### Useful command-line options

```bash
# Use a different number of articles (for example 750)
python solution.py --refresh-urls --limit 750

# Faster or gentler network usage
python solution.py --workers 6

# Rebuild Input.xlsx from the live sitemap
python solution.py --refresh-urls

# Re-download all article text, then analyse again
python solution.py --rescrape

# Analyse existing article text files without using the network
python solution.py --skip-scrape
```

> **Important:** close `Input.xlsx` and `Output Data Structure.xlsx` in Excel
> before running the script. Windows locks open workbooks and the save operation
> will fail otherwise.

---

## 4. Approach

### 4.1 URL collection

The site publishes its articles through Yoast SEO sitemaps:

- `sitemap_index.xml`
- `post-sitemap.xml`
- `post-sitemap2.xml`

The script reads the sitemap index, follows every post sitemap, removes duplicate
URLs, keeps only `insights.blackcoffer.com` article URLs, and takes the first 600
that can be scraped successfully. Failed pages are skipped and later URLs fill
the gap, so the final workbook always contains the requested number of usable
articles whenever the site is reachable.

### 4.2 Article text extraction

The site uses the tagDiv “Newspaper” WordPress theme. The article body lives in:

```html
<div class="td-post-content"> ... </div>
```

and the article heading lives in:

```html
<h1 class="entry-title"> ... </h1>
```

The scraper selects those containers directly. It does **not** take the whole
page, so the website header, navigation, sidebar, footer, cookie banner, and
other page furniture are excluded. Scripts, styles, iframes, forms, and common
advertising/sharing/related-post blocks are also removed before the text is
saved.

Each output text file has this simple format:

```text
Article title

Article body paragraph 1
Article body paragraph 2
...
```

### 4.3 Text cleaning

- Text is normalized to UTF-8 and whitespace is cleaned.
- All files inside `StopWords/` are loaded into one lowercase stop-word set.
- Every line in the positive/negative dictionaries is lowercased, and dictionary
  words that also appear in the stop-word lists are excluded, as required by
  `Text Analysis.docx`.
- Tokens are lowercased and stop words and punctuation are removed before the
  word-based calculations.

### 4.4 Analysis formulas

Let:

- `P` = positive score (count of cleaned tokens found in the positive dictionary)
- `N` = negative score (count of cleaned tokens found in the negative dictionary)
- `W` = word count (total cleaned tokens)
- `S` = number of sentences (title + body)
- `C` = complex word count (cleaned words with more than two syllables)
- `SYL` = total syllables across cleaned words

The script computes:

| Variable | Formula / method |
|---|---|
| POSITIVE SCORE | Count of cleaned tokens in the positive dictionary. |
| NEGATIVE SCORE | Count of cleaned tokens in the negative dictionary (reported as a positive number). |
| POLARITY SCORE | `(P - N) / (P + N + 0.000001)` |
| SUBJECTIVITY SCORE | `(P + N) / (W + 0.000001)` |
| AVG SENTENCE LENGTH | `W / S` |
| PERCENTAGE OF COMPLEX WORDS | `C / W` |
| FOG INDEX | `0.4 * (AVG SENTENCE LENGTH + PERCENTAGE OF COMPLEX WORDS)` |
| AVG NUMBER OF WORDS PER SENTENCE | `W / S` |
| COMPLEX WORD COUNT | Number of cleaned words with more than two syllables. |
| WORD COUNT | `W` |
| SYLLABLE PER WORD | `SYL / W` |
| PERSONAL PRONOUNS | Count of `I`, `we`, `my`, `ours`, `us`; the uppercase country abbreviation `US`, the abbreviation `i.e.`, and roman-numeral list markers such as `i)` are excluded. |
| AVG WORD LENGTH | Sum of the characters in each cleaned word / `W` |

Syllables are counted by counting the vowels `a, e, i, o, u` in a word. For words
ending in `es` or `ed`, the final `e` is not counted, exactly as described in the
assignment document. A word is “complex” when that syllable count is greater
than 2.

The title is included in the analysis (the assignment says the extracted article
should contain the title and the article text), but the title is sentence-split
separately so it cannot merge with the first paragraph and distort the sentence
count.

### 4.5 Output format

`Output Data Structure.xlsx` contains exactly these columns, in this order:

```text
URL_ID
URL
POSITIVE SCORE
NEGATIVE SCORE
POLARITY SCORE
SUBJECTIVITY SCORE
AVG SENTENCE LENGTH
PERCENTAGE OF COMPLEX WORDS
FOG INDEX
AVG NUMBER OF WORDS PER SENTENCE
COMPLEX WORD COUNT
WORD COUNT
SYLLABLE PER WORD
PERSONAL PRONOUNS
AVG WORD LENGTH
```

Counts are written as integers, scores and averages as decimals, and the workbook
has a styled header, frozen header row, auto-filter, and sensible column widths.

---

## 5. Reliability notes

- Requests are retried automatically for transient HTTP errors and rate limits.
- One `requests.Session` is used per worker thread, because a single session is
  not thread-safe.
- A failed article never crashes the run: it is retried by the HTTP layer, and
  later sitemap URLs are used to keep the requested article count.
- The pipeline is idempotent. Re-running with an existing `Input.xlsx` reuses
  those URLs and only downloads missing article files. Use `--rescrape` or
  `--refresh-urls` when you intentionally want fresh data.
- If an article text file is genuinely missing during analysis, the script logs
  a warning and writes zero values for that row rather than producing a broken
  workbook.

---

## 6. Troubleshooting

**`PermissionError: [Errno 13] Permission denied` while saving an Excel file**

Close `Input.xlsx` / `Output Data Structure.xlsx` in Excel and run again.

**`ModuleNotFoundError`**

Install the dependencies:

```bash
pip install -r requirements.txt
```

**NLTK download warning**

The program falls back to regex sentence splitting, so the analysis still
completes. If you want the NLTK models, run:

```bash
python -c "import nltk; nltk.download('punkt'); nltk.download('punkt_tab')"
```

**The site is temporarily unavailable**

Run again later. Existing article files are reused, so only missing pages are
downloaded on the next run.

---

## 7. Submission checklist

- [x] `.py` file: `solution.py`
- [x] Output in the required structure: `Output Data Structure.xlsx`
- [x] Instructions / approach documentation: this `README.md`
- [x] Dependencies: `requirements.txt`
- [x] URL input: `Input.xlsx`
- [x] Extracted article text: `articles/<URL_ID>.txt`
