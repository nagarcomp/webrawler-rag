# Web Crawler → RAG Document Generator

## Overview

A BFS web crawler that starts from a seed URL, follows internal links up to a configurable depth, summarises every page, and produces a structured `.docx` file ready for RAG (Retrieval-Augmented Generation) ingestion.

---

## Architecture

```
Seed URL
   │
   ▼
crawler.py  (BFS crawl, polite delay, robots.txt-aware)
   │
   ▼
summariser.py  (local heuristics or OpenAI GPT)
   │
   ▼
doc_writer.py  (styled .docx via python-docx)
   │
   ▼
output/<filename>.docx
```

## Project Structure

```
webcrawler-rag/
├── main.py          ← CLI entry-point
├── crawler.py       ← BFS web crawler
├── summariser.py    ← Summarisation + program data extraction
├── doc_writer.py    ← .docx document builder
├── requirements.txt
└── output/          ← generated .docx files
```

---

## Modules

### `crawler.py` — WebCrawler

BFS crawler parameterised by seed URL and max depth.

**Key features:**
- Polite crawl delay (default 1 s, configurable)
- `robots.txt` compliance via `urllib.robotparser`
- Skips binary/asset URLs (`.pdf`, `.png`, `.js`, `.css`, etc.)
- Respects `<meta name="robots" content="noindex/nofollow">`
- Same-domain enforcement (optional cross-domain mode)
- Anchor-text link filter (`link_text_filter`)
- Section-links-only mode (`section_links_only`)
- 5 MB page size guard
- Content-Type check (HTML only)
- Charset detection from `Content-Type` header

**Crawl modes:**

| Mode | Description |
|---|---|
| Normal BFS | Standard BFS up to `max_depth` |
| Section-links-only | Fetch seed → collect matched links → fetch each once (no recursion) |

**`PageResult` dataclass fields:**

| Field | Description |
|---|---|
| `url` | Page URL |
| `depth` | Crawl depth |
| `title` | `<title>` tag value |
| `raw_html` | Full HTML source |
| `plain_text` | Cleaned body text |
| `meta_desc` | Meta description |
| `status_code` | HTTP status |
| `error` | Error message if failed |
| `child_urls` | Discovered child links |

---

### `summariser.py` — Summariser

Generates intent + content summary for each crawled page.

**Modes:**

#### `local` (default)
- No API calls, works offline.
- Intent: extracted from meta description → title → first meaningful sentence.
- Summary: first N topic sentences (heuristic).

#### `openai`
- Calls `gpt-4o-mini` with a structured JSON prompt.
- Returns `{"intent": "...", "summary": "..."}` JSON.
- Falls back to local heuristics on API error.
- Requires `OPENAI_API_KEY`.

**`PageSummary` dataclass fields:** `url`, `depth`, `title`, `intent`, `summary`, `word_count`, `error`

#### Program Data Extraction (`extract_program_data`)

Used in `program-catalog` mode. Extracts rich structured data from course/program pages:

| Field | Extraction method |
|---|---|
| `program_name`, `description`, `institution` | JSON-LD `schema.org/Course` |
| `curriculum` | JSON-LD `ItemList` + accordion DOM |
| `curriculum_detail`, `curriculum_topics` | Accordion body parsing |
| `faculty` | `.faculty-card` CSS class selectors |
| `fee`, `fee_breakdown` | `p.prog-fee`, `div.fees-num` |
| `learning_outcomes` | `li.career-support__item` |
| `registration_steps` | `h3.process-card__title` |
| `batch_dates` | `h3.bactches-card__date` |
| `contact_info` | `div.guidance-section` |
| `faq` | Accordion FAQ section |
| `projects` | Hands-on section heading |
| `tools_skills` | Languages and Tools section |
| `eligibility` | CSS class + heading heuristic |

---

### `doc_writer.py` — Document Builder

Builds a styled `.docx` using `python-docx`.

**Standard document structure (`build_document`):**
1. Cover page — seed URL, depth, stats, timestamp
2. Table of Contents — depth-coloured, bookmarked entries
3. Per-page sections — title, metadata table, Intent, Content Summary, error notice
4. RAG Usage Guidance back page

**Program catalog structure (`build_program_catalog`):**
1. Cover page — source site, filter, program count
2. Programs Index (TOC)
3. Per-program sections — quick-facts table, overview, highlights, faculty table, curriculum table, projects, learning outcomes, tools, fee breakdown, eligibility, registration steps, batch dates, contact info, FAQ

---

### `main.py` — CLI Entry Point

**Usage:**
```bash
python main.py --url <URL> --depth <N> [options]
```

**Required arguments:**

| Argument | Description |
|---|---|
| `--url` / `-u` | Seed URL (must start with `http://` or `https://`) |
| `--depth` / `-d` | Max crawl depth (0 = seed only) |

**Optional arguments:**

| Argument | Default | Description |
|---|---|---|
| `--mode` / `-m` | `local` | `local`, `openai`, or `program-catalog` |
| `--out` / `-o` | auto | Output `.docx` path |
| `--delay` | `1.0` | Polite delay between requests (seconds) |
| `--timeout` | `15` | Per-request HTTP timeout (seconds) |
| `--cross-domain` | off | Follow links to external domains |
| `--link-filter` / `-f` | none | Only follow anchors containing this text |
| `--openai-key` | env | OpenAI API key (overrides `OPENAI_API_KEY`) |
| `--verbose` / `-v` | off | Enable DEBUG logging |

---

## Operation Modes

### Standard BFS Crawl
```bash
python main.py --url https://docs.python.org/3/ --depth 2
```
Crawls up to depth 2, produces a `.docx` with intent + summary per page.

### OpenAI Summarisation
```bash
export OPENAI_API_KEY=sk-...
python main.py --url https://docs.python.org/3/ --depth 2 --mode openai
```

### Link-Filter Crawl
```bash
python main.py --url https://example.com --depth 3 --link-filter "Explore Programs"
```
Only follows anchor links whose text contains "Explore Programs".

### Program Catalog Mode
```bash
python main.py \
    --url https://www.mygreatlearning.com/ \
    --mode program-catalog \
    --link-filter "Explore Programs" \
    --delay 1.5
```
Fetches the seed page, collects all matched links, fetches each program page once, and builds a rich structured catalog `.docx` with curriculum tables, faculty, fees, FAQ, etc.

---

## Data Flow

```
1. CLI args parsed → WebCrawler instantiated
2. robots.txt fetched and parsed
3. BFS queue: [(seed_url, depth=0)]
4. Per URL:
   a. robots.txt check
   b. HTTP GET (stream, size-guarded)
   c. Content-Type check
   d. HTML decoded
   e. noindex check
   f. BS4 parse → title, plain_text, meta_desc, child_urls
   g. child_urls filtered by domain + link_text_filter
   h. PageResult stored
5. Summariser.summarise_all(pages) → List[PageSummary]
   OR Summariser.extract_all_as_programs(pages) → List[ProgramData]
6. doc_writer.build_document() / build_program_catalog() → .docx saved
```

---

## Dependencies

| Package | Licence | Purpose |
|---|---|---|
| `requests` | Apache 2.0 | HTTP client |
| `beautifulsoup4` | MIT | HTML parsing |
| `lxml` | BSD | Fast BS4 parser |
| `python-docx` | MIT | `.docx` generation |
| `openai` _(optional)_ | MIT | GPT summarisation |

Install:
```bash
pip install -r requirements.txt
```

---

## RAG Usage Tips

- Each URL section is a natural **chunk boundary**.
- Embed `Intent + Summary` for dense vector retrieval.
- Store `URL`, `depth`, and `title` as metadata fields.
- Filter by depth: `D0` = seed (most authoritative), `D1+` = secondary.
- Exclude ⚠ failed pages until re-crawled successfully.
- Use `Generated At` timestamp on the cover page to track freshness.
