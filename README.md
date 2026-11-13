# Web Crawler → RAG Document Generator

Crawl any website up to a configurable depth, summarise every page, and produce a **single structured `.docx` file** ready for RAG (Retrieval-Augmented Generation) ingestion.

---

## What it does

```
Seed URL
   │
   ├── Depth 0 — seed page
   ├── Depth 1 — all links found on seed page
   ├── Depth 2 — all links found on depth-1 pages
   └── …up to --depth N
           │
           ▼
   Per-page: title + intent + content summary
           │
           ▼
   Single .docx  (cover page → TOC → one section per URL → RAG guidance)
```

Each section in the output document contains:

| Field | Description |
|---|---|
| **Title** | Page `<title>` tag value |
| **URL / Depth / Word Count** | Metadata table |
| **Intent** | One-sentence purpose of the page |
| **Content Summary** | 2–5 sentence distillation of key information |

---

## Quick start

### 1. Install dependencies

```bash
cd /path/to/webcrawler-rag
pip install -r requirements.txt
```

### 2. Run with local heuristic summariser (no API key needed)

```bash
python main.py --url https://docs.python.org/3/ --depth 2
```

### 3. Run with OpenAI summariser (better quality)

```bash
export OPENAI_API_KEY=sk-...
python main.py --url https://docs.python.org/3/ --depth 2 --mode openai
```

Output is saved to `output/rag_<domain>_d<N>_<timestamp>.docx`.

---

## Full CLI reference

```
python main.py [OPTIONS]

Required:
  --url  / -u   URL     Seed URL (must start with http:// or https://)
  --depth / -d  N       Max crawl depth  (0 = seed only, 1 = seed + links, …)

Optional:
  --mode  / -m  MODE    Summariser: 'local' (default) or 'openai'
  --out   / -o  FILE    Output .docx path  [default: output/rag_<domain>_d<N>_<ts>.docx]
  --delay       SECS    Polite delay between requests  [default: 1.0]
  --timeout     SECS    Per-request HTTP timeout       [default: 15]
  --cross-domain        Follow links to external domains  [default: same-domain only]
  --link-filter / -f TEXT
                        Only follow links whose anchor text (or aria-label /
                        title attribute) contains TEXT (case-insensitive).
                        Restricts the crawl to a specific button or nav tab.
                        Example: --link-filter "Explore Programs"
  --openai-key  KEY     OpenAI API key (overrides OPENAI_API_KEY env-var)
  --verbose / -v        Enable DEBUG logging
  --help / -h           Show this help message
```

---

## Project structure

```
webcrawler-rag/
├── main.py          ← CLI entry-point (run this)
├── crawler.py       ← BFS web crawler (robots.txt-aware, polite delay)
├── summariser.py    ← Local heuristic + OpenAI summarisation
├── doc_writer.py    ← Styled .docx builder (python-docx)
├── requirements.txt ← pip dependencies (all MIT/Apache/BSD)
├── output/          ← generated .docx files land here (auto-created)
└── README.md
```

---

## Summariser modes

### `local` (default)
- Zero API calls, works offline.
- **Intent** extracted from meta-description → title → first meaningful sentence.
- **Summary** built from the first N topic sentences (heuristic sentence scoring).
- Recommended for large crawls or when you have no OpenAI key.

### `openai`
- Calls `gpt-4o-mini` with a structured JSON prompt.
- Produces higher-quality, more coherent intent and summary text.
- Requires `OPENAI_API_KEY` env-var or `--openai-key` argument.
- Falls back to local heuristics gracefully if the API call fails.

---

## RAG usage tips

The document is designed so that **each URL's section is a natural chunk boundary**.

| Field to embed | Usage |
|---|---|
| `Intent + Summary` | Dense vector index (semantic search) |
| `URL` | Store as metadata → cite your sources |
| `Depth` | Filter: depth-0/1 = most authoritative |
| `Title` | Display in search result cards |

Exclude ⚠ failed pages from the vector index until they can be re-crawled.

---

## Dependencies & licences

| Package | Licence | Purpose |
|---|---|---|
| `requests` | Apache 2.0 | HTTP client |
| `beautifulsoup4` | MIT | HTML parsing |
| `lxml` | BSD | Fast BS4 parser |
| `python-docx` | MIT | .docx generation |
| `openai` _(optional)_ | MIT | GPT summarisation |

No GPL-licensed packages are used.

---

## Examples

```bash
# Crawl a documentation site 2 levels deep (local mode)
python main.py --url https://fastapi.tiangolo.com --depth 2

# Crawl a blog with OpenAI summaries, save to a specific file
python main.py \
    --url https://realpython.com \
    --depth 1 \
    --mode openai \
    --out ~/Desktop/realpython_rag.docx

# Seed page only, fast, verbose
python main.py --url https://example.com --depth 0 --delay 0 --verbose

# Crawl only links reachable via "Explore Programs" buttons/anchors, 3 levels deep
python main.py \
    --url https://www.mygreatlearning.com/ \
    --depth 3 \
    --link-filter "Explore Programs" \
    --delay 1.5
```
