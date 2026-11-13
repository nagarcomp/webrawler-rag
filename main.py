"""
main.py
=======
CLI entry-point for the Web Crawler → RAG Document Generator.

Usage
-----
  python main.py --url <URL> --depth <N> [options]

Examples
--------
  # Minimal — local heuristic summariser
  python main.py --url https://docs.python.org/3/ --depth 2

  # OpenAI summariser, custom output file, faster crawl delay
  python main.py \\
      --url https://docs.python.org/3/ \\
      --depth 2 \\
      --mode openai \\
      --out output/python_docs.docx \\
      --delay 0.5

  # Cross-domain crawl (follow external links)
  python main.py --url https://example.com --depth 1 --cross-domain

Run ``python main.py --help`` for the full option list.
"""

from __future__ import annotations

import argparse
import logging
import os
import sys
from datetime import datetime
from pathlib import Path
from urllib.parse import urlparse

# ── local modules ──────────────────────────────────────────────────────────────
from crawler   import WebCrawler
from summariser import Summariser
from doc_writer import build_document, build_program_catalog


# ── Logging setup ──────────────────────────────────────────────────────────────

def _configure_logging(verbose: bool) -> None:
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(
        level   = level,
        format  = "%(asctime)s  %(levelname)-8s  %(name)s — %(message)s",
        datefmt = "%H:%M:%S",
        stream  = sys.stdout,
    )


# ── Default output path ────────────────────────────────────────────────────────

def _default_output_path(seed_url: str, depth: int) -> str:
    domain    = urlparse(seed_url).netloc.replace(".", "_").replace(":", "_") or "crawl"
    timestamp = datetime.utcnow().strftime("%Y%m%d_%H%M%S")
    filename  = f"rag_{domain}_d{depth}_{timestamp}.docx"
    return str(Path(__file__).parent / "output" / filename)


# ── Progress printer ───────────────────────────────────────────────────────────

def _print_banner(
    seed_url: str,
    depth: int,
    mode: str,
    output: str,
    link_filter: "str | None" = None,
) -> None:
    width = 70
    print("=" * width)
    print("  Web Crawler → RAG Document Generator")
    print("=" * width)
    print(f"  Seed URL    : {seed_url}")
    print(f"  Max Depth   : {depth}")
    print(f"  Mode        : {mode}")
    print(f"  Output      : {output}")
    if link_filter:
        print(f"  Link Filter : \"{link_filter}\"  (only anchors matching this text are followed)")
    else:
        print(f"  Link Filter : (none — all links followed)")
    print("=" * width)
    print()


def _print_crawl_summary(pages) -> None:
    ok  = sum(1 for p in pages if not p.error)
    err = len(pages) - ok
    print()
    print(f"  ✔  Crawled  : {len(pages):>4} pages total")
    print(f"  ✔  Success  : {ok:>4} pages")
    if err:
        print(f"  ✘  Errors   : {err:>4} pages")
    print()


# ── Argument parser ────────────────────────────────────────────────────────────

def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog        = "webcrawler-rag",
        description = (
            "Crawl a website up to a given depth, summarise every page, "
            "and produce a single .docx file ready for RAG ingestion."
        ),
        formatter_class = argparse.RawDescriptionHelpFormatter,
        epilog = __doc__,
    )

    # ── required ──
    parser.add_argument(
        "--url", "-u",
        required = True,
        metavar  = "URL",
        help     = "Seed URL to start crawling from (e.g. https://example.com)",
    )
    parser.add_argument(
        "--depth", "-d",
        required = True,
        type     = int,
        metavar  = "N",
        help     = "Maximum crawl depth (0 = seed page only, 1 = seed + its links, …)",
    )

    # ── optional ──
    parser.add_argument(
        "--mode", "-m",
        default  = "local",
        choices  = ["local", "openai", "program-catalog"],
        help     = (
            "Summariser / output mode. "
            "'local' — heuristic summaries, no API key needed. "
            "'openai' — calls gpt-4o-mini (requires OPENAI_API_KEY). "
            "'program-catalog' — extracts rich structured content (name, institution, "
            "duration, fee, curriculum, outcomes) from each program page and builds "
            "a single catalog .docx.  Best used with --link-filter and no --depth needed. "
            "[default: local]"
        ),
    )
    parser.add_argument(
        "--out", "-o",
        default  = None,
        metavar  = "FILE",
        help     = "Output .docx file path. Defaults to output/rag_<domain>_d<N>_<timestamp>.docx",
    )
    parser.add_argument(
        "--delay",
        type     = float,
        default  = 1.0,
        metavar  = "SECONDS",
        help     = "Polite delay between HTTP requests in seconds. [default: 1.0]",
    )
    parser.add_argument(
        "--timeout",
        type     = int,
        default  = 15,
        metavar  = "SECONDS",
        help     = "Per-request HTTP timeout in seconds. [default: 15]",
    )
    parser.add_argument(
        "--cross-domain",
        action   = "store_true",
        dest     = "cross_domain",
        help     = "Follow links to external domains (default: same-domain only).",
    )
    parser.add_argument(
        "--link-filter", "-f",
        default  = None,
        dest     = "link_filter",
        metavar  = "TEXT",
        help     = (
            "Only follow links whose anchor text (or aria-label / title attribute) "
            "contains TEXT (case-insensitive substring match). "
            "Use this to restrict the crawl to a specific button or navigation tab. "
            "Example: --link-filter \"Explore Programs\""
        ),
    )
    parser.add_argument(
        "--openai-key",
        default  = None,
        metavar  = "KEY",
        help     = "OpenAI API key (overrides OPENAI_API_KEY env-var).",
    )
    parser.add_argument(
        "--verbose", "-v",
        action   = "store_true",
        help     = "Enable DEBUG-level logging.",
    )

    return parser


# ── Validation ────────────────────────────────────────────────────────────────

def _validate_args(args: argparse.Namespace) -> None:
    parsed = urlparse(args.url)
    if parsed.scheme not in ("http", "https"):
        print(f"ERROR: URL must start with http:// or https://  Got: {args.url}", file=sys.stderr)
        sys.exit(1)

    if args.depth < 0:
        print("ERROR: --depth must be >= 0", file=sys.stderr)
        sys.exit(1)

    if args.depth > 5:
        print(
            f"WARNING: depth={args.depth} may crawl thousands of pages. "
            "Consider starting with depth ≤ 3.",
            file=sys.stderr,
        )

    if args.delay < 0:
        print("ERROR: --delay must be >= 0", file=sys.stderr)
        sys.exit(1)


# ── Main ──────────────────────────────────────────────────────────────────────

def main() -> None:
    parser = _build_parser()
    args   = parser.parse_args()

    _configure_logging(args.verbose)
    _validate_args(args)

    output_path = args.out or _default_output_path(args.url, args.depth)
    _print_banner(args.url, args.depth, args.mode, output_path, link_filter=args.link_filter)

    # ── Step 1: Crawl ──────────────────────────────────────────────────────
    is_catalog_mode = (args.mode == "program-catalog")

    if is_catalog_mode:
        print("⏳ Step 1/3 — Discovering & crawling program pages …")
        print(f"  ℹ  Program-catalog mode: collecting all links matching")
        print(f"     \"{args.link_filter or 'all links'}\" from the homepage,")
        print(f"     then fetching each program page once.\n")
        crawler = WebCrawler(
            seed_url            = args.url,
            max_depth           = 1,              # not used in section_links_only mode
            delay_sec           = args.delay,
            timeout_sec         = args.timeout,
            same_domain_only    = not args.cross_domain,
            link_text_filter    = args.link_filter,
            section_links_only  = True,
        )
    else:
        print("⏳ Step 1/3 — Crawling website …")
        crawler = WebCrawler(
            seed_url            = args.url,
            max_depth           = args.depth,
            delay_sec           = args.delay,
            timeout_sec         = args.timeout,
            same_domain_only    = not args.cross_domain,
            link_text_filter    = args.link_filter,
            section_links_only  = False,
        )

    pages = crawler.crawl()
    _print_crawl_summary(pages)

    if not pages:
        print("ERROR: No pages were crawled. Check the URL and try again.", file=sys.stderr)
        sys.exit(1)

    # ── Step 2 & 3: Extract / Summarise + Build document ───────────────────
    summariser = Summariser(
        mode           = "local" if is_catalog_mode else args.mode,
        openai_api_key = args.openai_key,
    )

    if is_catalog_mode:
        # ── Program-catalog path ───────────────────────────────────────────
        print(f"⏳ Step 2/3 — Extracting structured program data from {len(pages)} page(s) …")
        programs = summariser.extract_all_as_programs(pages)
        ok_prog  = sum(1 for p in programs if not p.error)
        print(f"  ✔  Extracted: {ok_prog}/{len(programs)} programs successfully\n")

        print(f"⏳ Step 3/3 — Building program catalog .docx → {output_path} …")
        saved_path = build_program_catalog(
            programs    = programs,
            output_path = output_path,
            seed_url    = args.url,
            link_filter = args.link_filter or "all links",
        )

        print()
        print("=" * 70)
        print(f"  ✅  Done!  Program catalog saved to:")
        print(f"      {saved_path}")
        print("=" * 70)
        print()
        print(f"  📚  {ok_prog} program(s) catalogued with:")
        print("       • Quick-facts table  (institution, duration, fee, mode)")
        print("       • Program overview / description")
        print("       • Curriculum modules table")
        print("       • Learning outcomes")
        print("       • Tools & Technologies")
        print("       • Eligibility")
        print()

    else:
        # ── Standard summarise path ────────────────────────────────────────
        print(f"⏳ Step 2/3 — Summarising {len(pages)} page(s) using '{args.mode}' mode …")
        summaries = summariser.summarise_all(pages)
        ok_sum = sum(1 for s in summaries if not s.error)
        print(f"  ✔  Summarised: {ok_sum}/{len(summaries)} pages successfully\n")

        print(f"⏳ Step 3/3 — Building .docx document → {output_path} …")
        saved_path = build_document(
            summaries       = summaries,
            output_path     = output_path,
            seed_url        = args.url,
            max_depth       = args.depth,
            summariser_mode = args.mode,
        )

        print()
        print("=" * 70)
        print(f"  ✅  Done!  Document saved to:")
        print(f"      {saved_path}")
        print("=" * 70)
        print()
        print("  💡  RAG tip: each page section is a self-contained chunk.")
        print("      Embed 'Intent + Summary' for dense retrieval; store")
        print("      URL and depth as metadata fields.")
        print()


if __name__ == "__main__":
    main()
