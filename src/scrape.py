#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import argparse
import os
import re
import sys
import time
import urllib.parse
from collections import deque
from dataclasses import dataclass
from datetime import datetime

import requests
from bs4 import BeautifulSoup
from tqdm import tqdm
from urllib.robotparser import RobotFileParser
import tldextract

# --- Readability (optional; we fall back cleanly if missing or broken) ---
try:
    from readability import Document as ReadabilityDocument  # readability-lxml
    _HAS_READABILITY = True
except Exception:
    ReadabilityDocument = None
    _HAS_READABILITY = False

# --- Markdownify for HTML -> Markdown ---
try:
    from markdownify import markdownify as md_convert
except Exception as e:
    print("ERROR: markdownify is required. Install with: pip install markdownify", file=sys.stderr)
    raise

# --- Optional DOCX support (only used if you pass .docx) ---
try:
    from docx import Document as DocxDocument
    from docx.shared import Pt
    _HAS_DOCX = True
except Exception:
    _HAS_DOCX = False


# ========================= Helpers =========================

def norm_url(base, href):
    if not href:
        return None
    href = href.strip()
    if href.startswith("#") or href.startswith("mailto:") or href.startswith("javascript:"):
        return None
    return urllib.parse.urljoin(base, href)

def same_site(url_a, url_b):
    a = tldextract.extract(url_a)
    b = tldextract.extract(url_b)
    return (a.registered_domain == b.registered_domain) and \
           (urllib.parse.urlparse(url_a).scheme == urllib.parse.urlparse(url_b).scheme)

def within_prefix(url, prefix):
    if not prefix:
        return True
    path = urllib.parse.urlparse(url).path
    return path.startswith(prefix)

def fetch(session, url, headers, timeout):
    resp = session.get(url, headers=headers, timeout=timeout)
    resp.raise_for_status()
    return resp

def polite_robot(base_url, session, headers, timeout):
    robots_url = urllib.parse.urljoin(base_url, "/robots.txt")
    rp = RobotFileParser()
    try:
        r = session.get(robots_url, headers=headers, timeout=timeout)
        if r.status_code == 200 and r.text:
            rp.parse(r.text.splitlines())
        else:
            rp = None
    except Exception:
        rp = None

    def robots_ok(url, method="GET"):
        if rp is None:
            return True
        return rp.can_fetch(headers.get("User-Agent", "*"), url)

    return robots_ok

def get_sitemap_urls(session, base_url, robots_ok, path_prefix, headers, timeout):
    candidates = [
        urllib.parse.urljoin(base_url, "/sitemap.xml"),
        urllib.parse.urljoin(base_url, "/sitemap_index.xml"),
        urllib.parse.urljoin(base_url, "/sitemap-index.xml"),
    ]
    urls = set()
    for sm in candidates:
        try:
            if not robots_ok(sm, "GET"):
                continue
            r = fetch(session, sm, headers, timeout)
            soup = BeautifulSoup(r.text, "xml")
            locs = [loc.get_text().strip() for loc in soup.find_all("loc")]
            final_locs = []
            for loc in locs:
                if loc.endswith(".xml"):
                    try:
                        if not robots_ok(loc, "GET"):
                            continue
                        r2 = fetch(session, loc, headers, timeout)
                        soup2 = BeautifulSoup(r2.text, "xml")
                        final_locs.extend([l.get_text().strip() for l in soup2.find_all("loc")])
                    except Exception:
                        pass
                else:
                    final_locs.append(loc)
            for u in final_locs:
                if same_site(base_url, u) and within_prefix(u, path_prefix):
                    urls.add(u)
        except Exception:
            pass
    return list(urls)

def html_to_markdown(html: str) -> str:
    """Convert cleaned HTML to Markdown (ATX headings, sane bullets)."""
    return md_convert(
        html,
        heading_style="ATX",
        strip=["svg", "iframe", "script", "style"],
        escape_asterisks=False,
        escape_underscores=False,
        bullets="*",
    ).strip()

def slugify(text: str) -> str:
    s = re.sub(r"[^a-zA-Z0-9\- ]+", "", text).strip().lower()
    s = re.sub(r"\s+", "-", s)
    return s or "page"

def extract_main_content(html, url, css_selector=None):
    """
    Return (title, main_html). Prefers Readability; can force a CSS container first.
    css_selector: optional CSS (e.g., 'article .prose') to pre-narrow content.
    """
    # If a selector is provided, try to target that first
    if css_selector:
        soup = BeautifulSoup(html, "lxml")
        node = soup.select_one(css_selector)
        if node:
            title = soup.title.get_text(strip=True) if soup.title else url
            # strip noisy tags within targeted node
            for tag in node(["script", "style", "noscript", "svg", "iframe", "form", "nav", "footer"]):
                tag.decompose()
            return title, str(node)

    # Otherwise try Readability
    if _HAS_READABILITY:
        try:
            d = ReadabilityDocument(html)
            title = (d.short_title() or url).strip()
            main_html = d.summary(html_partial=True)
            return title, main_html
        except Exception:
            pass

    # Fallback: soup-only
    soup = BeautifulSoup(html, "lxml")
    title = soup.title.get_text(strip=True) if soup.title else url
    for tag in soup(["script", "style", "noscript", "svg", "iframe", "form", "nav", "footer"]):
        tag.decompose()
    body = soup.body or soup
    return title, str(body)

def write_docx(pages, out_path):
    if not _HAS_DOCX:
        raise RuntimeError("python-docx is not installed. Install with: pip install python-docx")
    docx = DocxDocument()
    docx.core_properties.title = "Scraped Documentation"
    p = docx.add_paragraph(f"Generated on {datetime.utcnow().isoformat()}Z")
    p.runs[0].italic = True
    docx.add_page_break()

    def heading(text, level=1):
        para = docx.add_paragraph()
        run = para.add_run(text)
        run.bold = True
        run.font.size = Pt(16 if level == 1 else 14 if level == 2 else 12)

    for i, (title, url, html) in enumerate(pages, start=1):
        heading(title, 1)
        para = docx.add_paragraph()
        run = para.add_run(url)
        run.italic = True
        docx.add_paragraph("")
        # Convert HTML -> Markdown -> plain text (so docx stays light)
        md = html_to_markdown(html)
        # Chunk paragraphs to avoid huge runs
        CHUNK = 2000
        for idx in range(0, len(md), CHUNK):
            docx.add_paragraph(md[idx:idx+CHUNK])
        if i < len(pages):
            docx.add_page_break()

    docx.save(out_path)

def save_markdown_combined(pages, out_path):
    lines = []
    lines.append(f"<!-- Generated on {datetime.utcnow().isoformat()}Z -->\n")
    lines.append("# Documentation Dump\n")
    lines.append(f"_Total pages: {len(pages)}_\n")
    lines.append("## Table of Contents\n")
    for i, (title, url, _) in enumerate(pages, start=1):
        anchor = f"sec-{i}"
        lines.append(f"- [{title}](#{anchor})  \n  <sub>{url}</sub>")
    lines.append("")

    for i, (title, url, html) in enumerate(pages, start=1):
        anchor = f"sec-{i}"
        lines.append("\n---\n")
        lines.append(f"<a id=\"{anchor}\"></a>\n")
        lines.append(f"# {title}\n")
        lines.append(f"<sub>{url}</sub>\n")
        md = html_to_markdown(html)
        lines.append(md)
        lines.append("")

    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))

def save_markdown_per_page(pages, out_dir):
    os.makedirs(out_dir, exist_ok=True)
    index_lines = []
    index_lines.append(f"<!-- Generated on {datetime.utcnow().isoformat()}Z -->\n")
    index_lines.append("# Documentation Dump\n")
    index_lines.append(f"_Total pages: {len(pages)}_\n")
    index_lines.append("## Pages\n")

    for i, (title, url, html) in enumerate(pages, start=1):
        slug = f"{i:03d}-{slugify(title)}.md"
        index_lines.append(f"- [{title}]({slug})  \n  <sub>{url}</sub>")
        md = html_to_markdown(html)
        with open(os.path.join(out_dir, slug), "w", encoding="utf-8") as f:
            f.write(f"# {title}\n\n<sub>{url}</sub>\n\n{md}\n")

    with open(os.path.join(out_dir, "index.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(index_lines) + "\n")


# ========================= Crawler =========================

@dataclass
class Cfg:
    base_url: str
    out_path: str
    path_prefix: str | None
    max_pages: int
    delay: float
    timeout: int
    user_agent: str
    prefer_sitemap: bool
    css_selector: str | None

def crawl(cfg: Cfg):
    headers = {"User-Agent": cfg.user_agent}
    session = requests.Session()
    robots_ok = polite_robot(cfg.base_url, session, headers, cfg.timeout)

    # --- harvest URLs ---
    urls = set()
    if cfg.prefer_sitemap:
        urls.update(get_sitemap_urls(session, cfg.base_url, robots_ok, cfg.path_prefix, headers, cfg.timeout))

    if not urls:
        # fallback BFS
        seen = set()
        q = deque([cfg.base_url])
        while q and len(urls) < cfg.max_pages:
            cur = q.popleft()
            if cur in seen:
                continue
            seen.add(cur)
            try:
                if not same_site(cfg.base_url, cur) or not within_prefix(cur, cfg.path_prefix):
                    continue
                if not robots_ok(cur, "GET"):
                    continue
                r = fetch(session, cur, headers, cfg.timeout)
                ct = r.headers.get("Content-Type", "")
                if "text/html" not in ct:
                    continue
                urls.add(cur)
                if len(urls) >= cfg.max_pages:
                    break
                soup = BeautifulSoup(r.text, "lxml")
                for a in soup.find_all("a", href=True):
                    u = norm_url(cur, a["href"])
                    if not u:
                        continue
                    if same_site(cfg.base_url, u) and within_prefix(u, cfg.path_prefix):
                        if u not in seen:
                            q.append(u)
                time.sleep(cfg.delay)
            except Exception:
                continue

    # --- fetch + extract ---
    pages = []
    targets = list(urls)[: cfg.max_pages]
    for url in tqdm(targets, desc="Scraping pages"):
        try:
            if not robots_ok(url, "GET"):
                continue
            r = fetch(session, url, headers, cfg.timeout)
            title, main_html = extract_main_content(r.text, url, css_selector=cfg.css_selector)
            # skip obviously empty
            if not main_html or len(BeautifulSoup(main_html, "lxml").get_text(strip=True)) < 50:
                continue
            pages.append((title, url, main_html))
            time.sleep(cfg.delay)
        except Exception:
            continue

    # --- save ---
    ext = os.path.splitext(cfg.out_path)[1].lower()
    if ext == ".md":
        save_markdown_combined(pages, cfg.out_path)
    elif ext == ".txt":
        # simple .txt dump
        with open(cfg.out_path, "w", encoding="utf-8") as f:
            f.write(f"Generated on {datetime.utcnow().isoformat()}Z\n")
            f.write(f"Total pages: {len(pages)}\n\n")
            for i, (title, url, html) in enumerate(pages, start=1):
                md = html_to_markdown(html)
                f.write(f"# {title}\n{url}\n\n{md}\n\n{'-'*80}\n\n")
    elif ext == ".docx":
        write_docx(pages, cfg.out_path)
    else:
        # If out_path has no extension and is a directory -> per-page MD set
        if (not ext and (cfg.out_path.endswith("/") or cfg.out_path.endswith("\\") or not os.path.splitext(cfg.out_path)[1])):
            save_markdown_per_page(pages, cfg.out_path)
        else:
            # default to combined markdown
            save_markdown_combined(pages, cfg.out_path if ext == ".md" else f"{cfg.out_path}.md")

def main():
    ap = argparse.ArgumentParser(description="Scrape a docs site into Markdown (or TXT/DOCX).")
    ap.add_argument("base_url", help="Root docs URL (e.g., https://example.com/docs/)")
    ap.add_argument("-o", "--out", dest="out_path", default="site_docs.md",
                    help="Output path. Use .md for single file, a folder name for per-page MD, .txt or .docx also supported.")
    ap.add_argument("--prefix", default=None, help="Limit to path prefix (e.g., /docs)")
    ap.add_argument("--max-pages", type=int, default=500, help="Page limit")
    ap.add_argument("--delay", type=float, default=0.75, help="Seconds between requests")
    ap.add_argument("--timeout", type=int, default=15, help="HTTP timeout seconds")
    ap.add_argument("--ua", default="docs-scraper/1.1 (+respectful; contact: you@example.com)", help="User-Agent")
    ap.add_argument("--no-sitemap", action="store_true", help="Skip sitemap; crawl only")
    ap.add_argument("--selector", dest="css_selector", default=None,
                    help="Optional CSS selector to target the main content container (e.g., 'article .prose').")
    args = ap.parse_args()

    cfg = Cfg(
        base_url=args.base_url.rstrip("/"),
        out_path=args.out_path,
        path_prefix=args.prefix,
        max_pages=args.max_pages,
        delay=args.delay,
        timeout=args.timeout,
        user_agent=args.ua,
        prefer_sitemap=not args.no_sitemap,
        css_selector=args.css_selector,
    )
    crawl(cfg)

if __name__ == "__main__":
    main()
