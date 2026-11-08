#!/usr/bin/env python3
"""
doc-tool - one CLI (and library) to read, search and patch office documents.

Formats: .docx/.docm, .pdf, .pptx/.pptm, .xlsx/.xlsm
Conversion: pandoc-backed (.md <-> .docx/.odt/.html/...) and text export to .md.

Commands (`python doc_tool.py <command> -h` for options):
  info     <file>                    overview: pages/blocks/slides/sheets, metadata
  outline  <file>                    heading tree with block/page/slide numbers
  read     <file> [--range A-B]      text of the file or of a range
  search   <file> <query>            occurrences with location and context
  tables   <file> [--range A-B]      tables as Markdown
  replace  <file> <old> <new>        formatting-preserving replace (docx, pptx, xlsx)
  images   <file> [--output DIR]     extract embedded images
  render   <file.pdf> [--range A-B]  render PDF pages to PNG
  convert  <file> --to FORMAT        md/docx/odt/html conversion

Range units: docx = block (paragraph or table, 1-based), pdf = page,
pptx = slide, xlsx = row (applied to every selected sheet).
"""

from __future__ import annotations

import argparse
import hashlib
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Callable, Iterator

__version__ = "1.0.0"

SUPPORTED = {
    ".docx": "docx", ".docm": "docx",
    ".pdf": "pdf",
    ".pptx": "pptx", ".pptm": "pptx",
    ".xlsx": "xlsx", ".xlsm": "xlsx",
}
LEGACY = {".doc", ".ppt", ".xls", ".rtf"}
DEFAULT_MAX_CHARS = 20000
DEFAULT_SEARCH_LIMIT = 100
W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".svg", ".webp", ".tif", ".tiff", ".emf", ".wmf"}


class DocToolError(Exception):
    """User-facing error (bad input, missing dependency, unsupported operation)."""


# --------------------------------------------------------------------------- #
# Environment: output folder, pandoc, lazy imports
# --------------------------------------------------------------------------- #

def _find_up(dirname: str) -> Path | None:
    here = Path(__file__).resolve()
    for base in here.parents:
        cand = base / dirname
        if cand.is_dir():
            return cand
    return None


def output_dir() -> Path | None:
    """Default destination for created/modified files (`DOC_TOOL_OUTPUT_DIR` or nearest `10 Output`)."""
    env = os.environ.get("DOC_TOOL_OUTPUT_DIR", "").strip()
    if env:
        return Path(env)
    return _find_up("10 Output")


def attachments_dir() -> Path | None:
    env = os.environ.get("DOC_TOOL_ATTACHMENTS_DIR", "").strip()
    if env:
        return Path(env)
    return _find_up("08 Attachments")


def find_pandoc() -> str | None:
    found = shutil.which("pandoc")
    if found:
        return found
    local = Path(os.environ.get("LOCALAPPDATA", ""))
    progs = Path(os.environ.get("ProgramFiles", r"C:\Program Files"))
    candidates = [
        local / "Pandoc" / "pandoc.exe",
        progs / "Pandoc" / "pandoc.exe",
        local / "Microsoft" / "WinGet" / "Links" / "pandoc.exe",
    ]
    candidates += sorted((local / "Microsoft" / "WinGet" / "Packages").glob("JohnMacFarlane.Pandoc*/pandoc-*/pandoc.exe"))
    for c in candidates:
        if c.is_file():
            return str(c)
    return None


def _need(module: str, pip_name: str):
    try:
        return __import__(module)
    except ImportError as exc:
        raise DocToolError(f"Python package '{pip_name}' is not installed: pip install {pip_name}") from exc


def _pymupdf():
    try:
        import pymupdf  # type: ignore
        return pymupdf
    except ImportError:
        return _need("fitz", "pymupdf")


# --------------------------------------------------------------------------- #
# Generic helpers
# --------------------------------------------------------------------------- #

def detect_kind(path: Path) -> str:
    if not path.exists():
        raise DocToolError(f"File not found: {path}")
    ext = path.suffix.lower()
    if ext in SUPPORTED:
        return SUPPORTED[ext]
    if ext in LEGACY:
        raise DocToolError(f"Legacy format {ext} is not supported - re-save it as .docx/.pptx/.xlsx first.")
    raise DocToolError(f"Unsupported file type: {ext or '(no extension)'}")


def parse_range(spec) -> tuple[int, int | None] | None:
    """'5' -> (5,5); '3-9' -> (3,9); '7-' -> (7,None); '-4' -> (1,4); None/'' -> None."""
    if spec is None or str(spec).strip() == "":
        return None
    s = str(spec).strip()
    if s.isdigit():
        return int(s), int(s)
    m = re.fullmatch(r"(\d+)?\s*-\s*(\d+)?", s)
    if not m or (m.group(1) is None and m.group(2) is None):
        raise DocToolError(f"Bad range '{spec}'. Use N, A-B, A- or -B (1-based).")
    a = int(m.group(1)) if m.group(1) else 1
    b = int(m.group(2)) if m.group(2) else None
    if b is not None and b < a:
        raise DocToolError(f"Bad range '{spec}': end is before start.")
    return a, b


def in_range(i: int, rng) -> bool:
    return rng is None or (i >= rng[0] and (rng[1] is None or i <= rng[1]))


def past_range(i: int, rng) -> bool:
    return rng is not None and rng[1] is not None and i > rng[1]


class Out:
    """Accumulates output up to a character budget and reports where it stopped."""

    def __init__(self, max_chars: int | None, unit: str) -> None:
        self.parts: list[str] = []
        self.size = 0
        self.max = max_chars if max_chars and max_chars > 0 else None
        self.unit = unit
        self.stopped_at: str | None = None

    @property
    def full(self) -> bool:
        return self.stopped_at is not None

    def add(self, idx, text: str) -> bool:
        if self.full:
            return False
        if self.max and self.size + len(text) > self.max:
            if self.parts:
                self.stopped_at = str(idx)
                return False
            text = text[: self.max] + " ...[cut]"
        self.parts.append(text)
        self.size += len(text) + 1
        return True

    def render(self) -> str:
        body = "\n".join(self.parts)
        if self.full:
            body += (f"\n\n... [output limit {self.max} chars reached at {self.unit} {self.stopped_at}; "
                     f"continue with range {self.stopped_at}-]")
        return body


def table_md(rows: list[list[str]]) -> str:
    rows = [r for r in rows if r is not None]
    if not rows:
        return "(empty table)"
    width = max(len(r) for r in rows) or 1
    norm = [list(r) + [""] * (width - len(r)) for r in rows]

    def esc(c) -> str:
        return str(c if c is not None else "").replace("|", "\\|").replace("\r", "").replace("\n", "<br>").strip()

    lines = ["| " + " | ".join(esc(c) for c in norm[0]) + " |", "|" + "---|" * width]
    lines += ["| " + " | ".join(esc(c) for c in r) + " |" for r in norm[1:]]
    return "\n".join(lines)


def snippet(text: str, s: int, e: int, width: int = 70) -> str:
    a, b = max(0, s - width), min(len(text), e + width)
    pre = "..." if a > 0 else ""
    post = "..." if b < len(text) else ""
    res = f"{pre}{text[a:s]}<<{text[s:e]}>>{text[e:b]}{post}"
    return re.sub(r"\s+", " ", res)


def build_pattern(query: str, regex: bool, case_sensitive: bool) -> re.Pattern:
    if not query:
        raise DocToolError("Empty search text.")
    flags = 0 if case_sensitive else re.IGNORECASE
    try:
        return re.compile(query if regex else re.escape(query), flags)
    except re.error as exc:
        raise DocToolError(f"Bad regular expression: {exc}") from exc


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    for n in range(2, 1000):
        cand = path.with_name(f"{path.stem}_{n}{path.suffix}")
        if not cand.exists():
            return cand
    raise DocToolError(f"Cannot find a free file name for {path}")


def resolve_output(src: Path, output: str | None, in_place: bool, new_suffix: str | None = None) -> Path:
    """Where a modified/created file goes: explicit path > in place > `10 Output/` > next to source."""
    if in_place:
        return src
    if output:
        out = Path(output)
        if out.is_dir():
            out = out / (src.stem + (new_suffix or src.suffix))
        out.parent.mkdir(parents=True, exist_ok=True)
        return out
    name = src.stem + (new_suffix or src.suffix)
    base = output_dir() or src.parent
    out = base / name
    if out.resolve() == src.resolve() and new_suffix is None:
        return src  # file already lives in the output folder: edit it there
    if out.resolve() == src.resolve() or out.exists():
        out = unique_path(base / f"{src.stem}_edited{new_suffix or src.suffix}")
    return out


def replace_in_runs(runs: list, pattern: re.Pattern, repl: Callable[[re.Match], str], apply: bool) -> int:
    """Replace matches in the concatenated text of `runs`, keeping each run's formatting.

    The replacement text goes into the run where the match starts; the matched
    characters are removed from the following runs. Returns number of matches.
    """
    texts = [r.text or "" for r in runs]
    orig = list(texts)
    full = "".join(texts)
    matches = [m for m in pattern.finditer(full) if m.end() > m.start()]
    if not matches or not apply:
        return len(matches)
    lengths = [len(t) for t in texts]
    starts, pos = [], 0
    for ln in lengths:
        starts.append(pos)
        pos += ln

    def run_at(x: int) -> int:
        for k, (st, ln) in enumerate(zip(starts, lengths)):
            if st <= x < st + ln:
                return k
        return len(runs) - 1

    for m in reversed(matches):
        s, e = m.span()
        i, j = run_at(s), run_at(e - 1)
        off_s, off_e = s - starts[i], e - starts[j]
        new = repl(m)
        if i == j:
            texts[i] = texts[i][:off_s] + new + texts[i][off_e:]
        else:
            texts[i] = texts[i][:off_s] + new
            for k in range(i + 1, j):
                texts[k] = ""
            texts[j] = texts[j][off_e:]
    for r, old, new in zip(runs, orig, texts):
        if old != new:
            r.text = new
    return len(matches)


# --------------------------------------------------------------------------- #
# DOCX
# --------------------------------------------------------------------------- #

def _local(tag) -> str:
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def _docx_open(path: Path):
    docx = _need("docx", "python-docx")
    try:
        return docx.Document(str(path))
    except Exception as exc:
        raise DocToolError(f"Cannot open DOCX: {exc}") from exc


def _docx_blocks(doc) -> Iterator:
    """Top-level body blocks in order: Paragraph or Table (content controls are unwrapped)."""
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    def walk(parent_el):
        for child in parent_el.iterchildren():
            tag = _local(child.tag)
            if tag == "p":
                yield Paragraph(child, doc)
            elif tag == "tbl":
                yield Table(child, doc)
            elif tag == "sdt":
                content = child.find(W_NS + "sdtContent")
                if content is not None:
                    yield from walk(content)

    yield from walk(doc.element.body)


def _p_runs(p_el) -> list:
    """All w:r elements that belong to this paragraph (incl. hyperlinks/insertions, excl. deletions)."""
    res = []
    for r in p_el.iter(W_NS + "r"):
        anc, ok = r.getparent(), True
        while anc is not None and anc is not p_el:
            if _local(anc.tag) in ("p", "del", "moveFrom"):
                ok = False
                break
            anc = anc.getparent()
        if ok:
            res.append(r)
    return res


def _run_objs(p_el) -> list:
    from docx.text.run import Run
    return [Run(r, None) for r in _p_runs(p_el)]


def _p_text(p_el) -> str:
    return "".join((r.text or "") for r in _run_objs(p_el))


def _docx_heading_level(p) -> int | None:
    """0 = Title, 1..9 = heading level, None = body text. Works with localized style names."""

    def from_ppr(el):
        if el is None:
            return None
        ppr = el.find(W_NS + "pPr")
        if ppr is None:
            return None
        o = ppr.find(W_NS + "outlineLvl")
        if o is None:
            return None
        try:
            v = int(o.get(W_NS + "val"))
        except (TypeError, ValueError):
            return None
        return v + 1 if v < 9 else -1

    lv = from_ppr(p._p)
    if lv == -1:
        return None
    if lv:
        return lv
    try:
        style = p.style
    except Exception:
        style = None
    for _ in range(10):
        if style is None:
            break
        name = (style.name or "").strip()
        m = re.match(r"^(heading|标题|заголовок|überschrift|titre)\s*(\d)", name, re.I)
        if m:
            return int(m.group(2))
        if name.lower() in ("title", "标题", "название", "заголовок"):
            return 0
        lv = from_ppr(style.element)
        if lv == -1:
            return None
        if lv:
            return lv
        style = style.base_style
    return None


def _docx_table_rows(table) -> list[list[str]]:
    rows: list[list[str]] = []
    try:
        for row in table.rows:
            cells, prev = [], None
            for c in row.cells:
                if prev is not None and c._tc is prev:
                    continue  # horizontally merged cell repeated by python-docx
                prev = c._tc
                cells.append(c.text.strip())
            rows.append(cells)
    except Exception:
        rows = []
        for tr in table._tbl.iter(W_NS + "tr"):
            rows.append(["".join(t.text or "" for t in tc.iter(W_NS + "t")) for tc in tr.iter(W_NS + "tc")])
    return rows


def _docx_has_image(p_el) -> bool:
    return any(True for _ in p_el.iter(W_NS + "drawing")) or any(True for _ in p_el.iter(W_NS + "pict"))


def _docx_stories(doc) -> list[tuple[str, object, bool]]:
    """(label, root element, writable) for headers, footers, footnotes, endnotes."""
    from docx.oxml import parse_xml
    res, seen = [], set()
    for rel in doc.part.rels.values():
        kind = rel.reltype.rsplit("/", 1)[-1]
        if rel.is_external or kind not in ("header", "footer", "footnotes", "endnotes"):
            continue
        part = rel.target_part
        if id(part) in seen:
            continue
        seen.add(id(part))
        label = str(part.partname).rsplit("/", 1)[-1].replace(".xml", "")
        el = getattr(part, "_element", None)
        if el is not None:
            res.append((label, el, True))
        else:
            try:
                res.append((label, parse_xml(part.blob), False))
            except Exception:
                pass
    return res


def docx_info(path: Path) -> str:
    doc = _docx_open(path)
    n_blocks = n_par = n_tab = n_head = n_words = 0
    for b in _docx_blocks(doc):
        n_blocks += 1
        if hasattr(b, "rows"):
            n_tab += 1
            continue
        t = _p_text(b._p)
        if t.strip():
            n_par += 1
            n_words += len(t.split())
        if _docx_heading_level(b) is not None:
            n_head += 1
    n_img = sum(1 for r in doc.part.rels.values() if r.reltype.endswith("/image"))
    cp = doc.core_properties
    lines = [
        f"File: {path.name}  ({path.stat().st_size / 1024:.1f} KB, DOCX)",
        f"Blocks: {n_blocks}  (paragraphs with text: {n_par}, tables: {n_tab}, headings: {n_head})",
        f"Words: ~{n_words}   Images: {n_img}   Sections: {len(doc.sections)}",
    ]
    meta = {"title": cp.title, "author": cp.author, "last_modified_by": cp.last_modified_by,
            "created": cp.created, "modified": cp.modified}
    meta_s = ", ".join(f"{k}: {v}" for k, v in meta.items() if v)
    if meta_s:
        lines.append(f"Metadata: {meta_s}")
    stories = [s[0] for s in _docx_stories(doc)]
    if stories:
        lines.append(f"Other stories: {', '.join(stories)}")
    lines.append("Range unit: block (paragraph or table). Use `outline` for heading positions.")
    return "\n".join(lines)


def docx_outline(path: Path) -> str:
    doc = _docx_open(path)
    lines = []
    total = 0
    for i, b in enumerate(_docx_blocks(doc), 1):
        total = i
        if hasattr(b, "rows"):
            continue
        lv = _docx_heading_level(b)
        if lv is None:
            continue
        text = _p_text(b._p).strip()
        if text:
            lines.append(f"{'  ' * max(lv - 1, 0)}[{i}] {'Title: ' if lv == 0 else ''}{text}")
    if not lines:
        return f"No headings found ({total} blocks). Use `read` with --range."
    return f"Outline of {path.name} ({total} blocks):\n" + "\n".join(lines)


def docx_read(path: Path, rng=None, max_chars=DEFAULT_MAX_CHARS, tables: bool = True) -> str:
    doc = _docx_open(path)
    out = Out(max_chars, "block")
    for i, b in enumerate(_docx_blocks(doc), 1):
        if past_range(i, rng) or out.full:
            break
        if not in_range(i, rng):
            continue
        if hasattr(b, "rows"):
            rows = _docx_table_rows(b)
            head = f"[{i}] TABLE {len(rows)}x{max((len(r) for r in rows), default=0)}"
            out.add(i, head + ("\n" + table_md(rows) if tables else ""))
            continue
        text = _p_text(b._p).strip()
        img = _docx_has_image(b._p)
        if not text and not img:
            continue
        lv = _docx_heading_level(b)
        prefix = ("#" * max(lv, 1) + " ") if lv is not None else ""
        if lv is None and b._p.pPr is not None and b._p.pPr.numPr is not None:
            prefix = "- "
        out.add(i, f"[{i}] {prefix}{text}{' [image]' if img else ''}")
    return out.render() or "(no text in this range)"


def docx_search(path: Path, pattern: re.Pattern, limit: int) -> tuple[list[str], int]:
    doc = _docx_open(path)
    # lxml keeps one proxy per node while it is referenced, so element identity is a stable key
    top_el = {b._element: i for i, b in enumerate(_docx_blocks(doc), 1)}
    hits: list[str] = []
    total = 0

    def scan(label_fn, root):
        nonlocal total
        for p in root.iter(W_NS + "p"):
            text = _p_text(p)
            for m in pattern.finditer(text):
                total += 1
                if len(hits) < limit:
                    hits.append(f"[{label_fn(p)}] {snippet(text, m.start(), m.end())}")

    def body_label(p):
        anc, in_table = p, False
        while anc is not None:
            if anc in top_el:
                return f"block {top_el[anc]}{' table' if in_table or _local(anc.tag) == 'tbl' else ''}"
            if _local(anc.tag) == "tc":
                in_table = True
            anc = anc.getparent()
        return "body"

    scan(body_label, doc.element.body)
    for label, root, _w in _docx_stories(doc):
        scan(lambda _p, lb=label: lb, root)
    return hits, total


def docx_tables(path: Path, rng=None, max_chars=DEFAULT_MAX_CHARS) -> str:
    doc = _docx_open(path)
    out = Out(max_chars, "block")
    n = 0
    for i, b in enumerate(_docx_blocks(doc), 1):
        if past_range(i, rng) or out.full:
            break
        if in_range(i, rng) and hasattr(b, "rows"):
            n += 1
            out.add(i, f"[{i}] Table {n}\n{table_md(_docx_table_rows(b))}\n")
    return out.render() or "No tables in this range."


def docx_replace(path: Path, pattern, repl, out_path: Path, apply: bool) -> tuple[int, list[str]]:
    doc = _docx_open(path)
    total, notes = 0, []
    roots = [("body", doc.element.body, True)] + _docx_stories(doc)
    for label, root, writable in roots:
        n = 0
        for p in root.iter(W_NS + "p"):
            n += replace_in_runs(_run_objs(p), pattern, repl, apply and writable)
        if n:
            if writable:
                total += n
                notes.append(f"{label}: {n}")
            else:
                notes.append(f"{label}: {n} found but NOT replaced (read-only part)")
    if apply and total:
        doc.save(str(out_path))
    return total, notes


def docx_images(path: Path, dest: Path) -> list[Path]:
    doc = _docx_open(path)
    saved, seen = [], set()
    for rel in doc.part.rels.values():
        if rel.is_external or not rel.reltype.endswith("/image"):
            continue
        blob = rel.target_part.blob
        h = hashlib.sha1(blob).hexdigest()
        if h in seen:
            continue
        seen.add(h)
        name = str(rel.target_part.partname).rsplit("/", 1)[-1]
        dest.mkdir(parents=True, exist_ok=True)
        target = unique_path(dest / name)
        target.write_bytes(blob)
        saved.append(target)
    return saved


# --------------------------------------------------------------------------- #
# PDF
# --------------------------------------------------------------------------- #

def _pdf_open(path: Path):
    pm = _pymupdf()
    try:
        doc = pm.open(str(path))
    except Exception as exc:
        raise DocToolError(f"Cannot open PDF: {exc}") from exc
    if doc.needs_pass:
        raise DocToolError("PDF is password-protected.")
    return doc


def pdf_info(path: Path) -> str:
    doc = _pdf_open(path)
    n = doc.page_count
    probe = min(n, 5)
    text_pages = sum(1 for i in range(probe) if doc[i].get_text("text").strip())
    lines = [f"File: {path.name}  ({path.stat().st_size / 1024:.1f} KB, PDF)", f"Pages: {n}"]
    if n:
        r = doc[0].rect
        lines.append(f"Page size: {r.width:.0f}x{r.height:.0f} pt")
    lines.append(f"Text layer: {text_pages}/{probe} of the first pages have text"
                 + ("  -> probably scanned: use `render` and view the PNG" if probe and text_pages == 0 else ""))
    toc = doc.get_toc(simple=True)
    lines.append(f"Bookmarks (TOC entries): {len(toc)}")
    meta = {k: v for k, v in (doc.metadata or {}).items() if v and k in ("title", "author", "subject", "creator", "creationDate", "modDate")}
    if meta:
        lines.append("Metadata: " + ", ".join(f"{k}: {v}" for k, v in meta.items()))
    lines.append("Range unit: page.")
    return "\n".join(lines)


def pdf_outline(path: Path) -> str:
    doc = _pdf_open(path)
    toc = doc.get_toc(simple=True)
    if toc:
        lines = [f"{'  ' * (lv - 1)}[p.{page}] {title.strip()}" for lv, title, page in toc]
        return f"Outline of {path.name} ({doc.page_count} pages, from bookmarks):\n" + "\n".join(lines)
    # Fallback: lines set in a noticeably larger font than the body text
    sizes: dict[float, int] = {}
    cands: list[tuple[int, float, str]] = []
    for pno in range(doc.page_count):
        for block in doc[pno].get_text("dict").get("blocks", []):
            for line in block.get("lines", []):
                spans = [s for s in line.get("spans", []) if s.get("text", "").strip()]
                if not spans:
                    continue
                text = "".join(s["text"] for s in spans).strip()
                size = round(max(s["size"] for s in spans), 1)
                sizes[size] = sizes.get(size, 0) + len(text)
                if 2 < len(text) < 120:
                    cands.append((pno + 1, size, text))
    if not sizes:
        return "No bookmarks and no text layer (scanned PDF?). Use `render`."
    body = max(sizes.items(), key=lambda kv: kv[1])[0]
    heads = [(p, s, t) for p, s, t in cands if s >= body * 1.18]
    if not heads:
        return f"No bookmarks; no lines larger than body text ({body}pt). Use `read` with --range."
    levels = sorted({s for _, s, _ in heads}, reverse=True)[:4]
    lines = []
    for p, s, t in heads[:300]:
        lv = levels.index(s) if s in levels else len(levels) - 1
        lines.append(f"{'  ' * lv}[p.{p}] {t}")
    return (f"Outline of {path.name} ({doc.page_count} pages, guessed from font sizes, body ~{body}pt):\n"
            + "\n".join(lines))


def pdf_read(path: Path, rng=None, max_chars=DEFAULT_MAX_CHARS) -> str:
    doc = _pdf_open(path)
    out = Out(max_chars, "page")
    for pno in range(doc.page_count):
        i = pno + 1
        if past_range(i, rng) or out.full:
            break
        if not in_range(i, rng):
            continue
        text = doc[pno].get_text("text").strip()
        out.add(i, f"=== Page {i} ===\n" + (text or "(no text layer on this page - use `render`)"))
    return out.render() or f"No pages in this range (document has {doc.page_count})."


def pdf_search(path: Path, pattern: re.Pattern, limit: int) -> tuple[list[str], int]:
    doc = _pdf_open(path)
    hits, total = [], 0
    for pno in range(doc.page_count):
        text = re.sub(r"\s+", " ", doc[pno].get_text("text"))  # phrases may wrap across lines
        for m in pattern.finditer(text):
            total += 1
            if len(hits) < limit:
                hits.append(f"[p.{pno + 1}] {snippet(text, m.start(), m.end())}")
    return hits, total


def pdf_tables(path: Path, rng=None, max_chars=DEFAULT_MAX_CHARS) -> str:
    doc = _pdf_open(path)
    out = Out(max_chars, "page")
    for pno in range(doc.page_count):
        i = pno + 1
        if past_range(i, rng) or out.full:
            break
        if not in_range(i, rng):
            continue
        try:
            found = doc[pno].find_tables()
        except Exception as exc:
            raise DocToolError(f"Table detection is not available in this PyMuPDF build: {exc}") from exc
        for k, tab in enumerate(found.tables, 1):
            rows = [[c if c is not None else "" for c in row] for row in tab.extract()]
            out.add(i, f"[p.{i}] Table {k}\n{table_md(rows)}\n")
    return out.render() or "No tables detected in this range."


def pdf_images(path: Path, dest: Path) -> list[Path]:
    doc = _pdf_open(path)
    saved, seen = [], set()
    for pno in range(doc.page_count):
        for img in doc[pno].get_images(full=True):
            xref = img[0]
            if xref in seen:
                continue
            seen.add(xref)
            try:
                data = doc.extract_image(xref)
            except Exception:
                continue
            if not data or not data.get("image"):
                continue
            dest.mkdir(parents=True, exist_ok=True)
            target = unique_path(dest / f"p{pno + 1:03d}_x{xref}.{data.get('ext', 'png')}")
            target.write_bytes(data["image"])
            saved.append(target)
    return saved


def pdf_render(path: Path, rng, dpi: int, dest: Path) -> list[Path]:
    doc = _pdf_open(path)
    if rng is None:
        rng = (1, 1)
    saved = []
    dest.mkdir(parents=True, exist_ok=True)
    for pno in range(doc.page_count):
        i = pno + 1
        if past_range(i, rng):
            break
        if not in_range(i, rng):
            continue
        target = dest / f"{path.stem}_p{i:03d}.png"
        doc[pno].get_pixmap(dpi=dpi).save(str(target))
        saved.append(target)
    return saved


# --------------------------------------------------------------------------- #
# PPTX
# --------------------------------------------------------------------------- #

def _pptx_open(path: Path):
    pptx = _need("pptx", "python-pptx")
    try:
        return pptx.Presentation(str(path))
    except Exception as exc:
        raise DocToolError(f"Cannot open PPTX: {exc}") from exc


def _pptx_shapes(shapes) -> Iterator:
    for sh in shapes:
        try:
            if hasattr(sh, "shapes") and sh.shape_type is not None and int(sh.shape_type) == 6:  # GROUP
                yield from _pptx_shapes(sh.shapes)
                continue
        except Exception:
            pass
        yield sh


def _pptx_title(slide) -> str:
    try:
        t = slide.shapes.title
        return t.text_frame.text.strip() if t is not None and t.has_text_frame else ""
    except Exception:
        return ""


def _pptx_paragraphs(slide, notes: bool = True) -> Iterator[tuple[str, object]]:
    """(where, paragraph) for every text paragraph on a slide (shapes, tables, optionally notes)."""
    for sh in _pptx_shapes(slide.shapes):
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                yield "shape", p
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    for p in cell.text_frame.paragraphs:
                        yield "table", p
    if notes and slide.has_notes_slide:
        tf = slide.notes_slide.notes_text_frame
        if tf is not None:
            for p in tf.paragraphs:
                yield "notes", p


def _pptx_ptext(p) -> str:
    return "".join(r.text or "" for r in p.runs)


def pptx_info(path: Path) -> str:
    prs = _pptx_open(path)
    slides = list(prs.slides)
    n_tab = n_pic = n_chart = n_notes = 0
    for s in slides:
        for sh in _pptx_shapes(s.shapes):
            n_tab += bool(getattr(sh, "has_table", False) and sh.has_table)
            n_chart += bool(getattr(sh, "has_chart", False) and sh.has_chart)
            n_pic += hasattr(sh, "image")
        n_notes += bool(s.has_notes_slide and s.notes_slide.notes_text_frame is not None
                        and s.notes_slide.notes_text_frame.text.strip())
    cp = prs.core_properties
    lines = [
        f"File: {path.name}  ({path.stat().st_size / 1024:.1f} KB, PPTX)",
        f"Slides: {len(slides)}   Size: {prs.slide_width.cm:.1f}x{prs.slide_height.cm:.1f} cm" if prs.slide_width else f"Slides: {len(slides)}",
        f"Tables: {n_tab}   Pictures: {n_pic}   Charts: {n_chart}   Slides with notes: {n_notes}",
    ]
    meta = ", ".join(f"{k}: {v}" for k, v in {"title": cp.title, "author": cp.author, "modified": cp.modified}.items() if v)
    if meta:
        lines.append(f"Metadata: {meta}")
    lines.append("Range unit: slide.")
    return "\n".join(lines)


def pptx_outline(path: Path) -> str:
    prs = _pptx_open(path)
    lines = []
    for i, s in enumerate(prs.slides, 1):
        title = _pptx_title(s)
        if not title:
            first = next((_pptx_ptext(p).strip() for _w, p in _pptx_paragraphs(s, notes=False) if _pptx_ptext(p).strip()), "")
            title = f"(no title) {first[:80]}" if first else "(empty)"
        lines.append(f"[{i}] {title}")
    return f"Outline of {path.name} ({len(lines)} slides):\n" + "\n".join(lines)


def pptx_read(path: Path, rng=None, max_chars=DEFAULT_MAX_CHARS, tables: bool = True, notes: bool = True) -> str:
    prs = _pptx_open(path)
    out = Out(max_chars, "slide")
    for i, s in enumerate(prs.slides, 1):
        if past_range(i, rng) or out.full:
            break
        if not in_range(i, rng):
            continue
        parts = [f"=== Slide {i}: {_pptx_title(s) or '(no title)'} ==="]
        for sh in _pptx_shapes(s.shapes):
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    t = _pptx_ptext(p).strip()
                    if t:
                        parts.append("  " * (p.level or 0) + "- " + t)
            if getattr(sh, "has_table", False) and sh.has_table:
                rows = [[c.text_frame.text.strip() for c in r.cells] for r in sh.table.rows]
                parts.append(table_md(rows) if tables else f"[table {len(rows)} rows]")
            if getattr(sh, "has_chart", False) and sh.has_chart:
                try:
                    parts.append(f"[chart: {sh.chart.chart_type}]")
                except Exception:
                    parts.append("[chart]")
            if hasattr(sh, "image"):
                parts.append(f"[image: {sh.name}]")
        if notes and s.has_notes_slide and s.notes_slide.notes_text_frame is not None:
            nt = s.notes_slide.notes_text_frame.text.strip()
            if nt:
                parts.append("Notes: " + nt)
        out.add(i, "\n".join(parts))
    return out.render() or "No slides in this range."


def pptx_search(path: Path, pattern: re.Pattern, limit: int) -> tuple[list[str], int]:
    prs = _pptx_open(path)
    hits, total = [], 0
    for i, s in enumerate(prs.slides, 1):
        for where, p in _pptx_paragraphs(s):
            text = _pptx_ptext(p)
            for m in pattern.finditer(text):
                total += 1
                if len(hits) < limit:
                    hits.append(f"[slide {i}{'' if where == 'shape' else ' ' + where}] {snippet(text, m.start(), m.end())}")
    return hits, total


def pptx_tables(path: Path, rng=None, max_chars=DEFAULT_MAX_CHARS) -> str:
    prs = _pptx_open(path)
    out = Out(max_chars, "slide")
    for i, s in enumerate(prs.slides, 1):
        if past_range(i, rng) or out.full:
            break
        if not in_range(i, rng):
            continue
        for sh in _pptx_shapes(s.shapes):
            if getattr(sh, "has_table", False) and sh.has_table:
                rows = [[c.text_frame.text.strip() for c in r.cells] for r in sh.table.rows]
                out.add(i, f"[slide {i}] {sh.name}\n{table_md(rows)}\n")
    return out.render() or "No tables in this range."


def pptx_replace(path: Path, pattern, repl, out_path: Path, apply: bool) -> tuple[int, list[str]]:
    prs = _pptx_open(path)
    total, notes = 0, []
    for i, s in enumerate(prs.slides, 1):
        n = sum(replace_in_runs(list(p.runs), pattern, repl, apply) for _w, p in _pptx_paragraphs(s))
        if n:
            total += n
            notes.append(f"slide {i}: {n}")
    if apply and total:
        prs.save(str(out_path))
    return total, notes


def pptx_images(path: Path, dest: Path) -> list[Path]:
    prs = _pptx_open(path)
    saved, seen = [], set()
    for i, s in enumerate(prs.slides, 1):
        for sh in _pptx_shapes(s.shapes):
            if not hasattr(sh, "image"):
                continue
            try:
                img = sh.image
                blob, ext = img.blob, img.ext
            except Exception:
                continue
            h = hashlib.sha1(blob).hexdigest()
            if h in seen:
                continue
            seen.add(h)
            dest.mkdir(parents=True, exist_ok=True)
            target = unique_path(dest / f"slide{i:03d}_{len(saved) + 1}.{ext}")
            target.write_bytes(blob)
            saved.append(target)
    return saved



# --------------------------------------------------------------------------- #
# XLSX
# --------------------------------------------------------------------------- #

def _xlsx_open(path: Path, data_only: bool = True):
    openpyxl = _need("openpyxl", "openpyxl")
    try:
        return openpyxl.load_workbook(str(path), data_only=data_only)
    except Exception as exc:
        raise DocToolError(f"Cannot open XLSX: {exc}") from exc


def _xlsx_sheets(wb, sheet: str | None):
    if not sheet:
        return [wb[n] for n in wb.sheetnames]
    if sheet in wb.sheetnames:
        return [wb[sheet]]
    low = sheet.lower()
    for n in wb.sheetnames:
        if n.lower() == low:
            return [wb[n]]
    raise DocToolError(f"Sheet '{sheet}' not found. Available: {', '.join(wb.sheetnames)}")


def xlsx_info(path: Path) -> str:
    wb = _xlsx_open(path, data_only=False)
    lines = [
        f"File: {path.name}  ({path.stat().st_size / 1024:.1f} KB, XLSX)",
        f"Sheets ({len(wb.sheetnames)}):",
    ]
    for name in wb.sheetnames:
        ws = wb[name]
        f_cnt = sum(1 for row in ws.iter_rows(values_only=True) for v in row if isinstance(v, str) and v.startswith("="))
        img_cnt = len(getattr(ws, "_images", []))
        lines.append(f"  - {name}: {ws.max_row}x{ws.max_column} (formulas: {f_cnt}, images: {img_cnt})")
    lines.append("Range unit: row (1-based). Use --sheet NAME to filter.")
    return "\n".join(lines)


def xlsx_outline(path: Path) -> str:
    wb = _xlsx_open(path, data_only=True)
    lines = [f"Outline of {path.name} ({len(wb.sheetnames)} sheets):"]
    for name in wb.sheetnames:
        ws = wb[name]
        header = []
        for r in ws.iter_rows(min_row=1, max_row=min(10, ws.max_row), values_only=True):
            vals = [str(v).strip() for v in r if v is not None and str(v).strip()]
            if vals:
                header = vals[:10]
                break
        hdr_s = ", ".join(header) if header else "(empty)"
        lines.append(f"[{name}] ({ws.max_row}x{ws.max_column}) Headers: {hdr_s}")
    return "\n".join(lines)


def xlsx_read(path: Path, rng=None, sheet: str | None = None, max_chars=DEFAULT_MAX_CHARS) -> str:
    wb = _xlsx_open(path, data_only=True)
    out = Out(max_chars, "row")
    for ws in _xlsx_sheets(wb, sheet):
        rows = []
        for idx, r in enumerate(ws.iter_rows(values_only=True), 1):
            if past_range(idx, rng):
                break
            if not in_range(idx, rng):
                continue
            vals = ["" if v is None else str(v) for v in r]
            while vals and vals[-1] == "":
                vals.pop()
            if any(vals):
                rows.append([str(idx)] + vals)
        hdr = f"=== Sheet: {ws.title} ({ws.max_row}x{ws.max_column}) ==="
        if rows:
            max_w = max(len(r) for r in rows) - 1
            col_hdr = ["#"] + [f"C{i}" for i in range(1, max_w + 1)]
            out.add(ws.title, hdr + "\n" + table_md([col_hdr] + rows))
        else:
            out.add(ws.title, hdr + "\n(no non-empty rows in range)")
    return out.render()


def xlsx_search(path: Path, pattern: re.Pattern, limit: int, sheet: str | None = None) -> tuple[list[str], int]:
    wb = _xlsx_open(path, data_only=True)
    hits, total = [], 0
    for ws in _xlsx_sheets(wb, sheet):
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                text = str(cell.value)
                for m in pattern.finditer(text):
                    total += 1
                    if len(hits) < limit:
                        hits.append(f"[{ws.title}!{cell.coordinate}] {snippet(text, m.start(), m.end())}")
    return hits, total


def xlsx_tables(path: Path, rng=None, sheet: str | None = None, max_chars=DEFAULT_MAX_CHARS) -> str:
    return xlsx_read(path, rng=rng, sheet=sheet, max_chars=max_chars)


def xlsx_replace(path: Path, pattern: re.Pattern, repl, out_path: Path, apply: bool, sheet: str | None = None) -> tuple[int, list[str]]:
    wb = _xlsx_open(path, data_only=False)
    total, notes = 0, []
    for ws in _xlsx_sheets(wb, sheet):
        n = 0
        for row in ws.iter_rows():
            for cell in row:
                val = cell.value
                if not isinstance(val, str) or val.startswith("="):
                    continue
                matches = list(pattern.finditer(val))
                if matches:
                    n += len(matches)
                    if apply:
                        cell.value = pattern.sub(repl, val)
        if n:
            total += n
            notes.append(f"{ws.title}: {n}")
    if apply and total:
        wb.save(str(out_path))
    return total, notes


def xlsx_images(path: Path, dest: Path) -> list[Path]:
    import zipfile
    saved, seen = [], set()
    with zipfile.ZipFile(str(path), "r") as zf:
        for name in zf.namelist():
            if not name.startswith("xl/media/"):
                continue
            blob = zf.read(name)
            h = hashlib.sha1(blob).hexdigest()
            if h in seen:
                continue
            seen.add(h)
            dest.mkdir(parents=True, exist_ok=True)
            target = unique_path(dest / Path(name).name)
            target.write_bytes(blob)
            saved.append(target)
    return saved



# --------------------------------------------------------------------------- #
# Public API (used by CLI and MCP server `vault-doc`)
# --------------------------------------------------------------------------- #

def cmd_info(file: str) -> str:
    p = Path(file)
    k = detect_kind(p)
    return {"docx": docx_info, "pdf": pdf_info, "pptx": pptx_info, "xlsx": xlsx_info}[k](p)


def cmd_outline(file: str) -> str:
    p = Path(file)
    k = detect_kind(p)
    return {"docx": docx_outline, "pdf": pdf_outline, "pptx": pptx_outline, "xlsx": xlsx_outline}[k](p)


def cmd_read(
    file: str,
    range_spec: str | None = None,
    sheet: str | None = None,
    max_chars: int = DEFAULT_MAX_CHARS,
    tables: bool = True,
    notes: bool = True,
) -> str:
    p = Path(file)
    k = detect_kind(p)
    rng = parse_range(range_spec)
    if k == "docx":
        return docx_read(p, rng=rng, max_chars=max_chars, tables=tables)
    if k == "pdf":
        return pdf_read(p, rng=rng, max_chars=max_chars)
    if k == "pptx":
        return pptx_read(p, rng=rng, max_chars=max_chars, tables=tables, notes=notes)
    return xlsx_read(p, rng=rng, sheet=sheet, max_chars=max_chars)


def cmd_search(
    file: str,
    query: str,
    regex: bool = False,
    case_sensitive: bool = False,
    limit: int = DEFAULT_SEARCH_LIMIT,
    sheet: str | None = None,
) -> str:
    p = Path(file)
    k = detect_kind(p)
    pat = build_pattern(query, regex=regex, case_sensitive=case_sensitive)
    if k == "docx":
        hits, total = docx_search(p, pat, limit)
    elif k == "pdf":
        hits, total = pdf_search(p, pat, limit)
    elif k == "pptx":
        hits, total = pptx_search(p, pat, limit)
    else:
        hits, total = xlsx_search(p, pat, limit, sheet=sheet)
    if not total:
        return f"No matches for '{query}' in {p.name}."
    head = f"Matches for '{query}' in {p.name}: {total}" + (f" (showing first {len(hits)})" if total > len(hits) else "")
    return head + "\n" + "\n".join(hits)


def cmd_tables(
    file: str,
    range_spec: str | None = None,
    sheet: str | None = None,
    max_chars: int = DEFAULT_MAX_CHARS,
) -> str:
    p = Path(file)
    k = detect_kind(p)
    rng = parse_range(range_spec)
    if k == "docx":
        return docx_tables(p, rng=rng, max_chars=max_chars)
    if k == "pdf":
        return pdf_tables(p, rng=rng, max_chars=max_chars)
    if k == "pptx":
        return pptx_tables(p, rng=rng, max_chars=max_chars)
    return xlsx_tables(p, rng=rng, sheet=sheet, max_chars=max_chars)


def cmd_replace(
    file: str,
    target: str,
    replacement: str,
    output: str | None = None,
    in_place: bool = False,
    regex: bool = False,
    case_sensitive: bool = True,
    dry_run: bool = False,
    sheet: str | None = None,
) -> str:
    p = Path(file)
    k = detect_kind(p)
    if k == "pdf":
        raise DocToolError("Text replacement in PDF is not supported. Edit the source document instead.")
    pat = build_pattern(target, regex=regex, case_sensitive=case_sensitive)
    repl_fn = (lambda m: m.expand(replacement)) if regex else (lambda _m: replacement)
    out_path = resolve_output(p, output, in_place)
    apply = not dry_run
    if k == "docx":
        total, notes = docx_replace(p, pat, repl_fn, out_path, apply)
    elif k == "pptx":
        total, notes = pptx_replace(p, pat, repl_fn, out_path, apply)
    else:
        total, notes = xlsx_replace(p, pat, replacement if regex else (lambda _m: replacement), out_path, apply, sheet=sheet)
    if not total:
        return f"No matches for '{target}' in {p.name}; nothing written."
    mode = "Dry run" if dry_run else f"Saved to {out_path}"
    return f"{mode}: {total} replacement(s) ({', '.join(notes)})"


def cmd_images(file: str, output_dir: str | None = None) -> str:
    p = Path(file)
    k = detect_kind(p)
    base = Path(output_dir) if output_dir else ((globals()["output_dir"]() or p.parent) / f"{p.stem}_images")
    saved = {"docx": docx_images, "pdf": pdf_images, "pptx": pptx_images, "xlsx": xlsx_images}[k](p, base)
    if not saved:
        return f"No embedded images found in {p.name}."
    return f"Extracted {len(saved)} image(s) to {base}:\n" + "\n".join(f"  - {s.name}" for s in saved[:50])


def cmd_render(file: str, range_spec: str | None = "1", dpi: int = 150, output_dir: str | None = None) -> str:
    p = Path(file)
    if detect_kind(p) != "pdf":
        raise DocToolError("`render` is only supported for PDF files.")
    base = Path(output_dir) if output_dir else ((globals()["output_dir"]() or p.parent) / f"{p.stem}_pages")
    saved = pdf_render(p, parse_range(range_spec), dpi=dpi, dest=base)
    if not saved:
        return "No pages rendered for the given range."
    return f"Rendered {len(saved)} page(s) at {dpi} DPI to {base}:\n" + "\n".join(f"  - {s}" for s in saved)


def cmd_convert(
    file: str,
    to_format: str | None = None,
    output: str | None = None,
    extra_args: list[str] | None = None,
) -> str:
    src = Path(file)
    if not src.exists():
        raise DocToolError(f"File not found: {src}")
    if output and not to_format:
        to_format = Path(output).suffix.lstrip(".").lower()
    if not to_format:
        to_format = "docx" if src.suffix.lower() == ".md" else "md"
    to_fmt = to_format.lstrip(".").lower()
    out_path = resolve_output(src, output, in_place=False, new_suffix=f".{to_fmt}")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    ext = src.suffix.lower()
    if to_fmt in ("md", "markdown") and ext in (".pdf", ".pptx", ".pptm", ".xlsx", ".xlsm"):
        text = cmd_read(str(src), max_chars=0)
        out_path.write_text(text, encoding="utf-8")
        return f"Exported {src.name} -> {out_path} ({len(text)} chars, built-in extractor)"
    pandoc = find_pandoc()
    if not pandoc:
        if to_fmt in ("md", "markdown") and ext in (".docx", ".docm"):
            text = cmd_read(str(src), max_chars=0)
            out_path.write_text(text, encoding="utf-8")
            return f"Exported {src.name} -> {out_path} ({len(text)} chars, built-in fallback; pandoc not found)"
        raise DocToolError("Pandoc executable not found. Install via `winget install JohnMacFarlane.Pandoc`.")
    cmd = [pandoc, str(src), "-o", str(out_path)] + (extra_args or [])
    res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if res.returncode != 0:
        raise DocToolError(f"Pandoc failed (code {res.returncode}): {res.stderr.strip()}")
    return f"Converted {src.name} -> {out_path} via Pandoc"



# --------------------------------------------------------------------------- #
# CLI entry point
# --------------------------------------------------------------------------- #

def build_cli() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="doc-tool", description="Unified Office/PDF document CLI for Vault.")
    sub = p.add_subparsers(dest="cmd", required=True)

    s_info = sub.add_parser("info", help="Document overview and metadata")
    s_info.add_argument("file")

    s_out = sub.add_parser("outline", help="Heading/slide/sheet outline")
    s_out.add_argument("file")

    s_read = sub.add_parser("read", help="Read text (full or range)")
    s_read.add_argument("file")
    s_read.add_argument("--range", "--page", dest="range_spec", default=None)
    s_read.add_argument("--sheet", default=None)
    s_read.add_argument("--max-chars", type=int, default=DEFAULT_MAX_CHARS)
    s_read.add_argument("--no-tables", action="store_true")
    s_read.add_argument("--no-notes", action="store_true")

    s_search = sub.add_parser("search", help="Search text or regex")
    s_search.add_argument("file")
    s_search.add_argument("query")
    s_search.add_argument("--regex", action="store_true")
    s_search.add_argument("--case-sensitive", action="store_true")
    s_search.add_argument("--limit", type=int, default=DEFAULT_SEARCH_LIMIT)
    s_search.add_argument("--sheet", default=None)

    s_tab = sub.add_parser("tables", help="Extract tables as Markdown")
    s_tab.add_argument("file")
    s_tab.add_argument("--range", dest="range_spec", default=None)
    s_tab.add_argument("--sheet", default=None)
    s_tab.add_argument("--max-chars", type=int, default=DEFAULT_MAX_CHARS)

    for name in ("replace", "patch"):
        s_rep = sub.add_parser(name, help="Formatting-preserving replace (docx, pptx, xlsx)")
        s_rep.add_argument("file")
        s_rep.add_argument("pos_target", nargs="?", default=None)
        s_rep.add_argument("pos_replacement", nargs="?", default=None)
        s_rep.add_argument("--target", dest="opt_target", default=None)
        s_rep.add_argument("--replacement", dest="opt_replacement", default=None)
        s_rep.add_argument("-o", "--output", default=None)
        s_rep.add_argument("--in-place", action="store_true")
        s_rep.add_argument("--regex", action="store_true")
        s_rep.add_argument("--ignore-case", action="store_true")
        s_rep.add_argument("--dry-run", action="store_true")
        s_rep.add_argument("--sheet", default=None)

    for name in ("images", "dump-images"):
        s_img = sub.add_parser(name, help="Extract embedded images")
        s_img.add_argument("file")
        s_img.add_argument("-o", "--output", dest="output_dir", default=None)

    s_ren = sub.add_parser("render", help="Render PDF pages to PNG")
    s_ren.add_argument("file")
    s_ren.add_argument("--range", "--page", dest="range_spec", default="1")
    s_ren.add_argument("--dpi", type=int, default=150)
    s_ren.add_argument("-o", "--output", dest="output_dir", default=None)

    s_conv = sub.add_parser("convert", help="Convert document format via Pandoc or built-in extractor")
    s_conv.add_argument("file")
    s_conv.add_argument("--to", dest="to_format", default=None)
    s_conv.add_argument("-o", "--output", default=None)
    s_conv.add_argument("extra_args", nargs=argparse.REMAINDER)

    return p


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8")
    args = build_cli().parse_args(argv)
    try:
        if args.cmd == "info":
            out = cmd_info(args.file)
        elif args.cmd == "outline":
            out = cmd_outline(args.file)
        elif args.cmd == "read":
            out = cmd_read(args.file, args.range_spec, args.sheet, args.max_chars, not args.no_tables, not args.no_notes)
        elif args.cmd == "search":
            out = cmd_search(args.file, args.query, args.regex, args.case_sensitive, args.limit, args.sheet)
        elif args.cmd == "tables":
            out = cmd_tables(args.file, args.range_spec, args.sheet, args.max_chars)
        elif args.cmd in ("replace", "patch"):
            tgt = args.opt_target if args.opt_target is not None else args.pos_target
            rep = args.opt_replacement if args.opt_replacement is not None else args.pos_replacement
            if tgt is None or rep is None:
                raise DocToolError("Specify <target> <replacement> or --target ... --replacement ...")
            out = cmd_replace(args.file, tgt, rep, args.output, args.in_place, args.regex, not args.ignore_case, args.dry_run, args.sheet)
        elif args.cmd in ("images", "dump-images"):
            out = cmd_images(args.file, args.output_dir)
        elif args.cmd == "render":
            out = cmd_render(args.file, args.range_spec, args.dpi, args.output_dir)
        elif args.cmd == "convert":
            extra = [a for a in (args.extra_args or []) if a != "--"]
            out = cmd_convert(args.file, args.to_format, args.output, extra)
        else:
            raise DocToolError(f"Unknown command: {args.cmd}")
        print(out)
        return 0
    except DocToolError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
