"""
appendix3_combined_pdf.py — COMPLETE

* Reads 3A_all_topics_dilip_plan.xlsx (sheet 'All Topics')
* Resolves Excel cell hyperlinks
* Caches every parsed post (text + tables + images) to cache/posts.json
* On each run: ONLY fetches posts whose URL is not yet in the cache
* Rebuilds the combined PDF from cache + new posts (no re-fetch of old)
* Splits overly-tall table rows so ReportLab can paginate them
* Falls back to paragraph rendering if a row is still too tall
* Extracts images (Blogspot-hosted, lazy-loaded, <noscript>, lightbox)
* Filters out Hindi (Devanagari) text, keeps English
"""

import os
import re
import io
import json
import time
import hashlib
from urllib.parse import urljoin, urlparse

import pandas as pd
import openpyxl
import requests
from bs4 import BeautifulSoup, NavigableString, Tag

from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from reportlab.lib.utils import ImageReader
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, PageBreak,
    Table, TableStyle, KeepTogether, CondPageBreak, Image,
)
from reportlab.platypus.tableofcontents import TableOfContents

# ---------------- CONFIG ----------------
EXCEL_FILE = "3A_all_topics_dilip_plan.xlsx"
SHEET_NAME = "All Topics"
OUTPUT_PDF = "Appendix3Exam_All_Classifications.pdf"
CACHE_DIR = "cache"
CACHE_FILE = os.path.join(CACHE_DIR, "posts.json")
IMAGE_DIR = os.path.join(CACHE_DIR, "images")

INCLUDE_OUT_OF_TOPIC = False
REQUEST_DELAY = 1.0
TIMEOUT = 30
MAX_IMAGE_WIDTH = 165 * mm
MAX_IMAGE_HEIGHT = 120 * mm

# Table-splitting threshold
MAX_ROW_HEIGHT_PT = 400

# Force-refresh these URLs (ignore cache, re-fetch)
FORCE_REFRESH = {
    # Uncomment if a post was edited and you want the PDF to pick it up:
    # "https://www.appendix3exam.com/2026/12/laptop-for-gazetted-officers-for.html",
    # "https://www.appendix3exam.com/2026/12/rounding-off-vs-rounding-up-differences.html",
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/122.0 Safari/537.36"
    ),
    "Referer": "https://www.appendix3exam.com/",
}

# Genuine tracking / noise hosts (NOT blogspot image hosts)
SKIP_HOSTS = (
    "feeds.feedburner.com",
    "s.w.org",
    "stats.wordpress.com",
    "google-analytics.com",
    "googletagmanager.com",
    "doubleclick.net",
)
# ----------------------------------------

os.makedirs(CACHE_DIR, exist_ok=True)
os.makedirs(IMAGE_DIR, exist_ok=True)


# ============================================================
# 1. Cache helpers
# ============================================================
def load_cache():
    if not os.path.exists(CACHE_FILE):
        return {}
    try:
        with open(CACHE_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        print(f"[WARN] Cache corrupt ({e}), starting fresh")
        return {}


def save_cache(cache):
    tmp = CACHE_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=1)
    os.replace(tmp, CACHE_FILE)


# ============================================================
# 2. Excel loader (hyperlinks)
# ============================================================
def load_excel_with_hyperlinks(path, sheet_name, link_col_header="Link"):
    df = pd.read_excel(path, sheet_name=sheet_name)
    df.columns = [str(c).strip() for c in df.columns]

    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet_name]

    header_row = 1
    link_col_idx = None
    for cell in ws[header_row]:
        if cell.value and str(cell.value).strip() == link_col_header:
            link_col_idx = cell.column
            break
    if link_col_idx is None:
        wb.close()
        raise ValueError(
            f"Column '{link_col_header}' not found in sheet '{sheet_name}'")

    url_by_row = {}
    for row in range(header_row + 1, ws.max_row + 1):
        cell = ws.cell(row=row, column=link_col_idx)
        hl = cell.hyperlink
        if hl is not None and hl.target:
            url_by_row[row] = hl.target
        elif isinstance(cell.value, str) and cell.value.startswith("http"):
            url_by_row[row] = cell.value.strip()
        else:
            url_by_row[row] = None

    df["_excel_row"] = df.index + header_row + 1
    df["_hyperlink"] = df["_excel_row"].map(url_by_row)
    df["_link_text"] = df[link_col_header]
    df[link_col_header] = df["_hyperlink"].fillna(df["_link_text"])

    wb.close()
    return df


# ============================================================
# 3. Hindi filter
# ============================================================
DEVANAGARI_RE = re.compile(r'[\u0900-\u097F]+')


def contains_hindi(text):
    return bool(text) and bool(DEVANAGARI_RE.search(text))


def has_meaningful_english(text):
    return bool(text) and bool(re.search(r'[A-Za-z]', text))


def filter_hindi(text):
    if not text or not contains_hindi(text):
        return text or ""
    cleaned = re.sub(
        r'\s*[/|\-–—:,]\s*[\u0900-\u097F][\u0900-\u097F\s,\.\-–—/]*',
        '', text)
    cleaned = DEVANAGARI_RE.sub('', cleaned)
    cleaned = re.sub(r'\s{2,}', ' ', cleaned)
    cleaned = re.sub(r'^[\s/,;:\-–—]+|[\s/,;:\-–—]+$', '', cleaned)
    return cleaned.strip()


# ============================================================
# 4. Content extraction
# ============================================================
def fetch_image(img_tag, base_url):
    """
    Download an image and store to cache/images/<hash>.<ext>.
    Returns dict {path, w, h, alt, src} or {"error": src} or None.
    """
    # --- 1) Pick the best source URL (lazy-load aware) ---
    src = None
    for attr in ("src", "data-src", "data-original",
                 "data-lazy-src", "data-url"):
        v = img_tag.get(attr)
        if v and not str(v).startswith("data:"):
            src = v
            break
    if not src:
        return None

    # --- 2) Lightbox: if wrapped in <a href="...">, prefer the href ---
    parent_a = img_tag.find_parent("a")
    if parent_a:
        href = parent_a.get("href") or ""
        if href and href != src:
            low_href = href.lower()
            if any(ext in low_href for ext in
                   (".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp")):
                src = href

    # --- 3) Resolve relative / protocol-relative URLs ---
    if src.startswith("//"):
        src = "https:" + src
    elif src.startswith("/") or not src.startswith("http"):
        src = urljoin(base_url, src)

    low = src.lower()

    # --- 4) Skip ONLY genuine tracking pixels ---
    if any(h in low for h in SKIP_HOSTS):
        return None
    try:
        w_attr = int(img_tag.get("width") or 0)
        h_attr = int(img_tag.get("height") or 0)
        if w_attr and h_attr and w_attr <= 2 and h_attr <= 2:
            return None
    except Exception:
        pass

    # --- 5) Download ---
    try:
        r = requests.get(src, headers=HEADERS, timeout=TIMEOUT)
        r.raise_for_status()
        data = r.content
    except Exception:
        return {"error": src}

    # --- 6) Verify readable + get size ---
    try:
        iw, ih = ImageReader(io.BytesIO(data)).getSize()
    except Exception:
        return {"error": src}

    # Reject 1x1 / tiny images that slipped through
    if iw <= 2 and ih <= 2:
        return None

    # --- 7) Extension from Content-Type (Blogspot URLs often have none) ---
    ctype = (r.headers.get("Content-Type") or "").lower()
    ext_map = {
        "image/png": ".png",
        "image/jpeg": ".jpg",
        "image/jpg": ".jpg",
        "image/gif": ".gif",
        "image/webp": ".webp",
        "image/bmp": ".bmp",
    }
    ext = ext_map.get(ctype.split(";")[0].strip(), "")
    if not ext:
        path_part = urlparse(src).path.lower()
        for e in (".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp"):
            if path_part.endswith(e):
                ext = e
                break
    if not ext:
        ext = ".img"

    # --- 8) Save to disk ---
    fname = hashlib.md5(src.encode()).hexdigest()[:20] + ext
    path = os.path.join(IMAGE_DIR, fname)
    if not os.path.exists(path):
        with open(path, "wb") as f:
            f.write(data)

    alt = img_tag.get("alt") or ""
    alt = filter_hindi(alt).strip()
    return {"path": path, "w": iw, "h": ih, "alt": alt, "src": src}


def extract_blocks(container, base_url):
    """
    Walk the post body and return a list of serialisable blocks.
    Deduplicates images by source URL (Blogspot duplicates via
    <noscript> + lazy <img>).
    """
    blocks = []
    seen_image_srcs = set()

    def add_text(txt):
        t = filter_hindi(txt).strip()
        if t and has_meaningful_english(t):
            blocks.append({"type": "para", "text": t})

    def add_image(img_tag):
        img = fetch_image(img_tag, base_url)
        if not img:
            return
        if "error" in img:
            blocks.append({"type": "image_error", "src": img["error"]})
            return
        src_key = img.get("src", "")
        if src_key in seen_image_srcs:
            return
        seen_image_srcs.add(src_key)
        blocks.append({"type": "image", **{
            k: img[k] for k in ("path", "w", "h", "alt")
        }})

    def walk(node):
        for child in node.children:
            if isinstance(child, NavigableString):
                add_text(str(child))
                continue
            if not isinstance(child, Tag):
                continue

            name = child.name.lower()

            if name == "table":
                blocks.append(extract_table(child))
            elif name == "img":
                add_image(child)
            elif name == "noscript":
                # BeautifulSoup stores <noscript> content as text;
                # re-parse so inner <img> tags are discovered.
                inner_html = child.decode_contents() or str(child)
                if inner_html.strip():
                    inner_soup = BeautifulSoup(inner_html, "lxml")
                    walk(inner_soup)
            elif name == "br":
                blocks.append({"type": "spacer"})
            elif name in ("p", "li", "h1", "h2", "h3", "h4", "h5", "h6",
                          "blockquote"):
                add_text(child.get_text(" ", strip=True))
            elif name in ("ul", "ol", "div", "section", "article", "span"):
                walk(child)
            elif name == "pre":
                t = filter_hindi(child.get_text())
                if t.strip():
                    blocks.append({"type": "para", "text": t,
                                   "mono": True})
            else:
                walk(child)

    walk(container)
    return blocks


def extract_table(table_tag):
    rows = []
    first_tr = table_tag.find("tr")
    header_flag = bool(first_tr and first_tr.find_all("th"))

    for tr in table_tag.find_all("tr"):
        row = []
        for c in tr.find_all(["th", "td"]):
            txt = filter_hindi(c.get_text(" ", strip=True))
            for imgtag in c.find_all("img"):
                src = imgtag.get("src", "")
                if src:
                    txt += f" [image: {src}]"
            row.append(txt)
        if row:
            rows.append(row)

    if rows:
        ncols = max(len(r) for r in rows)
        for r in rows:
            while len(r) < ncols:
                r.append("")
    return {"type": "table", "rows": rows, "header": header_flag}


def parse_post(url):
    try:
        r = requests.get(url, headers=HEADERS, timeout=TIMEOUT)
        r.raise_for_status()
    except Exception as e:
        return {"date": "", "fetched_at": time.time(),
                "blocks": [{"type": "para",
                            "text": f"[FETCH ERROR] {e}"}]}

    soup = BeautifulSoup(r.text, "lxml")

    date_str = ""
    dt = soup.find(class_="date-header")
    if dt:
        date_str = dt.get_text(" ", strip=True)
    else:
        meta = soup.find("meta", attrs={"property": "article:published_time"})
        if meta and meta.get("content"):
            date_str = meta["content"][:10]

    body = (soup.find(class_="post-body")
            or soup.find("div", class_="entry-content"))
    if not body:
        return {"date": date_str, "fetched_at": time.time(),
                "blocks": [{"type": "para",
                            "text": "[NO POST BODY FOUND]"}]}

    for bad in body.find_all(["script", "style"]):
        bad.decompose()

    blocks = extract_blocks(body, base_url=url)
    return {"date": date_str, "blocks": blocks, "fetched_at": time.time()}


# ============================================================
# 5. Styles
# ============================================================
styles = getSampleStyleSheet()

title_style = ParagraphStyle(
    "PostTitle", parent=styles["Heading2"],
    fontSize=12.5, leading=15, spaceBefore=8, spaceAfter=4,
    textColor=colors.HexColor("#1F3864"), alignment=TA_LEFT)
meta_style = ParagraphStyle(
    "PostMeta", parent=styles["Normal"],
    fontSize=8, leading=10, textColor=colors.HexColor("#555555"),
    spaceAfter=6)
body_style = ParagraphStyle(
    "PostBody", parent=styles["Normal"],
    fontSize=9, leading=12, spaceAfter=2)
divider_style = ParagraphStyle(
    "DividerTitle", parent=styles["Heading1"],
    fontSize=26, leading=32, alignment=TA_CENTER,
    textColor=colors.white)
divider_sub = ParagraphStyle(
    "DividerSub", parent=styles["Normal"],
    fontSize=12, leading=16, alignment=TA_CENTER,
    textColor=colors.HexColor("#DDDDDD"))
cell_style = ParagraphStyle(
    "Cell", parent=styles["Normal"], fontSize=7.5, leading=9.5)
cell_header_style = ParagraphStyle(
    "CellHeader", parent=styles["Normal"], fontSize=7.5, leading=9.5,
    textColor=colors.white, fontName="Helvetica-Bold")
img_caption_style = ParagraphStyle(
    "ImgCaption", parent=styles["Normal"], fontSize=7, leading=9,
    textColor=colors.HexColor("#666666"),
    alignment=TA_CENTER, spaceBefore=2, spaceAfter=6)


def safe(text):
    return (str(text).replace("&", "&amp;")
            .replace("<", "&lt;").replace(">", "&gt;"))


# ============================================================
# 6. Table-splitting helpers
# ============================================================
def _paragraph_height_estimate(text, style=cell_style):
    if not text:
        return 0
    approx_chars_per_line = max(10, int(80 / (style.fontSize * 0.5)))
    lines = max(1, (len(text) // approx_chars_per_line) + 1)
    return lines * style.leading * 1.05


def _split_long_row(rows, header_row, max_height=MAX_ROW_HEIGHT_PT):
    new_rows = []
    for ri, row in enumerate(rows):
        est = max((_paragraph_height_estimate(c) for c in row), default=0)
        if est <= max_height or not row:
            new_rows.append(row)
            continue

        split_cells = []
        for cell in row:
            parts = [p.strip()
                     for p in re.split(r'\n\s*\n|\r\n\r\n', cell)
                     if p.strip()]
            if len(parts) <= 1:
                parts = re.split(r'(?=\s\d{1,2}\.\s)', cell)
                parts = [p.strip() for p in parts if p.strip()]
            split_cells.append(parts or [""])

        n_sub = max(len(parts) for parts in split_cells)
        for sub_i in range(n_sub):
            sub_row = []
            for parts in split_cells:
                sub_row.append(parts[sub_i] if sub_i < len(parts) else "")
            new_rows.append(sub_row)
    return new_rows


def _render_table_as_paragraphs(rows, header_row):
    flows = []
    for ri, row in enumerate(rows):
        if ri == 0 and header_row:
            flows.append(Paragraph(
                "<b>" + safe(" | ".join(row)) + "</b>", body_style))
            flows.append(Spacer(1, 2))
        else:
            for ci, cell in enumerate(row):
                if cell.strip():
                    flows.append(Paragraph(
                        f"<b>Col {ci+1}:</b> {safe(cell)}", body_style))
            flows.append(Spacer(1, 4))
    return flows


def _chunk_long_text(text, max_chars=2000):
    if len(text) <= max_chars:
        return [text]
    sentences = re.split(r'(?<=[.!?])\s+', text)
    chunks, cur = [], ""
    for s in sentences:
        if len(cur) + len(s) + 1 <= max_chars:
            cur = (cur + " " + s).strip()
        else:
            if cur:
                chunks.append(cur)
            cur = s
    if cur:
        chunks.append(cur)
    return chunks or [text]


# ============================================================
# 7. Blocks -> ReportLab flowables
# ============================================================
def blocks_to_flowables(blocks, page_w):
    flowables = []
    for b in blocks:
        t = b.get("type")

        if t == "para":
            txt = b.get("text", "")
            for chunk in _chunk_long_text(txt):
                if b.get("mono"):
                    flowables.append(Paragraph(
                        "<font name='Courier' size='7.5'>"
                        + safe(chunk).replace("\n", "<br/>") + "</font>",
                        body_style))
                else:
                    flowables.append(Paragraph(safe(chunk), body_style))

        elif t == "spacer":
            flowables.append(Spacer(1, 3))

        elif t == "table":
            rows = b.get("rows", [])
            if not rows:
                continue
            header_flag = b.get("header", False)

            rows_split = _split_long_row(rows, header_flag)

            still_too_tall = any(
                max((_paragraph_height_estimate(c) for c in row),
                    default=0) > MAX_ROW_HEIGHT_PT
                for row in rows_split
            )
            if still_too_tall:
                flowables.append(Spacer(1, 3))
                flowables.extend(_render_table_as_paragraphs(
                    rows_split, header_flag))
                flowables.append(Spacer(1, 5))
                continue

            ncols = max(len(r) for r in rows_split)
            data = []
            for ri, row in enumerate(rows_split):
                row_data = []
                for ci in range(ncols):
                    cell_txt = row[ci] if ci < len(row) else ""
                    st = (cell_header_style
                          if (ri == 0 and header_flag) else cell_style)
                    row_data.append(Paragraph(safe(cell_txt), st))
                data.append(row_data)

            col_w = page_w / ncols
            tbl = Table(data, colWidths=[col_w] * ncols, repeatRows=1)
            tstyle = [
                ("GRID", (0, 0), (-1, -1), 0.4,
                 colors.HexColor("#999999")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ("TOPPADDING", (0, 0), (-1, -1), 2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ]
            if header_flag:
                tstyle.append(("BACKGROUND", (0, 0), (-1, 0),
                               colors.HexColor("#1F3864")))
                tstyle.append(("TEXTCOLOR", (0, 0), (-1, 0),
                               colors.white))
            tstyle.append(("ROWBACKGROUNDS",
                           (0, 1 if header_flag else 0), (-1, -1),
                           [colors.white,
                            colors.HexColor("#F2F2F2")]))
            tbl.setStyle(TableStyle(tstyle))
            flowables.append(Spacer(1, 3))
            flowables.append(tbl)
            flowables.append(Spacer(1, 5))

        elif t == "image":
            path = b.get("path")
            if not path or not os.path.exists(path):
                flowables.append(Paragraph(
                    f"[Image missing: {safe(b.get('src', '?'))}]",
                    img_caption_style))
                continue
            try:
                with open(path, "rb") as f:
                    data = f.read()
                reader = ImageReader(io.BytesIO(data))
                iw, ih = reader.getSize()
                scale = min(page_w / iw, MAX_IMAGE_HEIGHT / ih, 1.0)
                img = Image(io.BytesIO(data),
                            width=iw * scale, height=ih * scale)
                flowables.append(Spacer(1, 3))
                flowables.append(img)
                if b.get("alt"):
                    flowables.append(Paragraph(
                        safe(b["alt"]), img_caption_style))
                flowables.append(Spacer(1, 5))
            except Exception as e:
                flowables.append(Paragraph(
                    f"[Image error: {safe(e)}]", img_caption_style))

        elif t == "image_error":
            flowables.append(Paragraph(
                f"[Image failed: {safe(b.get('src', '?'))}]",
                img_caption_style))

    return flowables


# ============================================================
# 8. Combined document
# ============================================================
class CombinedDoc(SimpleDocTemplate):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._current_class = ""

    def afterFlowable(self, flowable):
        if isinstance(flowable, Paragraph):
            sname = flowable.style.name
            if sname == "DividerTitle":
                text = flowable.getPlainText()
                key = f"cls-{text}"
                self.canv.bookmarkPage(key)
                self.canv.addOutlineEntry(text, key, level=0, closed=False)
                self.notify("TOCEntry", (0, text, self.page, key))
                self._current_class = text
            elif sname == "PostTitle":
                text = flowable.getPlainText()
                key = f"post-{self.page}-{abs(hash(text)) % 100000}"
                self.canv.bookmarkPage(key)
                self.canv.addOutlineEntry(text, key, level=1, closed=True)
                self.notify("TOCEntry", (1, text, self.page, key))

    def _header_footer(self, canv, doc):
        canv.saveState()
        canv.setFont("Helvetica", 8)
        canv.setFillColor(colors.HexColor("#555555"))
        canv.drawCentredString(A4[0] / 2, 10 * mm, f"Page {doc.page}")
        if self._current_class:
            canv.drawString(15 * mm, A4[1] - 12 * mm, self._current_class)
            canv.setStrokeColor(colors.HexColor("#CCCCCC"))
            canv.line(15 * mm, A4[1] - 13 * mm,
                      A4[0] - 15 * mm, A4[1] - 13 * mm)
        canv.restoreState()


def build_page_callback(doc):
    def on_page(canv, d):
        doc._header_footer(canv, d)
    return on_page


# ============================================================
# 9. Main (incremental)
# ============================================================
def main():
    df = load_excel_with_hyperlinks(EXCEL_FILE, SHEET_NAME, "Link")
    COL_CLASS = "Classification"
    COL_TITLE = "Topic name (post title)"
    COL_LINK  = "Link"

    df = df[df[COL_LINK].astype(str).str.startswith("http")].copy()
    if not INCLUDE_OUT_OF_TOPIC:
        df = df[df[COL_CLASS].str.strip().str.lower() != "out of topic"]

    print(f"[INFO] Excel rows with URLs: {len(df)}")

    cache = load_cache()
    print(f"[INFO] Cache entries      : {len(cache)}")

    if FORCE_REFRESH:
        print(f"[INFO] Force-refreshing {len(FORCE_REFRESH)} URL(s)")
        for u in FORCE_REFRESH:
            cache.pop(u, None)

    excel_urls = set(df[COL_LINK].astype(str).str.strip())
    new_urls = [u for u in excel_urls if u not in cache]

    print(f"[INFO] New URLs to fetch  : {len(new_urls)}")
    if new_urls:
        for i, u in enumerate(new_urls, 1):
            print(f"  [{i}/{len(new_urls)}] {u}")
            cache[u] = parse_post(u)
            save_cache(cache)
            time.sleep(REQUEST_DELAY)
    else:
        print("[INFO] No new URLs — rebuilding PDF from cache only")

    groups = {}
    for _, row in df.iterrows():
        cls = str(row[COL_CLASS]).strip() or "Unclassified"
        url = str(row[COL_LINK]).strip()
        if url not in cache:
            continue
        groups.setdefault(cls, []).append({
            "url": url,
            "title": str(row[COL_TITLE]).strip(),
            "post": cache[url],
        })

    page_w = A4[0] - 30 * mm
    story = []

    # Cover
    story.append(Spacer(1, 40 * mm))
    story.append(Paragraph(
        "Appendix3Exam Blog Posts",
        ParagraphStyle("Cover", parent=styles["Title"],
                       fontSize=24, alignment=TA_CENTER)))
    story.append(Spacer(1, 6))
    story.append(Paragraph(
        "Classification-wise Combined Compilation",
        ParagraphStyle("CoverSub", parent=styles["Normal"],
                       fontSize=13, alignment=TA_CENTER,
                       textColor=colors.HexColor("#555555"))))
    story.append(Spacer(1, 20))
    story.append(Paragraph(
        f"Generated on {pd.Timestamp.now():%d-%b-%Y}",
        ParagraphStyle("CoverMeta", parent=styles["Normal"],
                       fontSize=9, alignment=TA_CENTER,
                       textColor=colors.HexColor("#777777"))))
    story.append(PageBreak())

    # TOC
    toc = TableOfContents()
    toc.levelStyles = [
        ParagraphStyle("TOCLevel0", parent=styles["Normal"],
                       fontSize=11, leading=16,
                       fontName="Helvetica-Bold",
                       leftIndent=6, firstLineIndent=0, spaceBefore=4),
        ParagraphStyle("TOCLevel1", parent=styles["Normal"],
                       fontSize=8.5, leading=12,
                       leftIndent=20, firstLineIndent=0),
    ]
    toc.dotsMinLevel = 0
    story.append(Paragraph("Table of Contents",
                 ParagraphStyle("TOCTitle", parent=styles["Title"],
                                fontSize=20, alignment=TA_LEFT)))
    story.append(Spacer(1, 10))
    story.append(toc)

    # Sections
    for cls, rows in groups.items():
        story.append(PageBreak())
        band = Table([[""]], colWidths=[page_w], rowHeights=[70 * mm])
        band.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1),
             colors.HexColor("#1F3864"))]))
        story.append(Spacer(1, 30 * mm))
        story.append(band)
        story.append(Spacer(1, -60 * mm))
        story.append(Paragraph(safe(cls), divider_style))
        story.append(Spacer(1, 4))
        story.append(Paragraph(f"{len(rows)} posts", divider_sub))
        story.append(Spacer(1, 60 * mm))
        story.append(PageBreak())

        for i, item in enumerate(rows, 1):
            url = item["url"]
            title = item["title"]
            post = item["post"]

            post_head = [
                Paragraph(f"{i}. {safe(title)}", title_style),
                Paragraph(
                    f"<b>Date:</b> {safe(post.get('date', '')) or 'N/A'}"
                    f" &nbsp;&nbsp; <b>Link:</b> "
                    f"<link href='{safe(url)}' color='#1F3864'>"
                    f"{safe(url)}</link>",
                    meta_style),
            ]

            story.append(KeepTogether(post_head))
            story.extend(blocks_to_flowables(post.get("blocks", []),
                                             page_w))
            story.append(Spacer(1, 8))
            story.append(CondPageBreak(30 * mm))

    doc = CombinedDoc(
        OUTPUT_PDF, pagesize=A4,
        leftMargin=15 * mm, rightMargin=15 * mm,
        topMargin=18 * mm, bottomMargin=15 * mm,
        title="Appendix3Exam – Classification-wise Blog Compilation",
        author="Appendix3Exam",
    )
    cb = build_page_callback(doc)
    doc.multiBuild(story, onFirstPage=cb, onLaterPages=cb)
    print(f"\n[DONE] {OUTPUT_PDF}")


if __name__ == "__main__":
    main()