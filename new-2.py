"""
appendix3_combined_pdf.py

Reads 3A_all_topics_dilip_plan.xlsx (sheet 'All Topics'),
resolves Excel hyperlinks, visits every blog link, extracts
date + post content (text, REAL tables, IMAGES), filters out
Hindi (Devanagari) text to keep English-only, and produces
ONE combined PDF with:

  * Cover page
  * Clickable Table of Contents (classification + post -> page no.)
  * Section divider page per Classification
  * Every post: title, date, clickable link, body, tables, images
  * Running header (classification name) + footer page numbers
  * PDF bookmarks (sidebar outline) for navigation
"""

import os
import re
import io
import time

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
INCLUDE_OUT_OF_TOPIC = False
REQUEST_DELAY = 1.0
TIMEOUT = 30
MAX_IMAGE_WIDTH = 165 * mm   # fit inside 15mm margins
MAX_IMAGE_HEIGHT = 120 * mm  # keep images reasonable
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/122.0 Safari/537.36"
    ),
    "Referer": "https://www.appendix3exam.com/",
}
# ----------------------------------------


# ---------- 1. Excel loader (hyperlinks) ----------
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


# ---------- 2. Hindi filter ----------
# Devanagari Unicode block: U+0900 – U+097F
DEVANAGARI_RE = re.compile(r'[\u0900-\u097F]+')
# Also catch Hindi punctuation/digits and common Hindi markers
HINDI_MARKERS_RE = re.compile(r'[\u0966-\u096F]')  # Devanagari digits


def contains_hindi(text):
    """True if the text contains any Devanagari character."""
    if not text:
        return False
    return bool(DEVANAGARI_RE.search(text))


def has_meaningful_english(text):
    """True if the text has at least one Latin letter (a-zA-Z)."""
    if not text:
        return False
    return bool(re.search(r'[A-Za-z]', text))


def filter_hindi(text):
    """
    Remove Hindi fragments from a bilingual string.
    Strategy:
      * If the whole string is Hindi → return ''
      * If mixed (e.g. 'Rounding Off / राउंडिंग ऑफ') → keep English parts
      * Strip Devanagari runs and surrounding separators
    """
    if not text:
        return ""
    if not contains_hindi(text):
        return text

    # Remove Devanagari sequences along with adjacent separators
    # e.g. ' / राउंडिंग ऑफ'  → ''
    cleaned = re.sub(
        r'\s*[/|\-–—:,]\s*[\u0900-\u097F][\u0900-\u097F\s,\.\-–—/]*',
        '',
        text)
    # Remove any leftover Devanagari runs
    cleaned = DEVANAGARI_RE.sub('', cleaned)
    # Clean up stray separators / whitespace
    cleaned = re.sub(r'\s{2,}', ' ', cleaned)
    cleaned = re.sub(r'^[\s/,;:\-–—]+|[\s/,;:\-–—]+$', '', cleaned)
    cleaned = cleaned.strip()
    return cleaned


# ---------- 3. Styles ----------
styles = getSampleStyleSheet()

title_style = ParagraphStyle(
    "PostTitle", parent=styles["Heading2"],
    fontSize=12.5, leading=15, spaceBefore=8, spaceAfter=4,
    textColor=colors.HexColor("#1F3864"), alignment=TA_LEFT,
)
meta_style = ParagraphStyle(
    "PostMeta", parent=styles["Normal"],
    fontSize=8, leading=10, textColor=colors.HexColor("#555555"),
    spaceAfter=6,
)
body_style = ParagraphStyle(
    "PostBody", parent=styles["Normal"],
    fontSize=9, leading=12, spaceAfter=2,
)
divider_style = ParagraphStyle(
    "DividerTitle", parent=styles["Heading1"],
    fontSize=26, leading=32, alignment=TA_CENTER,
    textColor=colors.white,
)
divider_sub = ParagraphStyle(
    "DividerSub", parent=styles["Normal"],
    fontSize=12, leading=16, alignment=TA_CENTER,
    textColor=colors.HexColor("#DDDDDD"),
)
cell_style = ParagraphStyle(
    "Cell", parent=styles["Normal"],
    fontSize=7.5, leading=9.5,
)
cell_header_style = ParagraphStyle(
    "CellHeader", parent=styles["Normal"],
    fontSize=7.5, leading=9.5, textColor=colors.white,
    fontName="Helvetica-Bold",
)
img_caption_style = ParagraphStyle(
    "ImgCaption", parent=styles["Normal"],
    fontSize=7, leading=9, textColor=colors.HexColor("#666666"),
    alignment=TA_CENTER, spaceBefore=2, spaceAfter=6,
)


def safe(text):
    return (str(text)
            .replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;"))


# ---------- 4. Image download + scaling ----------
def fetch_image_flowable(img_tag, base_url, page_width):
    """
    Download an <img> and return a flowable (Image + optional caption),
    or a placeholder Paragraph on failure.
    """
    src = img_tag.get("src") or img_tag.get("data-src") or img_tag.get("data-original")
    if not src:
        return None
    # Resolve relative URLs
    if src.startswith("//"):
        src = "https:" + src
    elif src.startswith("/"):
        from urllib.parse import urljoin
        src = urljoin(base_url, src)

    # Skip tiny tracking pixels / common noise
    if any(x in src.lower() for x in (
        "feeds.feedburner", "blogger.googleusercontent.com/img/",
        "s.w.org", "pixel", "analytics",
    )):
        return None

    try:
        r = requests.get(src, headers=HEADERS, timeout=TIMEOUT)
        r.raise_for_status()
        data = r.content
    except Exception as e:
        return [Paragraph(f"[Image failed: {safe(src)} — {safe(e)}]",
                          img_caption_style)]

    # Load into reportlab ImageReader to get natural size
    try:
        reader = ImageReader(io.BytesIO(data))
        iw, ih = reader.getSize()
    except Exception:
        return [Paragraph(f"[Image unreadable: {safe(src)}]",
                          img_caption_style)]

    # Scale to fit
    scale = min(page_width / iw, MAX_IMAGE_HEIGHT / ih, 1.0)
    w, h = iw * scale, ih * scale

    try:
        img = Image(io.BytesIO(data), width=w, height=h)
    except Exception as e:
        return [Paragraph(f"[Image load error: {safe(e)}]",
                          img_caption_style)]

    flows = [Spacer(1, 3), img]
    # Optional alt text
    alt = img_tag.get("alt")
    if alt and alt.strip():
        alt_clean = filter_hindi(alt.strip())
        if alt_clean and has_meaningful_english(alt_clean):
            flows.append(Paragraph(safe(alt_clean), img_caption_style))
    flows.append(Spacer(1, 5))
    return flows


# ---------- 5. HTML -> flowables ----------
def html_to_flowables(container, page_width, base_url):
    flowables = []

    def add_para(text):
        text = filter_hindi(text).strip()
        if text and has_meaningful_english(text):
            flowables.append(Paragraph(safe(text), body_style))

    def walk(node):
        for child in node.children:
            if isinstance(child, NavigableString):
                txt = str(child)
                add_para(txt)
                continue

            if not isinstance(child, Tag):
                continue

            name = child.name.lower()

            if name == "table":
                tbl = build_table(child, page_width)
                if tbl is not None:
                    flowables.append(Spacer(1, 3))
                    flowables.append(tbl)
                    flowables.append(Spacer(1, 5))

            elif name == "img":
                flows = fetch_image_flowable(child, base_url, page_width)
                if flows:
                    if isinstance(flows, list):
                        flowables.extend(flows)
                    else:
                        flowables.append(flows)

            elif name == "br":
                flowables.append(Spacer(1, 3))

            elif name in ("p", "li", "h1", "h2", "h3", "h4", "h5", "h6",
                          "blockquote"):
                txt = child.get_text(" ", strip=True)
                add_para(txt)

            elif name in ("ul", "ol", "div", "section", "article", "span"):
                walk(child)

            elif name == "pre":
                txt = filter_hindi(child.get_text())
                if txt.strip():
                    flowables.append(Paragraph(
                        "<font name='Courier' size='7.5'>"
                        + safe(txt).replace("\n", "<br/>")
                        + "</font>", body_style))

            else:
                walk(child)

    walk(container)
    return flowables


def build_table(table_tag, page_width):
    rows = []
    for tr in table_tag.find_all("tr"):
        cells = tr.find_all(["th", "td"])
        row = []
        for c in cells:
            # Extract text, then filter Hindi
            txt = c.get_text(" ", strip=True)
            txt_clean = filter_hindi(txt)
            # If cell was Hindi-only → blank cell (keep table structure)
            if txt and not txt_clean:
                txt_clean = ""
            # Also grab any images inside cells and append "[image]" marker
            for imgtag in c.find_all("img"):
                src = imgtag.get("src", "")
                if src:
                    txt_clean += f" [image: {src}]"
            row.append(Paragraph(safe(txt_clean) if txt_clean else "",
                                 cell_style))
        if row:
            rows.append(row)

    if not rows:
        return None

    ncols = max(len(r) for r in rows)
    for r in rows:
        while len(r) < ncols:
            r.append(Paragraph("", cell_style))

    col_w = page_width / ncols
    tbl = Table(rows, colWidths=[col_w] * ncols, repeatRows=1)

    style = [
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#999999")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]

    first_tr = table_tag.find("tr")
    first_row_th = first_tr.find_all("th") if first_tr else []
    if first_row_th:
        style.append(("BACKGROUND", (0, 0), (-1, 0),
                      colors.HexColor("#1F3864")))
        style.append(("TEXTCOLOR", (0, 0), (-1, 0), colors.white))
        rows[0] = [Paragraph(
            safe(filter_hindi(c.get_text(" ", strip=True))),
            cell_header_style) for c in first_row_th]

    style.append(("ROWBACKGROUNDS", (0, 1 if first_row_th else 0),
                  (-1, -1), [colors.white, colors.HexColor("#F2F2F2")]))
    tbl.setStyle(TableStyle(style))
    return tbl


# ---------- 6. Fetch & parse ----------
def fetch_post(url, page_width):
    try:
        r = requests.get(url, headers=HEADERS, timeout=TIMEOUT)
        r.raise_for_status()
    except Exception as e:
        return {"date": "",
                "flowables": [Paragraph(f"[FETCH ERROR] {safe(e)}",
                                        body_style)]}

    soup = BeautifulSoup(r.text, "lxml")

    # Date
    date_str = ""
    dt = soup.find(class_="date-header")
    if dt:
        date_str = dt.get_text(" ", strip=True)
    else:
        meta = soup.find("meta", attrs={"property": "article:published_time"})
        if meta and meta.get("content"):
            date_str = meta["content"][:10]

    # Post body
    body = (soup.find(class_="post-body")
            or soup.find("div", class_="entry-content"))
    if not body:
        return {"date": date_str,
                "flowables": [Paragraph("[NO POST BODY FOUND]", body_style)]}

    for bad in body.find_all(["script", "style"]):
        bad.decompose()

    flowables = html_to_flowables(body, page_width, base_url=url)
    return {"date": date_str, "flowables": flowables}


# ---------- 7. Combined document ----------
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


# ---------- 8. Main ----------
def main():
    df = load_excel_with_hyperlinks(EXCEL_FILE, SHEET_NAME, "Link")

    COL_CLASS = "Classification"
    COL_TITLE = "Topic name (post title)"
    COL_LINK  = "Link"

    df = df[df[COL_LINK].astype(str).str.startswith("http")].copy()

    if not INCLUDE_OUT_OF_TOPIC:
        df = df[df[COL_CLASS].str.strip().str.lower() != "out of topic"]

    groups = {}
    for _, row in df.iterrows():
        cls = str(row[COL_CLASS]).strip() or "Unclassified"
        groups.setdefault(cls, []).append(row)

    print(f"[INFO] Classifications: {list(groups.keys())}")
    print(f"[INFO] Total posts    : {len(df)}")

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
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#1F3864")),
        ]))
        story.append(Spacer(1, 30 * mm))
        story.append(band)
        story.append(Spacer(1, -60 * mm))
        story.append(Paragraph(safe(cls), divider_style))
        story.append(Spacer(1, 4))
        story.append(Paragraph(f"{len(rows)} posts", divider_sub))
        story.append(Spacer(1, 60 * mm))
        story.append(PageBreak())

        for i, row in enumerate(rows, 1):
            url = str(row[COL_LINK]).strip()
            title = str(row[COL_TITLE]).strip()
            print(f"[{cls}] {i}/{len(rows)}  {title}")

            data = fetch_post(url, page_w)

            post_head = [
                Paragraph(f"{i}. {safe(title)}", title_style),
                Paragraph(
                    f"<b>Date:</b> {safe(data['date']) or 'N/A'} &nbsp;&nbsp;"
                    f"<b>Link:</b> <link href='{safe(url)}' "
                    f"color='#1F3864'>{safe(url)}</link>",
                    meta_style),
            ]

            story.append(KeepTogether(post_head))
            story.extend(data["flowables"])
            story.append(Spacer(1, 8))
            story.append(CondPageBreak(30 * mm))

            time.sleep(REQUEST_DELAY)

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