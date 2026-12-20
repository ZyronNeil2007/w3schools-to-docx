#!/usr/bin/env python3
"""
w3schools_to_docx.py
Scrape the text and images of a W3Schools tutorial page and save them as a Word document.

Install:
    pip install requests beautifulsoup4 python-docx pillow

Usage:
    python w3schools_to_docx.py https://www.w3schools.com/python/python_intro.asp
    python w3schools_to_docx.py URL1 URL2 URL3 -o my_notes.docx
    python w3schools_to_docx.py URL --no-images
"""

import argparse
import io
import re
import sys
import time
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup, NavigableString, Tag
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from PIL import Image

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
    )
}

# Page parts that are navigation/ads, not lesson content
SKIP_IDS = {
    "sidenav", "leftmenuinner", "right", "footer", "belowtopnav", "mypagediv",
    "top-nav-bar", "pagetop", "topnav", "nav_tutorials", "nav_references",
    "nav_exercises", "googleSearch", "tnb-google-search-input",
}
SKIP_CLASSES = {
    "w3-sidebar", "w3-bar", "ws-ad", "ad-wrapper", "nextprev", "w3-hide-small",
    "w3-bar-block", "tutintro_ad", "w3-clear", "footer", "w3-example-btn",
    "w3-btn", "w3-button", "ws-btn", "pagination",
}
MAX_IMG_WIDTH_IN = 6.0


# --------------------------------------------------------------------------
# Fetching
# --------------------------------------------------------------------------
def fetch_soup(url):
    resp = requests.get(url, headers=HEADERS, timeout=30)
    resp.raise_for_status()
    resp.encoding = resp.apparent_encoding or "utf-8"
    return BeautifulSoup(resp.text, "html.parser")


def fetch_image(url):
    """Download an image and return PNG bytes + (w, h) pixels, or None."""
    if url.lower().split("?")[0].endswith(".svg"):
        return None  # python-docx cannot embed SVG
    try:
        r = requests.get(url, headers=HEADERS, timeout=30)
        r.raise_for_status()
        img = Image.open(io.BytesIO(r.content))
        if img.mode not in ("RGB", "RGBA"):
            img = img.convert("RGBA")
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        buf.seek(0)
        return buf, img.size
    except Exception as exc:
        print(f"  ! could not load image {url}: {exc}", file=sys.stderr)
        return None


# --------------------------------------------------------------------------
# Word helpers
# --------------------------------------------------------------------------
def clean(text):
    return re.sub(r"\s+", " ", text).strip()


def shade_paragraph(paragraph, fill="F1F1F1"):
    pPr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    pPr.append(shd)


def add_code_block(doc, code):
    code = code.strip("\n")
    if not code.strip():
        return
    for line in code.split("\n"):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.left_indent = Inches(0.2)
        shade_paragraph(p)
        run = p.add_run(line if line else " ")
        run.font.name = "Consolas"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Consolas")
        run.font.size = Pt(9.5)
        run.font.color.rgb = RGBColor(0x1F, 0x1F, 0x1F)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_inline_runs(paragraph, node):
    """Add text from a node into a paragraph, keeping bold/italic/code."""
    for child in node.children:
        if isinstance(child, NavigableString):
            text = re.sub(r"\s+", " ", str(child))
            if text:
                paragraph.add_run(text)
        elif isinstance(child, Tag):
            if child.name == "img":
                continue
            if is_ad(child) or (child.name == "a" and (
                    "tryit" in (child.get("href") or "").lower()
                    or is_junk(child.get_text()))):
                continue
            if child.name == "br":
                paragraph.add_run().add_break()
                continue
            start = len(paragraph.runs)
            add_inline_runs(paragraph, child)
            for run in paragraph.runs[start:]:
                if child.name in ("b", "strong"):
                    run.bold = True
                if child.name in ("i", "em"):
                    run.italic = True
                if child.name in ("code", "kbd", "samp") or "w3-codespan" in (
                    child.get("class") or []
                ):
                    run.font.name = "Consolas"
                    run.font.size = Pt(10)
                    run.font.color.rgb = RGBColor(0xDC, 0x14, 0x3C)


def add_image(doc, src, base_url, alt=""):
    full = urljoin(base_url, src)
    if any(w in full.lower() for w in IMG_JUNK_WORDS):
        return
    result = fetch_image(full)
    if not result:
        return
    buf, (w_px, h_px) = result
    if w_px < MIN_IMG_PX or h_px < MIN_IMG_PX:
        return
    width_in = min(MAX_IMG_WIDTH_IN, max(w_px, 1) / 96.0)
    doc.add_picture(buf, width=Inches(width_in))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    print(f"  + image: {full}")


def add_table(doc, table_tag):
    rows = table_tag.find_all("tr")
    if not rows:
        return
    n_cols = max(len(r.find_all(["td", "th"])) for r in rows)
    if n_cols == 0:
        return
    table = doc.add_table(rows=0, cols=n_cols)
    table.style = "Table Grid"
    for r in rows:
        cells = r.find_all(["td", "th"])
        row = table.add_row()
        for i, c in enumerate(cells):
            cell = row.cells[i]
            cell.text = ""
            para = cell.paragraphs[0]
            add_inline_runs(para, c)
            if c.name == "th":
                for run in para.runs:
                    run.bold = True
    doc.add_paragraph()


# --------------------------------------------------------------------------
# Content walker
# --------------------------------------------------------------------------
AD_RE = re.compile(
    r"(^|[-_ ])(ad|ads|adv|advert|advertisement|adsense|sponsor|sponsored|"
    r"promo|banner|leaderboard|snigel|adngin)([-_ ]|$)", re.I)
AD_PREFIXES = ("div-gpt", "google_ads", "adngin", "snigel", "aswift")

# short lines containing any of these are page chrome, not lesson text
JUNK_PATTERNS = (
    "try it yourself", "get your own", "run example", "report error",
    "get certified", "color picker", "colour picker", "w3schools spaces",
    "test yourself with exercises", "start the exercise", "check answer",
)
# when one of these headings appears, everything after it is page chrome
STOP_HEADINGS = {"related pages", "report error", "get certified",
                 "track your progress"}
# image URLs containing these are logos, icons, ads, or tracking pixels
IMG_JUNK_WORDS = (
    "pixel", "tracking", "doubleclick", "googlesyndication", "adsystem",
    "/ads/", "snigel", "analytics", "logo", "icon", "sprite", "spacer",
    "spaces", "certificate", "certified", "bootcamp", "banner", "badge",
    "avatar", "blank.gif", "1x1",
)
MIN_IMG_PX = 40  # smaller images are icons/pixels


def is_ad(tag):
    if not hasattr(tag, "get"):
        return False
    values = [tag.get("id") or ""] + list(tag.get("class") or [])
    for v in values:
        v = v.lower()
        if v and (AD_RE.search(v) or v.startswith(AD_PREFIXES)):
            return True
    return False


def is_junk(text):
    t = text.lower().strip()
    if not t or len(t) > 150:
        return False
    return any(pat in t for pat in JUNK_PATTERNS)


def img_allowed(img):
    """False if the image sits inside an ad container."""
    node = img
    while node is not None and getattr(node, "name", None) not in (None, "[document]"):
        if is_ad(node):
            return False
        node = node.parent
    return True


def should_skip(tag):
    if tag.get("id") in SKIP_IDS:
        return True
    classes = set(tag.get("class") or [])
    if classes & SKIP_CLASSES:
        return True
    if is_ad(tag):
        return True
    if tag.name in ("script", "style", "nav", "footer", "iframe", "noscript",
                    "form", "button", "ins", "aside"):
        return True
    if tag.name == "a":
        if "tryit" in (tag.get("href") or "").lower():
            return True
        if is_junk(tag.get_text()):
            return True
    return False


def walk(doc, node, base_url, with_images, state=None):
    if state is None:
        state = {"stop": False}
    for child in node.children:
        if state["stop"]:
            return
        if not isinstance(child, Tag) or should_skip(child):
            continue
        name = child.name
        classes = child.get("class") or []

        if name in ("h1", "h2", "h3", "h4", "h5", "h6"):
            text = clean(child.get_text())
            if text.lower() in STOP_HEADINGS:
                state["stop"] = True      # "Related Pages" etc: end of lesson
                return
            if text and not is_junk(text):
                level = min(int(name[1]), 4)
                doc.add_heading(text, level=level)

        elif name == "p":
            text = clean(child.get_text())
            if is_junk(text):
                continue
            if text:
                para = doc.add_paragraph()
                add_inline_runs(para, child)
            if with_images:
                for img in child.find_all("img"):
                    if img.get("src") and img_allowed(img):
                        add_image(doc, img["src"], base_url, img.get("alt", ""))

        elif name == "pre" or "w3-code" in classes:
            add_code_block(doc, child.get_text())

        elif name in ("ul", "ol"):
            style = "List Bullet" if name == "ul" else "List Number"
            for li in child.find_all("li", recursive=False):
                if is_junk(clean(li.get_text())):
                    continue
                para = doc.add_paragraph(style=style)
                add_inline_runs(para, li)

        elif name == "table":
            add_table(doc, child)

        elif name == "img":
            if with_images and child.get("src") and img_allowed(child):
                add_image(doc, child["src"], base_url, child.get("alt", ""))

        elif name == "a" and child.find("img"):
            walk(doc, child, base_url, with_images, state)

        elif name in ("div", "section", "article", "span", "main", "figure"):
            walk(doc, child, base_url, with_images, state)


def find_content_root(soup):
    return (
        soup.find(id="main")
        or soup.find("main")
        or soup.body
    )


# --------------------------------------------------------------------------
# Whole-tutorial crawling (reads the left sidebar menu)
# --------------------------------------------------------------------------
SKIP_LINK_WORDS = ("exercise", "quiz", "syllabus", "studyplan", "certificate",
                   "bootcamp", "challenge", "tryit")


def get_tutorial_pages(start_url):
    """
    Return [(section_title, page_title, url), ...] in sidebar order,
    taken from the tutorial's left menu. Falls back to just the start page.
    """
    soup = fetch_soup(start_url)
    menu = soup.find(id="leftmenuinner") or soup.find(id="sidenav")
    base_dir = start_url.rsplit("/", 1)[0] + "/"
    pages, seen, section = [], set(), ""

    if menu is None:
        return [("", "", start_url)]

    for el in menu.find_all(["h2", "h3", "a"]):
        if el.name in ("h2", "h3"):
            if not el.find("a"):
                section = clean(el.get_text())
            continue
        if el.find_parent(["h2", "h3"]):
            continue
        href = el.get("href", "")
        if not href or href.startswith("#"):
            continue
        full = urljoin(start_url, href).split("#")[0].split("?")[0]
        if not full.startswith(base_dir) or not full.lower().endswith(".asp"):
            continue
        if any(w in full.lower() for w in SKIP_LINK_WORDS):
            continue
        if full in seen:
            continue
        seen.add(full)
        pages.append((section, clean(el.get_text()), full))

    if start_url not in seen:
        pages.insert(0, ("", "", start_url))
    return pages


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------
def scrape_into_doc(doc, url, with_images):
    print(f"Scraping {url}")
    soup = fetch_soup(url)
    root = find_content_root(soup)
    if root is None:
        print("  ! no content found", file=sys.stderr)
        return
    walk(doc, root, url, with_images)


def default_filename(url):
    path = urlparse(url).path.strip("/").replace("/", "_")
    path = re.sub(r"\.\w+$", "", path) or "w3schools"
    return f"{path}.docx"


def tutorial_filename(url):
    folder = urlparse(url).path.strip("/").split("/")[0] or "w3schools"
    return f"w3schools_{folder}_full.docx"


def main():
    ap = argparse.ArgumentParser(description="Convert W3Schools pages to a Word document.")
    ap.add_argument("urls", nargs="*", help="one or more W3Schools page URLs")
    ap.add_argument("-o", "--output", help="output .docx filename")
    ap.add_argument("--no-images", action="store_true", help="skip images")
    ap.add_argument("--all", action="store_true",
                    help="scrape the WHOLE tutorial (every page in the left menu, "
                         "from the intro to the last page)")
    ap.add_argument("--delay", type=float, default=1.0,
                    help="seconds to wait between pages (default 1.0)")
    args = ap.parse_args()

    # No link on the command line (e.g. pressed the Run button): ask for it
    if not args.urls:
        print("Paste the W3Schools link (the first page of a tutorial works best).")
        entered = input("URL: ").strip()
        args.urls = entered.split()
        if not args.urls:
            print("No link given. Exiting.")
            sys.exit(1)
        ans = input("Scrape the WHOLE tutorial, intro to last page? (Y/n): ").strip().lower()
        args.all = ans != "n"
        if args.output is None:
            name = input("Output file name (press Enter for default): ").strip()
            args.output = name or None
        ans = input("Include images? (Y/n): ").strip().lower()
        args.no_images = ans == "n"

    # Build the list of pages to scrape: (section, title, url)
    jobs = []
    for url in args.urls:
        if args.all:
            print(f"Reading the tutorial menu from {url} ...")
            try:
                found = get_tutorial_pages(url)
            except requests.RequestException as exc:
                print(f"  ! failed to fetch menu: {exc}", file=sys.stderr)
                found = [("", "", url)]
            print(f"  found {len(found)} pages")
            jobs.extend(found)
        else:
            jobs.append(("", "", url))

    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    last_section = None
    total = len(jobs)
    for i, (section, title, url) in enumerate(jobs, start=1):
        print(f"[{i}/{total}]", end=" ")
        if i > 1:
            doc.add_page_break()
        if section and section != last_section and i > 1:
            # new part of the tutorial (e.g. "DS Math"): add a part title page
            doc.add_heading(section, level=0)
            doc.add_page_break()
        last_section = section
        try:
            scrape_into_doc(doc, url, with_images=not args.no_images)
        except requests.RequestException as exc:
            print(f"  ! failed to fetch {url}: {exc}", file=sys.stderr)
        if i < total:
            time.sleep(args.delay)

    out = args.output or (
        tutorial_filename(args.urls[0]) if args.all else default_filename(args.urls[0])
    )
    if not out.lower().endswith(".docx"):
        out += ".docx"
    doc.save(out)
    print(f"\nSaved: {out}")


if __name__ == "__main__":
    main()
