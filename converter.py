"""Core logic: fetch web pages (or read local .html files) and lay their content
out in an Excel workbook, one sheet per page.

Layout rules
------------
* Headings, paragraphs, list items and other text become rows in document order.
  Lists keep their nesting (indentation) and bullets / numbers.
* Each <table> becomes a grid that starts in column A. rowspan / colspan are kept
  as merged cells, and bold, italic, text colour, background colour, alignment and
  font size are copied from HTML attributes and inline CSS.
* Text rows are merged across the sheet width and wrapped, so long paragraphs
  stay readable instead of running off to the right.
* Images are downloaded (or read from local files / data: URIs), trimmed of uniform
  margins, scaled to the size shown on the page, and placed in document order.
  Images inside table cells, and SVG images, become "[Image: alt text]" text instead.
* Hidden elements (display:none, visibility:hidden, the hidden attribute), scripts,
  and styles are dropped.

Limits
------
Only the HTML is read. Pages that build their content with JavaScript after load
will show only what the server sent. Pixel-exact CSS positioning cannot be
reproduced in a spreadsheet; the structure, order and table grids are kept.
"""
from __future__ import annotations

import base64
import copy
import io
import json
import math
import os
import re
import threading
from dataclasses import dataclass, field, replace
from pathlib import Path
from urllib.parse import quote, unquote, unquote_to_bytes, urljoin, urlparse
from urllib.request import url2pathname

import requests
from bs4 import BeautifulSoup, NavigableString, Tag
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.cell.rich_text import CellRichText
from openpyxl.cell.rich_text import TextBlock as RichPart
from openpyxl.cell.text import InlineFont
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage
from PIL import ImageChops

from stylesheets import apply_stylesheets

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)
REQUEST_TIMEOUT = 30

# Tags whose content is never visible text.
SKIP_TAGS = {
    "script", "style", "noscript", "template", "head", "svg", "iframe",
    "object", "canvas", "select", "option", "input", "textarea", "button",
}
HEADING_TAGS = {"h1": 18, "h2": 16, "h3": 14, "h4": 12, "h5": 11, "h6": 11}
LIST_TAGS = {"ul", "ol"}
BLOCK_TAGS = {
    "address", "article", "aside", "blockquote", "body", "center", "dd", "details",
    "dialog", "div", "dl", "dt", "fieldset", "figcaption", "figure", "footer", "form",
    "h1", "h2", "h3", "h4", "h5", "h6", "header", "hgroup", "hr", "html", "li", "main",
    "nav", "ol", "p", "pre", "section", "summary", "table", "ul",
}
# Elements that start a new line when their text is flattened.
SEPARATOR_TAGS = BLOCK_TAGS | {"tr", "td", "th", "caption", "thead", "tbody", "tfoot"}

BREAK = "\x00"  # sentinel for <br> and block boundaries inside flattened text

NAMED_COLORS = {
    "black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000",
    "blue": "0000FF", "yellow": "FFFF00", "gray": "808080", "grey": "808080",
    "silver": "C0C0C0", "orange": "FFA500", "navy": "000080", "maroon": "800000",
    "purple": "800080", "teal": "008080", "lime": "00FF00", "aqua": "00FFFF",
    "fuchsia": "FF00FF", "olive": "808000",
}
ALIGN = {"left": "left", "start": "left", "justify": "left", "center": "center",
         "right": "right", "end": "right"}

MAX_COL_WIDTH = 60
MIN_COL_WIDTH = 8
STAT_PICTURE_WIDTH = 10   # width (in column units) of the picture half of a stat box
DEFAULT_COL_WIDTH = 12
EXTRA_COLUMNS = 2          # spare columns beyond the widest table
LINE_HEIGHT = 15.0  # points per wrapped line at 11pt
MAX_ROW_HEIGHT = 409  # Excel's limit
PX_PER_CHAR = 7     # approximate pixels per column-width unit
PX_PER_ROW = 20     # default row height in pixels

IMAGE_TIMEOUT = 15
MAX_IMAGE_BYTES = 15 * 1024 * 1024
MAX_IMAGES_PER_PAGE = 200
MAX_IMAGE_PX = 900          # images wider than this are scaled down
TRIM_TOLERANCE = 12         # colour difference treated as "background" when trimming

# A Kill Team page's own images (see _embed_rulesforge_images): kept at full source resolution rather
# than the page's own (often thumbnail-sized) displayed width, since they end up as standalone picture
# files a RulesForge Game Pack shows full-size, not a thumbnail shrunk into a spreadsheet cell.
# RULESFORGE_IMAGE_MAX_PX is a safety cap, not a target - only a genuinely oversized source is scaled
# down at all. RULESFORGE_IMAGE_FLAG_BYTES is the point past which a single cropped image is flagged
# for a human look (see convert_sources): nothing is shrunk automatically past that, only reported.
RULESFORGE_IMAGE_MAX_PX = 2400
RULESFORGE_IMAGE_FLAG_BYTES = 600 * 1024

THIN = Side(style="thin", color="999999")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


# ---------------------------------------------------------------- data model
@dataclass
class Style:
    bold: bool = False
    italic: bool = False
    mono: bool = False
    color: str | None = None   # hex RRGGBB
    bg: str | None = None      # hex RRGGBB
    align: str | None = None   # left / center / right
    size: float | None = None  # points
    ink_bg: str | None = None  # background the text sits on (own or inherited), for contrast
    strike: bool = False       # struck through (<s>, <del>, <strike> or text-decoration: line-through)
    # The h1-h6 tag's own tier (18/16/14/12/11), if this came from one, regardless of whatever
    # size the page's CSS gives it: a heading is bucketed by what tag it is, not by how big its
    # CSS happens to render it, since a page's CSS can inflate (or shrink) it to anything.
    heading_rank: float | None = None


@dataclass
class TextBlock:
    text: str
    style: Style = field(default_factory=Style)
    indent: int = 0
    bullet: str | None = None
    runs: list | None = None  # [(text, Style)] pieces of this line, for word-level styling


@dataclass
class Cell:
    row: int
    col: int  # 0-based
    rowspan: int
    colspan: int
    lines: list[str]
    style: Style
    images: list = field(default_factory=list)  # ImageBlocks shown inside this cell
    runs: list | None = None  # per line: [(text, Style)] pieces, for word-level styling
    stat: bool = False        # a stat strip box: picture, then label and value (see _write_stat_box)


@dataclass
class TableBlock:
    caption: str | None
    cells: list[Cell]
    nrows: int
    ncols: int


@dataclass
class ImageBlock:
    src: str                       # raw src from the HTML, resolved to an absolute address later
    alt: str = ""
    width: int | None = None       # displayed size in px, from width/height attributes or CSS
    height: int | None = None
    png: bytes | None = None       # cropped, scaled PNG once downloaded
    px_width: int = 0
    px_height: int = 0
    error: str | None = None


def iter_images(blocks: list):
    """Every ImageBlock on the page: page-level ones and those inside table cells."""
    for block in blocks:
        if isinstance(block, ImageBlock):
            yield block
        elif isinstance(block, TableBlock):
            for cell in block.cells:
                yield from cell.images


@dataclass
class SiteResult:
    source: str
    ok: bool
    message: str
    html_path: str | None = None  # where the original HTML was saved, if requested


# ---------------------------------------------------------------- CSS helpers
_HEX_RE = re.compile(r"#([0-9a-f]{6}|[0-9a-f]{3})\b", re.I)
_RGB_RE = re.compile(r"rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)", re.I)
_LEN_RE = re.compile(r"^([\d.]+)\s*(px|pt|em|rem|%)?$")


def parse_color(value: str | None) -> str | None:
    if not value:
        return None
    m = _RGB_RE.search(value)
    if m:
        return "".join(f"{min(int(v), 255):02X}" for v in m.groups())
    m = _HEX_RE.search(value)
    if m:
        h = m.group(1)
        if len(h) == 3:
            h = "".join(ch * 2 for ch in h)
        return h.upper()
    for token in re.split(r"[\s,]+", value.lower()):
        if token in NAMED_COLORS:
            return NAMED_COLORS[token]
    return None


def parse_length_pt(value: str | None) -> float | None:
    if not value:
        return None
    m = _LEN_RE.match(value.strip().lower())
    if not m:
        return None
    num, unit = float(m.group(1)), (m.group(2) or "px")
    if unit == "pt":
        pt = num
    elif unit == "px":
        pt = num * 0.75
    elif unit in ("em", "rem"):
        pt = num * 12
    else:
        return None
    return min(max(pt, 6), 28)


def parse_css(style: str | None) -> dict[str, str]:
    out: dict[str, str] = {}
    for decl in (style or "").split(";"):
        if ":" in decl:
            key, value = decl.split(":", 1)
            out[key.strip().lower()] = value.strip()
    return out


def is_hidden(tag: Tag) -> bool:
    if tag.has_attr("hidden"):
        return True
    css = parse_css(tag.get("style"))
    return (css.get("display", "").lower() == "none"
            or css.get("visibility", "").lower() == "hidden")


def style_for(tag: Tag) -> Style:
    st = Style()
    name = tag.name
    if name in ("b", "strong", "th") or name in HEADING_TAGS:
        st.bold = True
    if name in ("i", "em", "cite"):
        st.italic = True
    if name in ("code", "pre", "kbd", "samp"):
        st.mono = True
    if name in ("s", "del", "strike"):
        st.strike = True
    if name in HEADING_TAGS:
        st.size = HEADING_TAGS[name]
        st.heading_rank = HEADING_TAGS[name]
    if name == "th" or name == "center":
        st.align = "center"

    legacy_align = tag.get("align")
    if isinstance(legacy_align, str) and legacy_align.lower() in ALIGN:
        st.align = ALIGN[legacy_align.lower()]

    css = parse_css(tag.get("style"))
    st.color = parse_color(css.get("color")) or st.color
    st.bg = parse_color(css.get("background-color") or css.get("background")) or st.bg
    st.ink_bg = st.bg or (style_for(tag.parent).ink_bg if tag.parent is not None else None)

    weight = css.get("font-weight", "").lower()
    if weight in ("bold", "bolder") or (weight.isdigit() and int(weight) >= 600):
        st.bold = True
    elif weight in ("normal", "lighter") or (weight.isdigit() and int(weight) < 600):
        st.bold = False
    if "italic" in css.get("font-style", "").lower():
        st.italic = True
    if "monospace" in css.get("font-family", "").lower():
        st.mono = True
    decoration = (css.get("text-decoration") or "") + " " + (css.get("text-decoration-line") or "")
    if "line-through" in decoration.lower():
        st.strike = True
    align = css.get("text-align", "").lower()
    if align in ALIGN:
        st.align = ALIGN[align]
    st.size = parse_length_pt(css.get("font-size")) or st.size
    return st


# ---------------------------------------------------------------- HTML -> blocks
def _span(value) -> int:
    try:
        return max(1, min(int(str(value).strip()), 1000))
    except (TypeError, ValueError):
        return 1


def clean_document(soup: BeautifulSoup) -> None:
    """Remove invisible content and turn <br> into a line-break marker."""
    for tag in soup.find_all(list(SKIP_TAGS)):
        tag.extract()
    for tag in soup.find_all(True):
        if is_hidden(tag):
            tag.extract()
    for br in soup.find_all("br"):
        br.replace_with(NavigableString(BREAK))


def _image_alt(tag: Tag) -> str:
    """An image's own best text label: its "alt" text if it has any, otherwise its "title" - the
    attribute that drives a plain-HTML hover tooltip (the browser shows it with no JavaScript involved),
    which a page can carry even when "alt" is empty or missing entirely."""
    return " ".join((tag.get("alt") or tag.get("title") or "").split())


def _px(value) -> int | None:
    m = re.match(r"^\s*(\d+(?:\.\d+)?)\s*(?:px)?\s*$", str(value or ""))
    return int(float(m.group(1))) if m else None


def _image_source(tag: Tag) -> str:
    """Pick the real image address, including lazy-loading attributes."""
    candidates = [tag.get(a, "") for a in ("data-src", "data-lazy-src", "data-original", "src")]
    for value in candidates:
        value = (value or "").strip()
        if value and not value.startswith("data:image/gif;base64,R0lGOD"):  # 1px placeholder
            return value
    srcset = (tag.get("srcset") or "").strip()
    if srcset:  # use the last (usually largest) candidate
        return srcset.split(",")[-1].strip().split()[0]
    return ""


def image_block(tag: Tag) -> ImageBlock | None:
    src = _image_source(tag)
    if not src:
        return None
    css = parse_css(tag.get("style"))
    width = _px(tag.get("width")) or _px(css.get("width"))
    height = _px(tag.get("height")) or _px(css.get("height"))
    if (width is not None and width <= 2) or (height is not None and height <= 2):
        return None  # tracking pixels and spacers
    return ImageBlock(src=src, alt=_image_alt(tag), width=width, height=height)


def to_lines(text: str) -> list[str]:
    parts = re.sub(r"\s+", " ", text).split(BREAK)
    return [p.strip() for p in parts if p.strip()]


def block_text(el: Tag) -> str:
    """Flatten an element's text, inserting BREAK at block boundaries."""
    parts: list[str] = []
    for child in el.children:
        if isinstance(child, NavigableString):
            if type(child) is NavigableString:  # skip comments, doctypes, etc.
                parts.append(str(child))
        elif isinstance(child, Tag) and child.name not in SKIP_TAGS:
            if child.name == "img":  # images inside table cells stay as text
                alt = _image_alt(child)
                parts.append(f" [Image: {alt}] " if alt else " [Image] ")
                continue
            inner = block_text(child)
            if child.name in SEPARATOR_TAGS:
                parts.append(BREAK + inner + BREAK)
            else:
                parts.append(inner)
    return "".join(parts)


def has_block_descendant(tag: Tag) -> bool:
    """Whether walk() should recurse into tag to preserve its own nested block structure, rather than
    reading it as a single unit via text_blocks(). A heading (h1-h6) is the one exception: an inline icon
    or badge image sitting inside a heading's own text (e.g. a Detachment's "<name><img title="..."/>3DP"
    heading on a Wahapedia faction page) must NOT, on its own, count as a reason to recurse - doing so
    stops text_blocks() from ever running on that heading, which is what tags its text with the heading's
    own rank (TextBlock.style.heading_rank) in the first place; recursing instead drops that heading clean
    out of the heading hierarchy, as if it had never been a heading at all, while the image's own text (if
    it has useful alt/title text) still comes through fine as an inline "[Image: ...]" marker via
    text_blocks()'s own styled_lines()/_collect_child machinery - nothing is lost, only mis-tagged."""
    if tag.name in HEADING_TAGS:
        return any(d.name in BLOCK_TAGS for d in tag.find_all(True))
    return any(d.name in BLOCK_TAGS or d.name == "img" for d in tag.find_all(True))


def _child_style(parent: Style, own: Style) -> Style:
    """Style of a child piece of text: bold, italic, colour and size carry down the tree."""
    return Style(
        bold=parent.bold or own.bold,
        italic=parent.italic or own.italic,
        mono=parent.mono or own.mono,
        color=own.color or parent.color,
        size=own.size or parent.size,
        ink_bg=own.ink_bg or parent.ink_bg,
        strike=parent.strike or own.strike,
        heading_rank=own.heading_rank if own.heading_rank is not None else parent.heading_rank,
    )


def _collect_child(child, inherited: Style, out: list) -> None:
    if isinstance(child, NavigableString):
        if type(child) is NavigableString:
            out.append((str(child), inherited))
        return
    if not isinstance(child, Tag) or child.name in SKIP_TAGS:
        return
    if child.name == "img":  # images inside table cells stay as text
        alt = _image_alt(child)
        out.append((f" [Image: {alt}] " if alt else " [Image] ", inherited))
        return
    # A plain hover tooltip isn't only ever an image's own "title"/"alt" (handled above) - a page can just
    # as easily put one on a plain <span> (confirmed live: Wahapedia's own Detachment "Force Disposition"
    # icon is a 'span class="dpFDGroup" title="Force Disposition: ..."', not an <img> at all, despite
    # looking like a small icon on the page), often one with no visible text of its own (an icon drawn
    # purely via CSS background-image/::before, with nothing for get_text() to find). Tagged with the same
    # "[Tooltip: ...]" marker convention as an image's own tooltip ("[Image: ...]" above), so a reader can
    # tell the two apart, and so a caller seeking a specific tooltip (e.g. parse_wahapedia_faction_rules's
    # own Force Disposition) doesn't need to care which kind of element actually carried it.
    title = " ".join((child.get("title") or "").split())
    if title:
        out.append((f" [Tooltip: {title}] ", inherited))
    style = _child_style(inherited, style_for(child))
    separator = child.name in SEPARATOR_TAGS
    if separator:
        out.append((BREAK, style))
    for grandchild in child.children:
        _collect_child(grandchild, style, out)
    if separator:
        out.append((BREAK, style))


def _tidy_line(pieces: list) -> list:
    """Collapse whitespace across pieces and trim the line ends."""
    out = []
    prev_space = True  # drops leading whitespace
    for text, style in pieces:
        text = re.sub(r"\s+", " ", text)
        if prev_space:
            text = text.lstrip(" ")
        if text:
            out.append((text, style))
            prev_space = text.endswith(" ")
    while out and out[-1][0].endswith(" "):
        text, style = out[-1]
        text = text.rstrip(" ")
        if text:
            out[-1] = (text, style)
            break
        out.pop()
    return out


def _runs_to_lines(pieces: list) -> list:
    """Split (text, Style) pieces at line breaks. Returns one piece list per non-empty line."""
    lines, current = [], []
    for text, style in pieces:
        parts = text.split(BREAK)
        for k, part in enumerate(parts):
            if k > 0:
                tidy = _tidy_line(current)
                if tidy:
                    lines.append(tidy)
                current = []
            if part:
                current.append((part, style))
    tidy = _tidy_line(current)
    if tidy:
        lines.append(tidy)
    return lines


def styled_lines(el: Tag, base: Style | None = None) -> list:
    """Lines of text in el, each as [(text, Style)] pieces."""
    base = base or Style()
    pieces: list = []
    for child in el.children:
        _collect_child(child, base, pieces)
    return _runs_to_lines(pieces)


def _line_text(line: list) -> str:
    return "".join(text for text, _ in line)


def text_blocks(el: Tag, depth: int) -> list[TextBlock]:
    style = style_for(el)
    if el.name == "pre":
        text = block_text(el).replace(BREAK, "\n")
        lines = [ln.rstrip() for ln in text.split("\n") if ln.strip()]
        return [TextBlock(text=ln, style=style, indent=depth) for ln in lines]
    return [TextBlock(text=_line_text(line), style=style, indent=depth, runs=line)
            for line in styled_lines(el, style)]


def table_block(table: Tag) -> TableBlock | None:
    cap_el = table.find("caption", recursive=False)
    caption = " ".join(to_lines(block_text(cap_el))) if cap_el else None

    # Only rows that belong to this table, not to a nested one.
    rows = [tr for tr in table.find_all("tr") if tr.find_parent("table") is table]
    occupied: set[tuple[int, int]] = set()
    cells: list[Cell] = []
    nrows = ncols = 0

    for r, tr in enumerate(rows):
        c = 0
        row_style = style_for(tr)
        for td in tr.find_all(["td", "th"], recursive=False):
            while (r, c) in occupied:
                c += 1
            rs, cs = _span(td.get("rowspan")), _span(td.get("colspan"))
            for dr in range(rs):
                for dc in range(cs):
                    occupied.add((r + dr, c + dc))
            style = style_for(td)
            style.bg = style.bg or row_style.bg
            style.align = style.align or row_style.align
            cell_images = []
            for img in td.find_all("img"):
                block = image_block(img)
                if block:
                    cell_images.append(block)
                img.extract()  # so the picture is not also written as text
            cell_lines = styled_lines(td, style)
            stat = (cs == 1 and bool(cell_images) and len(cell_lines) == 2
                    and len(_line_text(cell_lines[0])) <= 15 and len(_line_text(cell_lines[1])) <= 10)
            if stat:
                # RulesForge draws its own APL/MOVE/SAVE/WOUNDS icons, so this stat box's
                # picture is never downloaded, cropped, or placed in the workbook.
                cell_images = []
            cells.append(Cell(r, c, rs, cs, [_line_text(ln) for ln in cell_lines], style,
                              cell_images, cell_lines, stat=stat))
            nrows = max(nrows, r + rs)
            ncols = max(ncols, c + cs)
            c += cs

    if not cells:
        return None
    return TableBlock(caption, cells, nrows, ncols)


def walk_list(lst: Tag, blocks: list, depth: int, ordered: bool) -> None:
    n = 0
    for li in lst.find_all("li", recursive=False):
        n += 1
        marker = f"{n}." if ordered else "•"
        start = len(blocks)
        if has_block_descendant(li):
            walk(li, blocks, depth + 1)
        else:
            blocks.extend(text_blocks(li, depth + 1))
        if len(blocks) > start and isinstance(blocks[start], TextBlock):
            blocks[start].bullet = marker


def walk(node: Tag, blocks: list, depth: int) -> None:
    buf: list = []  # (text, Style) pieces

    def flush() -> None:
        if buf:
            lines = _runs_to_lines(buf)
            buf.clear()
            for line in lines:
                blocks.append(TextBlock(text=_line_text(line), indent=depth, runs=line))

    for child in node.children:
        if isinstance(child, NavigableString):
            if type(child) is NavigableString:
                buf.append((str(child), Style()))
            continue
        if not isinstance(child, Tag) or child.name in SKIP_TAGS:
            continue
        name = child.name
        if name == "table":
            flush()
            table = table_block(child)
            if table:
                blocks.append(table)
        elif name in LIST_TAGS:
            flush()
            walk_list(child, blocks, depth, ordered=(name == "ol"))
        elif name == "hr":
            flush()
        elif name == "img":
            flush()
            block = image_block(child)
            if block:
                blocks.append(block)
        elif name in BLOCK_TAGS:
            flush()
            if has_block_descendant(child):
                walk(child, blocks, depth + (1 if name == "blockquote" else 0))
            else:
                blocks.extend(text_blocks(child, depth))
        elif child.find("img"):
            # Inline wrapper around an image, such as a linked logo: keep the image.
            flush()
            walk(child, blocks, depth)
        else:
            _collect_child(child, Style(), buf)  # inline element
    flush()


HIDDEN_PROPS = frozenset({"display", "visibility"})


def parse_html(data: bytes, base_url: str = "",
               css_texts: list[str] | None = None,
               hide_css: list[str] | None = None) -> tuple[str, list]:
    """Return (page title, blocks). Relative image addresses are resolved against base_url.

    If css_texts is given, the page's stylesheets (those passed in plus any <style>
    blocks in the page) are applied to the styling before blocks are built. If only
    hide_css is given, those stylesheets only decide what is hidden (display/visibility).
    """
    soup = BeautifulSoup(data, "html.parser")
    title = soup.title.get_text(" ", strip=True) if soup.title else ""
    inline_css = [tag.get_text() for tag in soup.find_all("style")]
    if css_texts is not None:
        apply_stylesheets(soup, list(css_texts) + inline_css)
    elif hide_css is not None:
        # Plain sheet: no styling, but whatever the page's CSS hides stays hidden.
        apply_stylesheets(soup, list(hide_css) + inline_css, only=HIDDEN_PROPS)
    clean_document(soup)
    blocks: list = []
    walk(soup.body or soup, blocks, 0)
    if base_url:
        for block in iter_images(blocks):
            if not block.src.startswith("data:"):
                block.src = urljoin(base_url, block.src)
    return title, blocks


# ---------------------------------------------------------------- sourcing
def clean_label(text: str) -> str:
    """A file-name-derived label in normal text: dashes and underscores (as a saved page's
    name, e.g. "Nemesis-Claw", often uses in place of spaces) become spaces, so it reads as
    "Nemesis Claw". Collapses repeated whitespace and trims the ends."""
    return re.sub(r"\s+", " ", re.sub(r"[-_]+", " ", text)).strip()


def load_source(source: str) -> tuple[str, bytes, str, str]:
    """Return (sheet label, html bytes, location, base URL for relative links)."""
    text = source.strip()
    local = os.path.expanduser(text)
    if os.path.isfile(local):
        with open(local, "rb") as fh:
            data = fh.read()
        label = clean_label(os.path.splitext(os.path.basename(local))[0])
        path = os.path.abspath(local)
        return label, data, path, Path(path).as_uri()

    url = text if re.match(r"^https?://", text, re.I) else "https://" + text
    if not urlparse(url).netloc:
        raise ValueError(f"not a valid URL or file path: {source}")
    resp = requests.get(
        url,
        headers={"User-Agent": USER_AGENT, "Accept": "text/html,application/xhtml+xml"},
        timeout=REQUEST_TIMEOUT,
    )
    resp.raise_for_status()
    ctype = resp.headers.get("Content-Type", "").lower()
    if ctype and "html" not in ctype and "text" not in ctype:
        raise ValueError(f"not an HTML page (Content-Type: {ctype})")
    host = urlparse(resp.url).netloc
    label = host[4:] if host.lower().startswith("www.") else host
    return label, resp.content, resp.url, resp.url


# ---------------------------------------------------------------- images
def _read_image_bytes(src: str, referer: str) -> bytes:
    if src.startswith("data:"):
        header, _, payload = src.partition(",")
        if ";base64" in header:
            return base64.b64decode(payload)
        return unquote_to_bytes(payload)

    parsed = urlparse(src)
    if parsed.scheme == "file":
        with open(url2pathname(parsed.path), "rb") as fh:
            return fh.read()
    if parsed.scheme in ("http", "https"):
        resp = requests.get(
            src, headers={"User-Agent": USER_AGENT, "Referer": referer},
            timeout=IMAGE_TIMEOUT, stream=True,
        )
        resp.raise_for_status()
        chunks, total = [], 0
        for chunk in resp.iter_content(65536):
            total += len(chunk)
            if total > MAX_IMAGE_BYTES:
                raise ValueError("image is larger than 15 MB")
            chunks.append(chunk)
        return b"".join(chunks)
    raise ValueError(f"unsupported image address: {src[:80]}")


def trim_margins(img: PILImage.Image) -> PILImage.Image:
    """Crop away uniform margins: transparent edges, or edges the same colour as the corner."""
    if img.mode != "RGBA":
        img = img.convert("RGBA")
    corner = img.getpixel((0, 0))
    if corner[3] < 128:  # transparent background: trim by alpha
        bbox = img.getchannel("A").point(lambda a: 255 if a > 10 else 0).getbbox()
    else:  # solid background: trim pixels close to the corner colour
        background = PILImage.new("RGBA", img.size, corner)
        diff = ImageChops.difference(img, background).convert("L")
        bbox = diff.point(lambda d: 255 if d > TRIM_TOLERANCE else 0).getbbox()
    if not bbox or bbox == (0, 0, img.width, img.height):
        return img
    return img.crop(bbox)


def prepare_image(raw: bytes, width: int | None, height: int | None,
                  trim: bool = True) -> tuple[bytes, int, int]:
    """Decode, crop and scale an image to the size it is shown at on the page.

    Scale comes from the page's displayed size, so trimming a margin does not
    change how large the picture's content appears compared with the page.
    """
    img = PILImage.open(io.BytesIO(raw))
    img.load()
    orig_w, orig_h = img.size
    if trim:
        img = trim_margins(img)
    elif img.mode != "RGBA":
        img = img.convert("RGBA")

    sx = width / orig_w if width else None
    sy = height / orig_h if height else None
    if sx is None and sy is None:
        sx = sy = 1.0
    elif sx is None:
        sx = sy
    elif sy is None:
        sy = sx

    new_w = max(1, round(img.width * sx))
    new_h = max(1, round(img.height * sy))
    if new_w > MAX_IMAGE_PX:  # keep very large images manageable
        ratio = MAX_IMAGE_PX / new_w
        new_w, new_h = MAX_IMAGE_PX, max(1, round(new_h * ratio))
    if (new_w, new_h) != img.size:
        img = img.resize((new_w, new_h), PILImage.LANCZOS)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue(), new_w, new_h


def prepare_full_detail_image(raw: bytes, trim: bool = True) -> tuple[bytes, int, int]:
    """Decode and crop an image at its own native resolution, for a RulesForge image marker (see
    _embed_rulesforge_images): unlike prepare_image, it is not scaled down to the page's own displayed
    width, since the crop becomes a standalone picture file shown full-size in a browser, not a thumbnail
    placed into a spreadsheet cell. Only a genuinely oversized source is capped, at RULESFORGE_IMAGE_MAX_PX
    on its long edge; nothing else is shrunk here (see RULESFORGE_IMAGE_FLAG_BYTES for the "it's probably
    too big" signal instead, which this function leaves for its caller to act on)."""
    img = PILImage.open(io.BytesIO(raw))
    img.load()
    if trim:
        img = trim_margins(img)
    elif img.mode != "RGBA":
        img = img.convert("RGBA")
    w, h = img.size
    long_edge = max(w, h)
    if long_edge > RULESFORGE_IMAGE_MAX_PX:
        ratio = RULESFORGE_IMAGE_MAX_PX / long_edge
        w, h = max(1, round(w * ratio)), max(1, round(h * ratio))
        img = img.resize((w, h), PILImage.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue(), w, h


def _rulesforge_image_stem(title: str) -> str:
    """A kill team's own image-file stem: word characters only, capped at 60, matching the naming
    convention RulesForge's own PDF pipeline uses for a doc's crops (see Taptap91/40K-Gameforge's
    tagged-rules.js safeName), so a file dropped there reads the same way either route it came from."""
    return re.sub(r"[^\w.-]+", "_", (title or "kill_team").strip()).strip("_")[:60] or "kill_team"


def _embed_rulesforge_images(blocks: list, referer: str, slug_base: str, counter: list[int],
                             cache: dict, manifest: list, flagged: list, log=print,
                             cancel: threading.Event | None = None) -> list:
    """Every standalone ImageBlock in `blocks`, replaced by a "[image: images/<file>.png]" marker line -
    RulesForge's own convention for a picture cropped from the source page (see js/rules-viewer.js in
    Taptap91/40K-Gameforge) - or, if it can't be downloaded, the same "[Image not included: ...]" note
    _write_image already falls back to. Anything that isn't a standalone ImageBlock (text, tables, and
    the pictures inside a table cell's stat strip, which aren't part of the running prose RulesForge
    reads) passes through unchanged.

    Downloaded, cropped bytes are appended to `manifest` as (filename, png bytes), for the caller to write
    to the images/ folder beside the workbook. A crop whose encoded size passes RULESFORGE_IMAGE_FLAG_BYTES
    is also appended to `flagged`, as (filename, width, height, byte size) - logged, but never shrunk here;
    that choice is for a human to make afterwards. `counter` is a one-item list shared across every sheet
    of the same kill team, so file names stay unique and in the order the images were found. `cache` dedupes
    by source address across every sheet too, so a picture reused more than once (a kill team's own banner,
    say) is only downloaded and counted once.

    The input `blocks` list is not changed; a new list is returned.
    """
    out = []
    for block in blocks:
        if not isinstance(block, ImageBlock) or (cancel and cancel.is_set()):
            out.append(block)
            continue
        if block.src not in cache:
            try:
                raw = _read_image_bytes(block.src, referer)
                cache[block.src] = prepare_full_detail_image(raw, trim=True) + (None,)
            except Exception as exc:
                message = str(exc)
                if block.src.lower().split("?")[0].endswith(".svg"):
                    message = "SVG images are not supported"
                elif "cannot identify image file" in message:
                    message = "unrecognised image format"
                cache[block.src] = (None, 0, 0, message)
        png, w, h, error = cache[block.src]
        if png is None:
            log(f"  Image skipped ({error}): {block.src[:90]}")
            out.append(TextBlock(f"[Image not included: {block.alt or block.src}]",
                                 Style(italic=True, color="666666", size=11.0)))
            continue
        counter[0] += 1
        filename = f"{slug_base}-{counter[0]}.png"
        manifest.append((filename, png))
        if len(png) > RULESFORGE_IMAGE_FLAG_BYTES:
            flagged.append((filename, w, h, len(png)))
            log(f"  Flagged {filename}: {len(png) // 1024} KB at {w}x{h}px - large enough to slow "
                f"the pack's load time; worth a look at its resolution before shipping it")
        out.append(TextBlock(f"[image: images/{filename}]", Style(size=11.0)))
    return out


def fetch_images(blocks: list, referer: str, log=print,
                 cancel: threading.Event | None = None, trim: bool = True,
                 cache: dict | None = None, raw_store: dict | None = None) -> tuple[int, int]:
    """Download and prepare every ImageBlock. Returns (embedded, failed) counts.

    `cache` may be shared across calls so each image is downloaded only once.
    """
    images = list(iter_images(blocks))
    if len(images) > MAX_IMAGES_PER_PAGE:
        log(f"  Only the first {MAX_IMAGES_PER_PAGE} of {len(images)} images will be fetched.")
        for extra in images[MAX_IMAGES_PER_PAGE:]:
            extra.error = "skipped (page has too many images)"
        images = images[:MAX_IMAGES_PER_PAGE]

    # (src, width, height) -> prepared result, avoids repeat downloads
    done: dict[tuple, tuple] = cache if cache is not None else {}
    embedded = failed = 0
    for block in images:
        if cancel and cancel.is_set():
            break
        key = (block.src, block.width, block.height)
        if key not in done:
            try:
                raw = _read_image_bytes(block.src, referer)
                if raw_store is not None:  # original bytes, for the saved HTML folder
                    raw_store.setdefault(block.src, raw)
                done[key] = prepare_image(raw, block.width, block.height, trim) + (None,)
            except Exception as exc:
                message = str(exc)
                if block.src.lower().split("?")[0].endswith(".svg"):
                    message = "SVG images are not supported"
                elif "cannot identify image file" in message:
                    message = "unrecognised image format"
                done[key] = (None, 0, 0, message)
        png, w, h, error = done[key]
        block.png, block.px_width, block.px_height, block.error = png, w, h, error
        if png:
            embedded += 1
        else:
            failed += 1
            log(f"  Image skipped ({error}): {block.src[:90]}")
    return embedded, failed


# ---------------------------------------------------------------- stylesheets
MAX_CSS_IMPORT_DEPTH = 4
_IMPORT_RE = re.compile(r"""@import\s+(?:url\(\s*)?(['"]?)([^'")\s;]+)\1\s*\)?""", re.I)


@dataclass
class StyleSheets:
    texts: list[str] = field(default_factory=list)   # CSS in cascade order, for formatting
    files: dict[str, str] = field(default_factory=dict)     # saved file name -> CSS text
    link_map: dict[str, str] = field(default_factory=dict)  # absolute URL -> saved file name


def _unique_css_name(name: str, used: set[str]) -> str:
    stem, ext = os.path.splitext(re.sub(r"[^\w.-]+", "_", name).strip("_") or "style")
    ext = ext if ext.lower() == ".css" else ".css"
    candidate, n = f"{stem}{ext}", 2
    while candidate.lower() in used:
        candidate, n = f"{stem}_{n}{ext}", n + 1
    used.add(candidate.lower())
    return candidate


def _fetch_text(url: str, referer: str) -> str:
    raw = _read_image_bytes(url, referer)  # same download rules: local, http(s), size cap
    return raw.decode("utf-8", errors="replace")


def _resolve_imports(text: str, base: str, sheets: StyleSheets, referer: str,
                     log, used: set[str], depth: int = 0) -> str:
    """Load @import'ed stylesheets first, so their rules come before the importing sheet's."""
    def replace(match: re.Match) -> str:
        href = match.group(2)
        if depth >= MAX_CSS_IMPORT_DEPTH or href.startswith("data:"):
            return match.group(0)
        url = urljoin(base, href)
        if url in sheets.link_map:
            return match.group(0).replace(href, sheets.link_map[url])
        try:
            child = _fetch_text(url, referer)
        except Exception as exc:
            log(f"  Stylesheet import skipped ({exc}): {url[:90]}")
            return match.group(0)
        local = _unique_css_name(os.path.basename(urlparse(url).path) or "style.css", used)
        sheets.link_map[url] = local
        child = _resolve_imports(child, url, sheets, referer, log, used, depth + 1)
        sheets.files[local] = child
        sheets.texts.append(child)
        return match.group(0).replace(href, local)

    return _IMPORT_RE.sub(replace, text)


def collect_stylesheets(data: bytes, base_url: str, referer: str, log=print,
                        cancel: threading.Event | None = None) -> StyleSheets:
    """Download the page's linked stylesheets (and their @imports), in document order."""
    sheets = StyleSheets()
    used: set[str] = set()
    soup = BeautifulSoup(data, "html.parser")
    for link in soup.find_all("link"):
        rels = link.get("rel") or []
        rels = rels if isinstance(rels, list) else rels.split()
        if "stylesheet" not in [r.lower() for r in rels]:
            continue
        if "print" in (link.get("media") or "").lower():
            continue
        href = (link.get("href") or "").strip()
        if not href or href.startswith("data:"):
            continue
        if cancel and cancel.is_set():
            break
        url = urljoin(base_url, href) if base_url else href
        if url in sheets.link_map:
            continue
        try:
            text = _fetch_text(url, referer)
        except Exception as exc:
            log(f"  Stylesheet skipped ({exc}): {url[:90]}")
            continue
        local = _unique_css_name(os.path.basename(urlparse(url).path) or "style.css", used)
        sheets.link_map[url] = local
        text = _resolve_imports(text, url, sheets, referer, log, used)
        sheets.files[local] = text
        sheets.texts.append(text)
    return sheets


def _unique_file_name(name: str, used: set[str], default_ext: str = "") -> str:
    # A space is kept (every OS this runs on allows it in a file name) so a cleaned label such
    # as "Nemesis Claw" reaches disk in normal text instead of coming back out with underscores.
    base = re.sub(r"[^\w .-]+", "_", name).strip("_ ") or "file"
    stem, ext = os.path.splitext(base)
    ext = ext or default_ext
    candidate, n = f"{stem}{ext}", 2
    while candidate.lower() in used:
        candidate, n = f"{stem}_{n}{ext}", n + 1
    used.add(candidate.lower())
    return candidate


def _delivery_folder_name(stem: str) -> str:
    """A folder name for the Kill Team split-sheet delivery folder (see convert_sources): the same
    space-keeping cleanup _unique_file_name gives a file, so "Nemesis Claw" reaches disk as a normal,
    readable folder name rather than coming back out with underscores."""
    return re.sub(r"[^\w .-]+", "_", stem).strip("_ ") or "kill_team"


def _image_extension(raw: bytes, name: str) -> str:
    """File extension a browser needs to show the image: the name's own, else what it is."""
    ext = os.path.splitext(name)[1].lower()
    if ext in (".png", ".jpg", ".jpeg", ".gif", ".webp", ".svg", ".bmp", ".ico", ".avif"):
        return ext
    if raw.lstrip()[:200].lower().find(b"<svg") != -1:
        return ".svg"
    try:
        fmt = PILImage.open(io.BytesIO(raw)).format or ""
    except Exception:
        return ".img"
    return {"JPEG": ".jpg"}.get(fmt, "." + fmt.lower()) if fmt else ".img"


def build_saved_html(data: bytes, base_url: str, css_map: dict[str, str],
                     files_dir: str, img_map: dict[str, str]) -> bytes:
    """The page as saved for offline viewing.

    Stylesheet and image links point at the saved copies, srcset candidates are
    removed so the saved image is used, and the markup is indented so it reads
    easily in an editor. The content itself is unchanged.
    """
    soup = BeautifulSoup(data, "html.parser")

    for link in soup.find_all("link"):
        rels = link.get("rel") or []
        rels = rels if isinstance(rels, list) else rels.split()
        if "stylesheet" not in [r.lower() for r in rels]:
            continue
        href = (link.get("href") or "").strip()
        if not href:
            continue
        url = urljoin(base_url, href) if base_url else href
        if url in css_map:
            link["href"] = f"{files_dir}/{css_map[url]}"

    for source in soup.find_all("source"):  # <picture> alternatives: the plain <img> is kept
        if source.find_parent("picture") is not None:
            source.extract()

    for img in soup.find_all("img"):
        real = _image_source(img)
        if real and not real.startswith("data:"):
            url = urljoin(base_url, real) if base_url else real
            if url in img_map:
                img["src"] = img_map[url]
                for attr in ("data-src", "data-lazy-src", "data-original"):
                    if img.has_attr(attr):
                        img[attr] = img_map[url]
        for attr in ("srcset", "data-srcset"):
            if img.has_attr(attr):
                del img[attr]

    text = soup.prettify()
    return text.encode(soup.original_encoding or "utf-8", errors="xmlcharrefreplace")


# ---------------------------------------------------------------- writing
@dataclass
class _Layout:
    span: int           # number of columns text rows are merged across
    widths: dict[int, float]  # 0-based column -> width in characters
    borders: bool
    pictures: bool = True  # False keeps the picture space in the layout but draws no picture

    def chars_across(self, first: int, count: int) -> float:
        return sum(self.widths.get(c, DEFAULT_COL_WIDTH) for c in range(first, first + count))


def _contrast(a: str, b: str) -> float:
    """WCAG contrast ratio between two RRGGBB colours (1 to 21)."""
    def lum(hex6: str) -> float:
        channels = []
        for i in (0, 2, 4):
            c = int(hex6[i:i + 2], 16) / 255
            channels.append(c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4)
        r, g, b_ = channels
        return 0.2126 * r + 0.7152 * g + 0.0722 * b_
    hi, lo = sorted((lum(a[-6:].upper()), lum(b[-6:].upper())), reverse=True)
    return (hi + 0.05) / (lo + 0.05)


def readable_text_color(color: str | None, background: str | None) -> str | None:
    """The text colour to use on this background: the page's colour when it reads clearly,
    otherwise plain black or white, whichever contrasts more. No background: unchanged."""
    if not background:
        return color
    if color and _contrast(color, background) >= 4.5:
        return color
    return "FFFFFF" if _contrast("FFFFFF", background) >= _contrast("000000", background) else "000000"


def _font(style: Style, size: float) -> Font:
    return Font(
        name="Consolas" if style.mono else "Calibri",
        size=size,
        bold=style.bold,
        italic=style.italic,
        strike=style.strike,
        color=readable_text_color(style.color, style.ink_bg or style.bg),
    )


def _char_weight(ch: str) -> float:
    """Rough width of a character in column-width units: capitals are wider, spaces narrower."""
    if ch == " ":
        return 0.5
    return 1.25 if ch.isupper() else 1.0


def _wrapped_lines(text: str, chars: float, size: float = 11) -> int:
    """Lines Excel needs for text in a column `chars` wide (Excel's width unit is one digit at 11pt).

    Words wrap at spaces; a word wider than the column breaks mid-word, as Excel does.
    """
    capacity = max(chars * 0.95 * 11 / max(size, 1), 1.0)
    total = 0
    for para in text.split("\n"):
        lines, used = 1, 0.0
        for word in para.split():
            w = sum(_char_weight(c) for c in word)
            gap = 0.5 if used else 0.0
            if used and used + gap + w <= capacity:
                used += gap + w
                continue
            if used:  # start a new line for this word
                lines += 1
                used = 0.0
            while w > capacity:  # longer than a whole line: breaks across lines
                lines += 1
                w -= capacity
            used = w
        total += lines
    return max(total, 1)


def _layout_lines(pieces: list[tuple[str, float]], chars: float) -> tuple[int, float]:
    """(lines, largest size) for text made of (text, font size) pieces, in a column `chars` wide.

    Words wrap at spaces, and a word wider than the column breaks mid-word. Each character
    counts at its own size, so a large run takes more room than the small text around it."""
    biggest = max([size for _, size in pieces] or [11.0])
    capacity = max(chars * 0.9, 1.0)   # a little under a column's width, for bold and spacing
    lines, used = 1, 0.0
    word = 0.0
    in_word = False

    def place(w: float) -> None:
        nonlocal lines, used
        gap = 0.5 if used else 0.0
        if used and used + gap + w <= capacity:
            used += gap + w
            return
        if used:
            lines += 1
            used = 0.0
        while w > capacity:
            lines += 1
            w -= capacity
        used = w

    for text, size in pieces:
        scale = size / 11
        for ch in text:
            if ch == "\n":
                if in_word:
                    place(word)
                word, in_word = 0.0, False
                lines += 1
                used = 0.0
            elif ch.isspace():
                if in_word:
                    place(word)
                word, in_word = 0.0, False
            else:
                word += _char_weight(ch) * scale
                in_word = True
    if in_word:
        place(word)
    return max(lines, 1), biggest


def _set_height(ws, row: int, lines: int, size: float = 11) -> None:
    if lines > 1 or size > 11:
        height = min(lines * LINE_HEIGHT * size / 11, MAX_ROW_HEIGHT)
        current = ws.row_dimensions[row].height or 0
        ws.row_dimensions[row].height = max(current, height)


def _differs(st: Style, base: Style) -> bool:
    return (st.color != base.color or st.bold != base.bold or st.italic != base.italic
            or (st.size or 11) != (base.size or 11) or st.mono != base.mono or st.strike != base.strike)


def _argb(color: str | None) -> str | None:
    """Colour as Excel writes it: 8 hex digits with an opaque FF alpha."""
    if not color:
        return None
    color = color.lstrip("#").upper()
    return color if len(color) == 8 else "FF" + color[-6:]


def _merge_blank_pieces(pieces: list) -> list:
    """Fold whitespace-only pieces (such as a line break) into a neighbouring piece.

    openpyxl writes a whitespace-only run without xml:space="preserve", which Excel
    reports as a damaged file, so such runs must never reach the workbook alone."""
    merged: list = []
    for text, st in pieces:
        if text.strip() == "" and merged:
            prev_text, prev_st = merged[-1]
            merged[-1] = (prev_text + text, prev_st)
        elif text.strip() == "":
            merged.append((text, st))  # leading blank: keep for now, joined to the next piece below
        elif merged and merged[-1][0].strip() == "":
            blank, _ = merged.pop()
            merged.append((blank + text, st))
        else:
            merged.append((text, st))
    return [(t, st) for t, st in merged if t]


def _rich_value(pieces: list, base: Style):
    """Excel rich text for pieces, or None when every piece matches the base style."""
    pieces = _merge_blank_pieces(pieces)
    if not any(_differs(st, base) for _, st in pieces):
        return None
    parts = [
        RichPart(
            InlineFont(rFont="Consolas" if st.mono else "Calibri", sz=st.size or 11,
                       b=st.bold, i=st.italic, strike=st.strike or None,
                       color=_argb(readable_text_color(st.color, base.ink_bg or base.bg))),
            text,
        )
        for text, st in pieces
    ]
    return CellRichText(parts)


def _split_for_rows(tokens: list, chars: float) -> list[list]:
    """Splits (text, Style) pieces into groups at word boundaries, so that each group fits
    in one row of at most MAX_ROW_HEIGHT points."""
    def fits(group: list) -> bool:
        lines, big = _layout_lines([(t, st.size or 11) for t, st in group], chars)
        return lines * LINE_HEIGHT * big / 11 <= MAX_ROW_HEIGHT

    words = []
    for text, st in tokens:
        for piece in re.findall(r"\s*\S+\s*|\s+", text):  # spaces stay with the word they precede
            words.append((piece, st))
    if words:  # the row does not start or end with a space
        words[0] = (words[0][0].lstrip(), words[0][1])
        words[-1] = (words[-1][0].rstrip(), words[-1][1])
        words = [w for w in words if w[0]]
    groups, current = [], []
    for word in words:
        if current and not fits(current + [word]):
            groups.append(current)
            current = []
        current.append(word)
    if current or not groups:
        groups.append(current)
    return groups


def _write_text_row(ws, row: int, block: TextBlock, layout: _Layout) -> int:
    style = block.style
    size = style.size or 11
    chars = layout.chars_across(0, layout.span) - block.indent * 3
    tokens = []
    if block.bullet:
        tokens.append((block.bullet + " ", style))
    if block.runs:
        tokens += [(t, st) for t, st in block.runs]
    else:
        tokens.append((block.text, style))
    groups = _split_for_rows(tokens, chars)  # one row, unless the text is too tall for one
    for group in groups:
        text = "".join(t for t, _ in group).strip()
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=layout.span)
        cell = ws.cell(row=row, column=1, value=text)
        cell.font = _font(style, size)
        align = style.align or "left"
        cell.alignment = Alignment(
            wrap_text=True, vertical="top", horizontal=align,
            indent=block.indent if align == "left" else 0,
        )
        if block.runs:
            rich = _rich_value(group, style)
            if rich is not None:
                cell.value = rich
        if style.bg:
            cell.fill = PatternFill(fill_type="solid", start_color=style.bg, end_color=style.bg)
        pieces = [(t, st.size or 11) for t, st in group] or [(text, size)]
        lines, biggest = _layout_lines(pieces, chars)
        _set_height(ws, row, lines, biggest)
        row += 1
    return row


def _set_min_row_height(ws, row: int, points: float) -> None:
    current = ws.row_dimensions[row].height or LINE_HEIGHT
    ws.row_dimensions[row].height = min(max(current, points), MAX_ROW_HEIGHT)


def _place_in_cell(ws, row: int, col: int, img: ImageBlock, y_px: float, width_px: float,
                   draw: bool = True) -> float:
    """Anchor a picture inside a cell, below y_px pixels from the cell top.

    Returns the pixel offset just below the picture. The picture moves with its
    cell but is not stored as cell content, which needs Excel's "Place in Cell" feature.
    """
    scale = min(1.0, max(width_px - 8, 1) / img.px_width)
    w = max(1, round(img.px_width * scale))
    h = max(1, round(img.px_height * scale))
    xl = XLImage(io.BytesIO(img.png))
    xl.width, xl.height = w, h
    marker = AnchorMarker(col=col - 1, colOff=pixels_to_EMU(4),
                          row=row - 1, rowOff=pixels_to_EMU(y_px))
    xl.anchor = OneCellAnchor(_from=marker,
                              ext=XDRPositiveSize2D(pixels_to_EMU(w), pixels_to_EMU(h)))
    if draw:
        ws.add_image(xl)
    return y_px + h + 4


def _line_font(cell: Cell, index: int, lines: list[str]) -> tuple[Style, float]:
    """Style and size of one line of a cell, from its own pieces when it has them."""
    style = cell.style
    if cell.runs and index < len(cell.runs) and cell.runs[index]:
        style = cell.runs[index][0][1]
    return style, style.size or 11


def _write_stat_box(ws, row: int, col: int, cell: Cell, fill, layout: _Layout) -> None:
    """A stat strip box, drawn as: label across the top, picture on the left, value on the right.
    `row` and `col` are 1-based; the box is two rows and two columns."""
    for rr in (row, row + 1):
        for cc in (col, col + 1):
            target = ws.cell(row=rr, column=cc)
            if layout.borders:
                target.border = BORDER
            if fill:
                target.fill = fill
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 1)

    label = cell.lines[0] if cell.lines else ""
    value = cell.lines[1] if len(cell.lines) > 1 else ""
    label_style, label_size = _line_font(cell, 0, cell.lines)
    value_style, value_size = _line_font(cell, 1, cell.lines)

    head = ws.cell(row=row, column=col, value=label or None)
    head.font = _font(label_style, label_size)
    head.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    head_lines, head_size = _layout_lines([(label, label_size)], layout.chars_across(col - 1, 2))
    _set_height(ws, row, head_lines, head_size)

    body = ws.cell(row=row + 1, column=col + 1, value=value or None)
    body.font = _font(value_style, value_size)
    body.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    _set_height(ws, row + 1, 1, value_size)

    left_chars = layout.chars_across(col - 1, 1)
    y_px = 4.0
    for img in cell.images:
        if img.png is None:
            left = ws.cell(row=row + 1, column=col, value=f"[Image not included: {img.alt or img.src}]")
            left.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        else:
            y_px = _place_in_cell(ws, row + 1, col, img, y_px, left_chars * PX_PER_CHAR,
                                  draw=layout.pictures)
    _set_min_row_height(ws, row + 1, y_px * 0.75)  # pixels to points


def _write_table(ws, row: int, table: TableBlock, layout: _Layout) -> int:
    if table.caption:
        row = _write_text_row(ws, row,
                              TextBlock(table.caption, Style(bold=True)), layout)
    top = row
    grid = _table_grid(table)
    for cell in table.cells:
        r0, r1, c0, c1 = _cell_box(grid, cell)
        r, r_end = top + r0, top + r1           # 1-based sheet rows
        c, c_end = c0 + 1, c1 + 1               # 1-based sheet columns
        fill = None
        if cell.style.bg:
            fill = PatternFill(fill_type="solid", start_color=cell.style.bg,
                               end_color=cell.style.bg)
        if cell.stat:
            _write_stat_box(ws, r, c, cell, fill, layout)
            continue
        # Style every grid position first, then merge (merging replaces the
        # non-anchor cells with read-only placeholders).
        for rr in range(r, r_end + 1):
            for cc in range(c, c_end + 1):
                target = ws.cell(row=rr, column=cc)
                if layout.borders:
                    target.border = BORDER
                if fill:
                    target.fill = fill
        if r_end > r or c_end > c:
            ws.merge_cells(start_row=r, start_column=c, end_row=r_end, end_column=c_end)

        # Pictures that failed to download are noted as text.
        lines = list(cell.lines) + [f"[Image not included: {i.alt or i.src}]"
                                    for i in cell.images if i.png is None]
        anchor = ws.cell(row=r, column=c)
        anchor.value = "\n".join(lines) if lines else None
        if cell.runs:
            pieces: list = []
            for k, line in enumerate(cell.runs):
                if k:
                    pieces.append(("\n", cell.style))
                pieces.extend(line)
            for img in cell.images:  # keep the same "not included" notes as the plain text
                if img.png is None:
                    pieces.append(("\n", cell.style))
                    pieces.append((f"[Image not included: {img.alt or img.src}]", cell.style))
            rich = _rich_value(pieces, cell.style)
            if rich is not None:
                anchor.value = rich
        anchor.font = _font(cell.style, cell.style.size or 11)
        anchor.alignment = Alignment(wrap_text=True, vertical="top",
                                     horizontal=cell.style.align or "left")

        chars = layout.chars_across(c0, c1 - c0 + 1)
        text_lines, size = 0, cell.style.size or 11
        if lines:
            text_lines, biggest = 0, size
            for k, ln in enumerate(lines):
                if cell.runs and k < len(cell.runs) and cell.runs[k]:
                    pieces = [(t, st.size or 11) for t, st in cell.runs[k]]
                else:
                    pieces = [(ln, size)]
                n, big = _layout_lines(pieces, chars)
                text_lines += n
                biggest = max(biggest, big)
            size = biggest
            if r_end == r:
                _set_height(ws, r, text_lines, size)
            else:  # a cell over several rows: the rows together must hold its text
                needed = text_lines * LINE_HEIGHT * size / 11
                have = sum(ws.row_dimensions[rr].height or LINE_HEIGHT for rr in range(r, r_end + 1))
                if needed > have:
                    extra = needed - have
                    ws.row_dimensions[r_end].height = (ws.row_dimensions[r_end].height or LINE_HEIGHT) + extra

        # Pictures go in the cell below any text, and the row grows to hold them.
        pictures = [i for i in cell.images if i.png is not None]
        if pictures:
            width_px = chars * PX_PER_CHAR
            y_px = text_lines * PX_PER_ROW * size / 11 + (4 if lines else 0)
            for img in pictures:
                y_px = _place_in_cell(ws, r, c, img, y_px, width_px, draw=layout.pictures)
            _set_min_row_height(ws, r_end, y_px * 0.75)  # pixels to points
    return top + grid.rows


def _write_image(ws, row: int, block: ImageBlock, layout: _Layout) -> int:
    if block.png is None:
        note = TextBlock(f"[Image not included: {block.alt or block.src}]",
                         Style(italic=True, color="666666"))
        return _write_text_row(ws, row, note, layout)

    # Shrink to fit the sheet width if needed, keeping the aspect ratio.
    text_px = layout.chars_across(0, layout.span) * PX_PER_CHAR
    scale = min(1.0, text_px / block.px_width)
    xl = XLImage(io.BytesIO(block.png))
    xl.width = max(1, round(block.px_width * scale))
    xl.height = max(1, round(block.px_height * scale))
    if layout.pictures:
        ws.add_image(xl, f"A{row}")
    return row + math.ceil(xl.height / PX_PER_ROW) + 1


@dataclass
class _Grid:
    col_start: dict   # table column -> first sheet column (0-based)
    row_start: dict   # table row -> first sheet row offset
    cols: int         # sheet columns the table needs
    rows: int
    split: set        # table columns that hold stat boxes (two sheet columns each)
    stat_rows: set    # table rows that hold stat boxes (two sheet rows each)


def _table_grid(table: TableBlock) -> _Grid:
    """Maps the table's grid onto the sheet: each stat box column becomes two sheet columns,
    and each row with a stat box becomes two sheet rows (label on top, picture and value below)."""
    split = {cell.col for cell in table.cells if cell.stat}
    stat_rows = {cell.row for cell in table.cells if cell.stat}
    ncols = max([table.ncols] + [cell.col + cell.colspan for cell in table.cells])
    nrows = max([table.nrows] + [cell.row + cell.rowspan for cell in table.cells])
    col_start, x = {}, 0
    for c in range(ncols):
        col_start[c] = x
        x += 2 if c in split else 1
    row_start, y = {}, 0
    for r in range(nrows):
        row_start[r] = y
        y += 2 if r in stat_rows else 1
    return _Grid(col_start, row_start, x, y, split, stat_rows)


def _cell_box(grid: _Grid, cell: Cell) -> tuple[int, int, int, int]:
    """Sheet box (first row, last row, first column, last column), 0-based and inclusive."""
    c_last = cell.col + cell.colspan - 1
    r_last = cell.row + cell.rowspan - 1
    c0 = grid.col_start[cell.col]
    c1 = grid.col_start[c_last] + (2 if c_last in grid.split else 1) - 1
    r0 = grid.row_start[cell.row]
    r1 = grid.row_start[r_last] + (2 if r_last in grid.stat_rows else 1) - 1
    return r0, r1, c0, c1


# ---------------------------------------------------------------- datacards grid
# The Datacards sheet is laid out as cards, as the Visionary sheet is: the name (16pt), the flavour (11pt), then the
# stats: a row of labels (12pt, APL in A, MOVE in D, SAVE in G, WOUNDS in J) with each value (20pt and up) under its
# label, one column to the right. The weapons have ATK, HIT, DMG and WR in E to H, the name in A. Then the abilities
# (14pt names, 11pt text) and the keywords (11pt). RulesForge reads the sheet back in this layout.
CARD_WIDTHS = {0: 34, 1: 8, 2: 3, 3: 10, 4: 10, 5: 10, 6: 10, 7: 34, 8: 3, 9: 10, 10: 10}   # 0-based columns
CARD_WEAPON_COLUMNS = {"ATK": 5, "HIT": 6, "DMG": 7, "WR": 8}                          # 1-based: E to H
CARD_WR_COLUMN = 8


def _is_stat_strip(table: TableBlock) -> bool:
    """A row of stat boxes: each box has a short label line and then its value. The parse-time `cell.stat`
    flag (see parse_html) is the authoritative signal and is checked first, since a stat label commonly
    renders under the kept-size floor and so can vanish by the time this runs, leaving a 1-line cell that
    the old line-count check alone would miss. That line-count check is kept as a fallback for a table
    where `.stat` was never set (e.g. no image was present at parse time to trigger it)."""
    if not table.cells:
        return False
    if all(c.stat for c in table.cells):
        return True
    return all(len(c.lines) == 2 and len(c.lines[0].strip()) <= 12 for c in table.cells)


def _is_weapon_table(table: TableBlock) -> bool:
    return any(c.lines and c.lines[0].strip().upper() == "ATK" for c in table.cells)


def _is_card_name(blocks: list, i: int) -> bool:
    """A card's own name has no distinct font size of its own on a real page (unlike a chapter or section
    heading), so the only reliable signal is structural: it is the text that sits just before the card's
    stat row, with at most one flavour line between them."""
    block = blocks[i]
    if not isinstance(block, TextBlock) or not block.text.strip():
        return False
    for j in range(i + 1, min(i + 3, len(blocks))):
        nxt = blocks[j]
        if isinstance(nxt, TableBlock):
            return _is_stat_strip(nxt)
        if not isinstance(nxt, TextBlock):
            return False
    return False


def _all_pieces(cell: Cell) -> list:
    """Every line of a table cell as one list of [(text, Style)] pieces, lines separated by a space."""
    out: list = []
    for index, line in enumerate(_cell_lines(cell)):
        if index:
            out.append((" ", Style()))
        out.extend(line)
    return out


def _put(ws, row: int, col: int, pieces: list, size: float) -> None:
    """Writes pieces at (row, col). Struck-through and orange pieces keep their formatting (rich text when they
    differ from the rest); nothing is dropped, so the struck text stays in the workbook for RulesForge to skip."""
    pieces = [(text, st) for text, st in pieces if text]
    if not pieces:
        return
    base = Style(size=size)
    value = _rich_value(pieces, base)
    ws.cell(row, col, value if value is not None else "".join(text for text, _ in pieces)).font = _font(base, size)


def _write_card_stats(ws, row: int, table: TableBlock) -> int:
    value_sizes = []
    for i, cell in enumerate(sorted(table.cells, key=lambda c: c.col)):
        label_col = 1 + 3 * i   # 1-based: A, D, G, J
        label, value = _cell_lines(cell)[0], _cell_lines(cell)[1]
        label_size = _eff_size(_largest(label))
        value_size = _eff_size(_largest(value))
        _put(ws, row, label_col, label, label_size)
        _put(ws, row + 1, label_col + 1, value, value_size)
        value_sizes.append(value_size)
    _set_min_row_height(ws, row + 1, max(value_sizes) * 1.3)
    return row + 2


def _write_card_weapons(ws, row: int, table: TableBlock) -> int:
    header_row = next(c.row for c in table.cells if c.lines and c.lines[0].strip().upper() == "ATK")
    names = {c.col: c.lines[0].strip().upper() for c in table.cells
             if c.row == header_row and c.lines and c.lines[0].strip().upper() in CARD_WEAPON_COLUMNS}
    for col_index, name in names.items():
        _put(ws, row, CARD_WEAPON_COLUMNS[name], [(name, Style())], 11.0)
    row += 1
    for body_row in sorted({c.row for c in table.cells if c.row > header_row}):
        cells = sorted((c for c in table.cells if c.row == body_row), key=lambda c: c.col)
        wr: list = []   # the WR column, plus any text outside the header columns
        for cell in cells:
            pieces = _all_pieces(cell)
            if not "".join(text for text, _ in pieces).strip():
                continue
            if cell is cells[0]:
                _put(ws, row, 1, pieces, 11.0)               # the weapon's name, in A
            elif names.get(cell.col) in (None, "WR"):
                wr.extend(([(" ", Style())] if wr else []) + pieces)
            else:
                _put(ws, row, CARD_WEAPON_COLUMNS[names[cell.col]], pieces, 11.0)
        if wr:
            _put(ws, row, CARD_WR_COLUMN, wr, 11.0)
            _set_height(ws, row, max(1, math.ceil(len("".join(t for t, _ in wr)) / CARD_WIDTHS[7])), 11)
        row += 1
    return row


# ---------------------------------------------------------------- datacard JSON (RulesForge rendering)
# RulesForge already renders a full Kill Team datacard - stat tiles, a weapon table, orange AP-cost action
# bars, a keywords footer - from one line of text: "[datacard: <url-encoded JSON>]" (see 40k-gameforge's
# js/text.js cardOf/cardLine and js/card-templates.js killTeamCard). That pipeline was built for PDF Studio
# imports and needs no change at all; this converter just needs to speak its language. card_line below
# builds that one line per operative; _write_datacards_sheet lays the whole sheet out around it.
STAT_LABELS = ("APL", "MOVE", "SAVE", "WOUNDS")
CARD_WEAPON_KEYS = {"ATK": "a", "HIT": "h", "DMG": "d", "WR": "w"}
# A size no CHAPTER_BANDS entry matches (see 40k-gameforge's js/rules-doc.js: part 15.5-17.5, header
# 13.5-14.5, body 11-12.5) - the human-readable field-by-field grid is written at this size so a person
# opening the workbook can read and edit every field, while RulesForge's own chapter reader silently skips
# it as unmatched by any band, the same way it already skips the repeated 18pt chapter-heading line. Only
# the one body-sized (11pt) [datacard: ...] line per card is ever read as this sheet's actual content.
CARD_GRID_SIZE = 10.0
# An ability's own name is read far more than the rest of the grid, so it's written larger - but still
# landing in the gap between the body band (which ends at 12.5) and the header band (which starts at
# 13.5), same reasoning as CARD_GRID_SIZE above: big enough to read comfortably, never 11-12.5 or
# 13.5-14.5, so it stays just as invisible to RulesForge's own chapter reader.
ABILITY_NAME_SIZE = 13.0
_AP_ACTION_RE = re.compile(r"^(.*?[A-Za-z])\s*(\d+)\s*AP$", re.I)
_ABILITY_NAME_RE = re.compile(r"^[•\-]?\s*([A-Z][\w' -]{1,40}):\s+(.+)$")


def _joined_cell(cell: Cell) -> str:
    return " ".join(ln.strip() for ln in cell.lines if ln and ln.strip())


def _split_datacards(blocks: list) -> list[list]:
    """Groups a Datacards section's blocks into one list per operative. Each operative's stat row (see
    _is_stat_strip) is the one unambiguous anchor in the section - unlike the name above it, or whatever
    non-fixed mix of abilities follows, a stat row always looks the same. A card starts at most two blocks
    before its own stat row - its name, and optionally one flavour line under it (the same "name, then at
    most one flavour line" shape _build_card and _datacard_layout both already assume) - never further
    back than that, so the previous card's own trailing ability or keyword text (itself just more
    TextBlocks, with nothing to tell it apart from a name by looking at it alone) is never pulled in."""
    anchors = [i for i, b in enumerate(blocks) if isinstance(b, TableBlock) and _is_stat_strip(b)]
    starts = []
    for anchor in anchors:
        start = anchor
        for back in (1, 2):
            i = anchor - back
            if i < 0 or not (isinstance(blocks[i], TextBlock) and blocks[i].text.strip()):
                break
            start = i
        starts.append(start)
    return [blocks[s:(starts[k + 1] if k + 1 < len(starts) else len(blocks))] for k, s in enumerate(starts)]


def _extract_weapons(table: TableBlock) -> list[dict]:
    """Mirrors _write_card_weapons' own field-matching exactly (same header lookup, same "first cell in
    the row is the name" rule), so this never disagrees with what a human reviewing the sheet's own
    weapon table would see - it just collects the same fields into a dict instead of writing cells."""
    header_row = next((c.row for c in table.cells if c.lines and c.lines[0].strip().upper() == "ATK"), None)
    if header_row is None:
        return []
    names = {c.col: c.lines[0].strip().upper() for c in table.cells
             if c.row == header_row and c.lines and c.lines[0].strip().upper() in CARD_WEAPON_COLUMNS}
    weapons: list[dict] = []
    for body_row in sorted({c.row for c in table.cells if c.row > header_row}):
        cells = sorted((c for c in table.cells if c.row == body_row), key=lambda c: c.col)
        if not cells:
            continue
        entry: dict = {}
        wr: list[str] = []
        for cell in cells:
            text = _joined_cell(cell)
            if not text:
                continue
            if cell is cells[0]:
                entry["n"] = text
            elif names.get(cell.col) in (None, "WR"):
                wr.append(text)
            else:
                entry[CARD_WEAPON_KEYS[names[cell.col]]] = text
        if wr:
            entry["w"] = " ".join(wr)
        if entry.get("n") and not any(k in entry for k in ("a", "h", "d")) and not weapons:
            weapons.append(entry)
        elif entry.get("n") and not any(k in entry for k in ("a", "h", "d")):
            weapons.append(entry)          # a fresh name-only row: a new weapon starts here
        elif weapons and "n" not in entry:
            weapons[-1].update(entry)      # this row is the previous weapon's own stats
        elif entry:
            weapons.append(entry)
    return weapons


def _build_card(blocks: list) -> dict | None:
    """One operative's full card, in exactly the shape 40k-gameforge's killTeamCard expects: {name, type,
    flavour, stats: [[label, value]], weapons: [{n,a,h,d,w}], abilities: [{n?, ap?, t}], keywords, base}.
    A section with nothing in it is simply left out of the dict (killTeamCard already renders only the
    sections it's given), rather than written as an empty placeholder."""
    stat_i = next((i for i, b in enumerate(blocks) if isinstance(b, TableBlock) and _is_stat_strip(b)), None)
    if stat_i is None:
        return None
    name_blocks = [b for b in blocks[:stat_i] if isinstance(b, TextBlock) and b.text.strip()]
    if not name_blocks:
        return None
    name = name_blocks[0].text.strip()
    flavour = "\n".join(b.text.strip() for b in name_blocks[1:])

    stats_table = blocks[stat_i]
    # The value is always the cell's last line - whether or not its label line (first) survived font-size
    # filtering (see kill_team_size) or was ever real text at all (wahapedia's own icon images carry the
    # label on the real site, so there's often no label text to find there in the first place).
    values = [(c.lines[-1].strip() if c.lines else "") for c in sorted(stats_table.cells, key=lambda c: c.col)]
    stats = [[label, value] for label, value in zip(STAT_LABELS, values)]

    rest = blocks[stat_i + 1:]
    weapons: list[dict] = []
    ri = 0
    if ri < len(rest) and isinstance(rest[ri], TableBlock) and _is_weapon_table(rest[ri]):
        weapons = _extract_weapons(rest[ri])
        ri += 1

    abilities: list[dict] = []
    keywords = ""
    base = ""
    current: dict | None = None
    for block in rest[ri:]:
        if isinstance(block, TableBlock):
            current = None
            cells = sorted(block.cells, key=lambda c: c.col)
            if cells:
                keywords = _joined_cell(cells[0])
                if len(cells) > 1:
                    base = _joined_cell(cells[1])
            continue
        if not isinstance(block, TextBlock):
            continue
        text = block.text.strip()
        if not text:
            continue
        if _is_all_caps(text) and "," in text:
            # The keywords line - wahapedia marks this up as a one-row, two-cell table on a real page (its
            # TableBlock branch above), but it can also arrive as a plain ALL-CAPS, comma-joined line, so
            # both are recognised here rather than assuming a table.
            current = None
            keywords = text
            continue
        ap_match = _AP_ACTION_RE.match(text)
        if ap_match:
            action_name = ap_match.group(1).strip()
            if _is_all_caps(action_name):
                action_name = _title_cased(action_name)
            current = {"n": action_name, "ap": int(ap_match.group(2)), "t": ""}
            abilities.append(current)
            continue
        name_match = _ABILITY_NAME_RE.match(text)
        if name_match:
            current = {"n": name_match.group(1).strip(), "t": name_match.group(2).strip()}
            abilities.append(current)
            continue
        if current is not None:
            # A plain continuation line of whichever ability is open - named or AP-costed alike, a card's
            # ability text is commonly more than one paragraph (see the real Nemesis Claw workbook).
            current["t"] = f"{current['t']} {text}".strip()
        else:
            current = {"t": text}
            abilities.append(current)

    card: dict = {"name": name, "type": "Operative"}
    if flavour:
        card["flavour"] = flavour
    if any(v for _, v in stats):
        card["stats"] = stats
    if weapons:
        card["weapons"] = weapons
    if abilities:
        card["abilities"] = abilities
    if keywords:
        card["keywords"] = keywords
    if base:
        card["base"] = base
    return card


def card_line(card: dict) -> str:
    """The one line of text RulesForge reads as a full card - matches 40k-gameforge's js/text.js cardLine
    exactly: encodeURIComponent(JSON.stringify(card)).replace(/\\*/g, "%2A"). Verified byte-for-byte against
    the real JS function before this was wired in."""
    payload = json.dumps(card, ensure_ascii=False, separators=(",", ":"))
    encoded = quote(payload, safe="!'()")
    return f"[datacard: {encoded}]"


def _write_card_field(ws, row: int, label: str, value: str) -> int:
    """One labelled field of the human-readable grid, at CARD_GRID_SIZE so RulesForge's own chapter
    reader skips it - label in column A, value in column B, blank value cell left in place (not skipped)
    when there's nothing to put there, so every card reads as the same shape in the workbook."""
    ws.cell(row, 1, label).font = _font(Style(bold=True, size=CARD_GRID_SIZE), CARD_GRID_SIZE)
    if value:
        ws.cell(row, 2, value).font = _font(Style(size=CARD_GRID_SIZE), CARD_GRID_SIZE)
    return row + 1


def _write_ability_field(ws, row: int, index: int, ability: dict) -> int:
    """An ability's own row: its label ("Ability N") in column A as usual, its name in column B at
    ABILITY_NAME_SIZE (bigger, easier to read than the rest of the grid), and - the one field in this
    whole grid split across three columns rather than two - its AP cost, when it has one, in column C
    of that same row rather than folded into the name ("Pin Down (1AP)"), so the name and its cost are
    each their own cell."""
    ws.cell(row, 1, f"Ability {index + 1}").font = _font(Style(bold=True, size=CARD_GRID_SIZE), CARD_GRID_SIZE)
    name = ability.get("n", "")
    if name:
        ws.cell(row, 2, name).font = _font(Style(bold=True, size=ABILITY_NAME_SIZE), ABILITY_NAME_SIZE)
    if ability.get("ap") is not None:
        ws.cell(row, 3, f"{ability['ap']}AP").font = _font(Style(size=ABILITY_NAME_SIZE), ABILITY_NAME_SIZE)
    return row + 1


MAX_CARD_WEAPON_SLOTS = 6
MAX_CARD_ABILITY_SLOTS = 8


def _write_datacard(ws, row: int, card: dict, layout: _Layout) -> int:
    """One operative, written three times: a plain 14pt heading with just its name (so RulesForge's chapter
    reader - which only ever looks at font size, never at the [datacard: ...] line's own JSON - recognises
    this as the start of a new, distinctly-titled section instead of folding every operative into one
    untitled, chapter-named blob), then a fixed, human-readable grid (every field has its own row, reserved
    whether or not this card uses it, so every card in the sheet reads the same shape - blank where the
    operative simply has no 3rd weapon or 5th ability, same as the live page would show nothing there
    either), then the one [datacard: ...] line RulesForge actually renders from."""
    row = _write_text_row(ws, row, TextBlock(card.get("name", ""), Style(bold=True, size=14.0)), layout)
    row = _write_card_field(ws, row, "Name", card.get("name", ""))
    row = _write_card_field(ws, row, "Flavour", card.get("flavour", ""))
    for label, value in card.get("stats", [[l, ""] for l in STAT_LABELS]):
        row = _write_card_field(ws, row, label, value)
    weapons = card.get("weapons", [])
    for i in range(MAX_CARD_WEAPON_SLOTS):
        w = weapons[i] if i < len(weapons) else {}
        row = _write_card_field(ws, row, f"Weapon {i + 1}", w.get("n", ""))
        row = _write_card_field(ws, row, f"  ATK/HIT/DMG", "/".join(w[k] for k in ("a", "h", "d") if k in w))
        row = _write_card_field(ws, row, "  WR", w.get("w", ""))
    abilities = card.get("abilities", [])
    for i in range(MAX_CARD_ABILITY_SLOTS):
        a = abilities[i] if i < len(abilities) else {}
        row = _write_ability_field(ws, row, i, a)
        row = _write_card_field(ws, row, "  Text", a.get("t", ""))
    row = _write_card_field(ws, row, "Keywords", card.get("keywords", ""))
    row = _write_card_field(ws, row, "Base", card.get("base", ""))
    row += 1  # a blank row of breathing room before the machine line
    ws.cell(row, 1, card_line(card)).font = _font(Style(size=11.0), 11.0)
    row += 2  # a blank row between cards
    return row


def _write_datacards_sheet(ws, blocks: list, layout: _Layout) -> None:
    """Replaces the generic per-block dispatch for a whole Datacards sheet: splits it into per-operative
    cards (_split_datacards) and writes each one as its own fixed grid plus [datacard: ...] line
    (_write_datacard). A block before the first card's own stat row (the "Datacards" chapter word itself,
    any lead-in text) is written plainly, same as any other sheet, first."""
    first_anchor = next((i for i, b in enumerate(blocks) if isinstance(b, TableBlock) and _is_stat_strip(b)), None)
    # Find where the first card's own name starts (so the chapter word above it still gets a normal row),
    # by walking back from the first stat row over the contiguous run of non-empty text right before it -
    # stopping at the "Datacards" chapter word itself (18pt), which stays lead-in, not part of a card.
    first_name = None
    if first_anchor is not None:
        for i in range(first_anchor - 1, -1, -1):
            b = blocks[i]
            if isinstance(b, TextBlock) and b.text.strip() and not _is_chapter_heading(b):
                first_name = i
            else:
                break
    lead_in = blocks[:first_name] if first_name is not None else blocks
    row = 1
    for block in lead_in:
        if isinstance(block, TextBlock):
            row = _write_text_row(ws, row, block, layout)
    if first_name is not None:
        row += 1
        for card in _split_datacards(blocks[first_name:]):
            built = _build_card(card)
            if built:
                row = _write_datacard(ws, row, built, layout)


def write_sheet(ws, blocks: list, heading: str, url: str, borders: bool = True,
                pictures: bool = True, cards: bool = False, cards_from: int | None = None) -> None:
    """cards: the whole sheet is a Datacards sheet. cards_from: only the blocks from this index on are cards
    (the Datacards section of a whole-page sheet)."""
    tables = [b for b in blocks if isinstance(b, TableBlock)]
    grids = {id(t): _table_grid(t) for t in tables}

    # Pass 1: column widths from table content, so text rows can span the sheet.
    widths: dict[int, float] = {}
    for table in tables:
        grid = grids[id(table)]
        for cell in table.cells:
            if cell.stat:
                label = cell.lines[0] if cell.lines else ""
                value = cell.lines[1] if len(cell.lines) > 1 else ""
                label_need = min(max(len(label) * 1.1 + 2, MIN_COL_WIDTH), MAX_COL_WIDTH)
                value_need = max(len(value) * 1.1 + 2, MIN_COL_WIDTH)
                first = grid.col_start[cell.col]
                widths[first] = max(widths.get(first, 0), STAT_PICTURE_WIDTH)
                widths[first + 1] = max(widths.get(first + 1, 0),
                                        value_need, label_need - STAT_PICTURE_WIDTH)
                continue
            if cell.colspan != 1 or not cell.lines:
                continue
            longest = max(len(ln) for ln in cell.lines)
            need = min(max(longest * 1.1 + 2, MIN_COL_WIDTH), MAX_COL_WIDTH)
            first = grid.col_start[cell.col]
            widths[first] = max(widths.get(first, 0), need)

    if cards:
        # _write_datacards_sheet's own fixed grid: a label, its value, and (an ability's AP cost only) a
        # third, narrow column.
        widths = {0: 22, 1: 70, 2: 10}
    required = 3 if cards else max([1] + [grids[id(t)].cols for t in tables])
    span = required + EXTRA_COLUMNS
    for c in range(span):
        ws.column_dimensions[get_column_letter(c + 1)].width = widths.get(c, DEFAULT_COL_WIDTH)
    layout = _Layout(span=span, widths=widths, borders=borders, pictures=pictures)
    ws.sheet_view.showGridLines = True  # keep Excel's cell grid visible

    if cards:
        _write_datacards_sheet(ws, blocks, layout)
        return

    # Pass 2: write rows in document order.
    row = 1
    if heading:
        row = _write_text_row(ws, row, TextBlock(heading, Style(bold=True, size=14)), layout)
    if url:
        row = _write_text_row(ws, row, TextBlock(url, Style(italic=True, color="666666")), layout)
    if heading or url:
        row += 1  # a blank row under the heading and the URL

    prev_kind = None
    prev_block = None
    for index, block in enumerate(blocks):
        if isinstance(block, TableBlock):
            kind = "table"
        elif isinstance(block, ImageBlock):
            kind = "image"
        else:
            kind = "text"
        in_cards = cards or (cards_from is not None and index >= cards_from)
        stat_under_name = in_cards and kind == "table" and prev_kind == "text" and _is_stat_strip(block)
        if prev_kind and (prev_kind != "text" or kind != "text") and not stat_under_name:
            row += 1  # breathing room around tables and images (the card's stat labels sit right under its name)
        if in_cards and kind == "text" and prev_kind and _is_card_name(blocks, index) \
                and not (isinstance(prev_block, TextBlock) and _is_chapter_heading(prev_block)):
            row += 1  # a blank row between cards (not between the Datacards word and the first card)
        if kind == "text":
            row = _write_text_row(ws, row, block, layout)
        elif kind == "table" and in_cards and _is_stat_strip(block):
            row = _write_card_stats(ws, row, block)
        elif kind == "table" and in_cards and _is_weapon_table(block):
            row = _write_card_weapons(ws, row, block)
        elif kind == "table":
            row = _write_table(ws, row, block, layout)
        else:
            row = _write_image(ws, row, block, layout)
        prev_kind = kind
        prev_block = block

    if not blocks:
        _write_text_row(ws, row, TextBlock("No readable text or tables were found on this page."), layout)
        row += 1


def _sheet_name(wb: Workbook, label: str, suffix: str = "") -> str:
    """Valid, unique sheet name (max 31 chars). The suffix is kept when the label is cut."""
    clean = re.sub(r"[\\/*?:\[\]]", "-", label).strip() or "Sheet"
    base = clean[: 31 - len(suffix)] + suffix
    existing = {name.lower() for name in wb.sheetnames}
    name, n = base, 2
    while name.lower() in existing:
        extra = f" ({n})"
        name = clean[: 31 - len(suffix) - len(extra)] + extra + suffix
        n += 1
    return name


# ---------------------------------------------------------------- size sheets
def _eff_size(style: Style | None) -> float:
    """Font size of text in this style; text without a size is 11pt."""
    return float(style.size) if style is not None and style.size else 11.0


def _cell_lines(cell: Cell) -> list[list]:
    """Each line of a table cell as [(text, Style)] pieces."""
    if cell.runs:
        return cell.runs
    return [[(ln, cell.style)] for ln in cell.lines]


def workbook_path(out_path: str) -> str:
    """The workbook named exactly after the chosen file. For "rules" layout, the one workbook. For
    a Kill Team layout, the sheets split_kill_team divides the page into - "<Name>", "Faction
    Rules", "Datacards" and the like - see raw_workbook_path for the other, "_output" file."""
    return os.path.splitext(out_path)[0] + ".xlsx"


def raw_workbook_path(out_path: str) -> str:
    """Kill Team layout only: the workbook holding "Original Output" and "Adjusted Output", named
    after the chosen file with "_output" added. See workbook_path for the other file."""
    return os.path.splitext(out_path)[0] + "_output.xlsx"


def kill_team_delivery_path(out_path: str) -> str:
    """Kill Team layout only: where workbook_path's file actually lands - inside its own folder (see
    convert_sources), named after the chosen file, holding just that workbook and its images/ folder
    (nothing else - not the raw "_output" workbook, not any saved HTML/CSS), so the whole folder is
    one self-contained piece a volunteer can drop straight into a RulesForge Game Pack's incoming/."""
    plain = workbook_path(out_path)
    folder = _delivery_folder_name(os.path.splitext(os.path.basename(plain))[0])
    return os.path.join(os.path.dirname(plain) or ".", folder, os.path.basename(plain))


# ---------------------------------------------------------------- unstyled workbook
# The chapter sheets are plain: each line keeps its text, font size, bold and italic. Words that are orange on the
# page stay orange. Fills, borders, other colours and pictures are not written on them.
#   "kill_teams": sheet 1 "Original Output" holds the whole page as it is styled. Sheet 2 "Adjusted Output" is the
#                 whole page unstyled, with the sizes changed. Then the page is split into sheets (split_kill_team):
#                 "<Name>" (the kill team itself, named for its own title - Operatives, Archetype and
#                 Marker/Token Guide stay here too), "Faction Rules" (the Ploys and Faction Equipment that
#                 follow it on the page stay on this sheet too, rather than splitting further), and
#                 "Datacards". Each line gets the size of its part of the book (kill_team_size).
#   "rules":     one sheet per page, with the page's own font sizes.
LAYOUTS = ("kill_teams", "rules", "factions", "core_rules")
CONTENTS_HEADING = "contents"

# Headings whose whole section is site chrome, not rules text, and so is cut from Adjusted Output:
# the "Contents" quick-nav box, and the "Books" revision-history box (publication metadata - which
# book(s) a kill team appeared in, and when - the same shape on every kill team page). Each is cut
# from its own heading up to (not including) the next real heading tag, in _trim_to_page_body.
SKIP_SECTION_HEADINGS = {CONTENTS_HEADING, "books"}

# Kill Team pages: section headings that start a sheet of their own, matched wherever they appear.
# (sheet name, heading pattern, drop the heading line, the Datacards sheet: a card grid, stat numbers of 20pt and up kept)
# On a real page these are all the same tag (h2, 16pt) as other sections that do NOT get their own sheet
# (Operatives, Archetype, Marker/Token Guide, and - here - the Ploys and Faction Equipment, which stay
# on whichever sheet is already open, Faction Rules, when they follow it) - only their text, matched
# here, tells the three that do apart.
KILL_TEAM_SHEETS = (
    ("Faction Rules", re.compile(r"^Faction Rules$", re.I), False, False),
    ("Datacards", re.compile(r"^Datacards$", re.I), False, True),
)

# wahapedia's FAQ box renders each entry's "Q:"/"A:" labels - plain table cells, <td class="faq_Q">/
# <td class="faq_A">, no heading tag at all - at the same large tier as the page's main section
# headings, one tier above where they read best (matching the per-team sub-heading that used to sit
# between them, now dropped as redundant - see _drop_redundant_title_headings). Neither the
# heading-tag override nor plain CSS size would catch this (they're not headings, so there's no tag
# to trust, and their rendered size is the big one, not the small one), so they're matched by their
# fixed, site-wide text and pinned down a tier instead. "FAQ" itself is a real heading (an <h2>) and
# is left to size by its own tag, like any other section heading.
FAQ_LABELS = {"q:", "a:"}
FAQ_LABEL_SIZE = 14.0

# Two of KILL_TEAM_SHEETS' own section headings - "Faction Rules" and "Datacards" - open what is really a
# sub-book of its own on the delivered sheet (every Ploys/Equipment line, or every card, that follows), not
# just one more h2 section like Operatives or Marker/Token Guide. On a real page they render at the same h2
# tag/size as those, so they're bumped here, same as FAQ_LABELS above, from that ordinary tier (16pt) up to
# the page-title tier (18pt) - matching how RulesForge's own chapterRulesFromWorkbook (js/rules-doc.js) reads
# a workbook's chapter from its first sheet and looks to each later sheet's own name for what nests under it.
KILL_TEAM_CHAPTER_HEADINGS = {"faction rules", "datacards"}
KILL_TEAM_CHAPTER_HEADING_SIZE = 18.0

# wahapedia's own CSS class names for structural pieces of a kill team page, confirmed against the
# live site (inspected on the Nemesis Claw page). Kept separate from the heuristics above - which
# go by rendered size, heading tag and fixed text, and work for a page from anywhere - because these
# only mean anything on wahapedia.ru: a class name is a much more direct, stable signal than
# reverse-engineering it from a rendered size, but it's only available when the source really is
# wahapedia. Add to this as more of its markup is confirmed on other pages.
#   class name -> the pt size it should always resolve to, regardless of what the page's own
#   (em-relative) CSS computes for it.
WAHAPEDIA_CLASS_SIZES: dict[str, float] = {
    "faq_Q": FAQ_LABEL_SIZE,   # the FAQ box's "Q:" label
    "faq_A": FAQ_LABEL_SIZE,   # the FAQ box's "A:" label
}


def wahapedia_override_css() -> str:
    """A small stylesheet of wahapedia's own classes pinned to the sizes this converter expects,
    added after the page's own stylesheets (and marked !important) so it wins regardless of the
    page's own cascade. Used only when the source is explicitly set to Wahapedia."""
    return "\n".join(f".{cls} {{ font-size: {pt}pt !important; }}"
                     for cls, pt in WAHAPEDIA_CLASS_SIZES.items())


def kill_team_size(size: float) -> float | None:
    """The size a line gets in a Kill Team workbook, or None when the line is left out.
    18 chapter, 16 subchapter, 14 section header, 12 section text, 11 italic fluff.
    Below 11pt (contents links, footers) and 20pt and up (large stat numbers, Datacards, not converted yet) are left out."""
    if size >= 20:
        return None
    if size >= 17.5:
        return 18.0
    if size >= 15.5:
        return 16.0
    if size >= 13.5:
        return 14.0
    if size >= 11.5:
        return 12.0
    if size >= 11:
        return 11.0
    return None


def keep_size(size: float) -> float | None:
    """The "rules" layout keeps the page's own sizes."""
    return size


def is_orange(color: str | None) -> bool:
    """True for an orange hex colour (RRGGBB): red is the strongest channel and the hue is 15 to 50 degrees."""
    if not color or len(color) != 6:
        return False
    r, g, b = (int(color[i:i + 2], 16) for i in (0, 2, 4))
    hi, lo = max(r, g, b), min(r, g, b)
    if r != hi or hi < 150 or hi - lo < 90:
        return False
    hue = 60 * ((g - b) / (hi - lo))
    return 15 <= hue <= 50


def _map_style(style: Style, size_for) -> Style | None:
    if size_for is _page_size and style.heading_rank is not None:
        # A heading is bucketed by which tag it is (h1 -> 18, h2 -> 16, h3 -> 14, ...), not by
        # the size the page's CSS happens to render it at: the same tag can come out at wildly
        # different sizes across sections of one page (a wahapedia chapter title renders at
        # 28pt, an ability name's heading at 16.8pt), and only the tag is a reliable signal for
        # which tier it belongs on. _page_size's own "keep large numbers as-is" branch is for
        # non-heading stat values (a WOUNDS figure, say), so it's skipped here entirely.
        size = style.heading_rank
    else:
        size = size_for(_eff_size(style))
    if size is None:
        return None
    return Style(bold=style.bold, italic=style.italic, size=size, strike=style.strike,
                 color=style.color if is_orange(style.color) else None)


def _map_pieces(pieces: list, size_for) -> list:
    """[(text, Style)] with the size mapped; pieces that are left out are dropped."""
    out = []
    for text, st in pieces:
        mapped = _map_style(st, size_for)
        if mapped is not None and text:
            if size_for is _page_size and text.strip().lower() in FAQ_LABELS:
                mapped = replace(mapped, size=FAQ_LABEL_SIZE)
            elif size_for is _page_size and mapped.size == 16.0 and text.strip().lower() in KILL_TEAM_CHAPTER_HEADINGS:
                mapped = replace(mapped, size=KILL_TEAM_CHAPTER_HEADING_SIZE)
            out.append((text, mapped))
    return out


def _joined(pieces: list) -> str:
    return "".join(text for text, _ in pieces)


def _largest(pieces: list) -> Style:
    return max((st for _, st in pieces), key=lambda st: st.size or 0)


def _with_contents_struck(blocks: list) -> list:
    """The "Contents" heading is struck through, so RulesForge ignores it. The input blocks are not changed."""
    out = []
    for block in blocks:
        if isinstance(block, TextBlock) and block.text.strip().lower() == CONTENTS_HEADING:
            runs = [(text, replace(st, strike=True)) for text, st in block.runs] if block.runs else None
            block = TextBlock(text=block.text, style=replace(block.style, strike=True), indent=block.indent,
                              bullet=block.bullet, runs=runs)
        out.append(block)
    return out


def _trim_to_page_body(blocks: list) -> list:
    """The page as Adjusted Output keeps it, with wahapedia's own site chrome left out:

    - Anything before the page's own chapter heading (18pt, its h1) isn't part of the page's rules text, so it's
      left out - the page title and URL are written separately anyway.
    - The "Contents" quick-nav box near the top, and the "Books" revision-history box further down (see
      SKIP_SECTION_HEADINGS), carry no rules text either. Each is cut out from its own heading up to (not
      including) the next real heading tag - whatever that next section turns out to be named, since not every
      kill team has the same sections around it (an FAQ entry is common but not universal). A heading tag is
      used as the boundary, rather than the size each line happens to render at, because a box's own entries
      (the Contents box's TOC links, mirroring the real headings' text) can render at that same size without
      being heading tags themselves. Strikethrough isn't used as the signal either: it isn't a reliable marker
      of what to cut (it can appear anywhere in a page, or be added by someone editing the workbook afterwards),
      so struck-through text is kept as-is rather than relied on here.

      The two boxes can sit back to back (Contents immediately followed by Books, on a real page), so the
      heading that ends one skip is itself re-checked as the possible start of the next, rather than being
      kept outright just because it closed the previous one.
    """
    start = next((i for i, b in enumerate(blocks) if isinstance(b, TextBlock) and b.style.heading_rank == 18), 0)
    blocks = blocks[start:]
    out = []
    skipping = False
    for block in blocks:
        if isinstance(block, TextBlock):
            if skipping and block.style.heading_rank is not None:
                skipping = False  # a heading tag ends the skip; re-evaluate this block below
            if not skipping and block.text.strip().lower() in SKIP_SECTION_HEADINGS:
                skipping = True
                continue
            if skipping:
                continue
        elif skipping:
            continue  # a table inside the skipped section (the "Show History" revisions list)
        out.append(block)
    return out


def _unstyled_text(block: TextBlock, size_for, drop_contents: bool) -> TextBlock | None:
    had_runs = bool(block.runs)
    pieces = block.runs if had_runs else [(block.text, block.style)]
    mapped = _map_pieces(pieces, size_for)
    text = _joined(mapped)
    if not text.strip():
        return None
    if drop_contents and text.strip().lower() == CONTENTS_HEADING:
        return None
    return TextBlock(text=text, style=_largest(mapped), indent=block.indent, bullet=block.bullet,
                     runs=mapped if had_runs else None)


# A stat strip's labels (APL/MOVE/SAVE/WOUNDS). A wahapedia page sometimes puts a box's label and value in one
# cell (two lines, one cell) and sometimes as two plain table rows (a label row, then a value row) - the page
# looks identical either way, only the markup differs. The two-row shape reads as two separate spreadsheet rows
# once copied over, which breaks a stat line that's meant to be read as one line, so it's folded into the
# one-cell shape (matching the pages that were already marked up that way) when the page is adjusted.
_STAT_ROW_LABELS = {"apl", "move", "save", "wounds"}


def _merge_stat_rows(table: TableBlock) -> TableBlock:
    rows = sorted({c.row for c in table.cells})
    if len(rows) != 2 or table.ncols < 2:
        return table
    top = sorted((c for c in table.cells if c.row == rows[0]), key=lambda c: c.col)
    bottom = sorted((c for c in table.cells if c.row == rows[1]), key=lambda c: c.col)
    if len(top) != table.ncols or len(bottom) != table.ncols:
        return table
    if any(c.rowspan != 1 or c.colspan != 1 for c in top + bottom):
        return table
    labels = {c.lines[0].strip().lower() for c in top if len(c.lines) == 1}
    if labels != _STAT_ROW_LABELS or any(len(c.lines) != 1 for c in bottom):
        return table
    merged = [Cell(row=label_cell.row, col=label_cell.col, rowspan=1, colspan=label_cell.colspan,
                   lines=label_cell.lines + value_cell.lines, style=label_cell.style, images=[],
                   runs=_cell_lines(label_cell) + _cell_lines(value_cell), stat=label_cell.stat)
              for label_cell, value_cell in zip(top, bottom)]
    return TableBlock(caption=table.caption, cells=merged, nrows=1, ncols=table.ncols)


def _unstyled_table(table: TableBlock, size_for) -> TableBlock:
    cells = []
    for original in table.cells:
        cell = copy.copy(original)  # the styled sheet is written from the same table, so it is not changed here
        lines = []
        for line in _cell_lines(cell):
            mapped = _map_pieces(line, size_for)
            if _joined(mapped).strip():
                lines.append(mapped)
        cell.lines = [_joined(line) for line in lines]
        cell.runs = lines
        cell.style = _largest(sum(lines, [])) if lines else Style(size=11.0)
        cell.images = []
        # cell.stat (set at parse time - see parse_html - from real structure: an image plus two short
        # lines) is kept as-is here, not reset. It is the only reliable "this is a stat box" signal once
        # the label line can itself be filtered out by size_for below (a stat label commonly renders
        # under the 11pt floor - see kill_team_size - leaving a 1-line cell that no longer looks like a
        # label+value pair by line count alone). _is_stat_strip and the datacard builder below both lean
        # on this surviving flag for exactly that reason.
        cells.append(cell)
    return TableBlock(caption=None, cells=cells, nrows=table.nrows, ncols=table.ncols)


def _datacard_size(size: float) -> float | None:
    """Datacards: the big stat numbers (20pt and up) keep their size. Ability titles on a card (16.8pt on the page)
    are 14pt, as in the Night Lords Visionary template. Everything else is mapped as usual."""
    if size >= 20:
        return size
    if 16.5 <= size < 17.5:
        return 14.0
    return kill_team_size(size)


def _page_size(size: float) -> float | None:
    """The whole-page copy ("Adjusted Output"): 18/16/14/12/11 mapped as usual, large stat numbers (20pt and
    up) kept as-is, and anything below 11pt (the trailing copyright footer, stray fine print) left out -
    the same floor kill_team_size already applies to a chapter sheet."""
    if size >= 20:
        return size
    if size < 11:
        return None
    return kill_team_size(size)


def unstyled_blocks(blocks: list, layout: str, keep_large: bool = False, full_page: bool = False) -> list:
    """The page's blocks as the workbook writes them: sizes mapped for the layout, pictures and fills left out.
    full_page: the whole page with its contents list kept (the "Adjusted Output" sheet).
    The input blocks are not changed, so the same blocks can also be written styled."""
    if full_page:
        size_for = _page_size
    elif layout == "rules":
        size_for = keep_size
    else:
        size_for = _datacard_size if keep_large else kill_team_size
    drop_contents = layout == "kill_teams" and not full_page
    out = []
    for block in blocks:
        if isinstance(block, ImageBlock):
            # Kill Team layout keeps a standalone picture through as-is - split_kill_team still needs
            # to see it to place it on the right sheet, and _embed_rulesforge_images (see
            # convert_sources) turns it into a "[image: ...]" marker once that sheet is known. Any
            # other layout never embeds images from a kill team page, so it's dropped as before.
            if layout == "kill_teams":
                out.append(block)
            continue
        if isinstance(block, TableBlock):
            if block.caption:
                caption = _unstyled_text(TextBlock(block.caption, Style(size=11.0)), size_for, False)
                if caption:
                    out.append(caption)
            table = _merge_stat_rows(block) if full_page else block
            out.append(_unstyled_table(table, size_for))
        elif isinstance(block, TextBlock):
            kept = _unstyled_text(block, size_for, drop_contents)
            if kept:
                out.append(kept)
    return out


# The core-rule actions that follow the datacards on a Kill Team page. BREACH is left out: some operatives have it as an ability.
CORE_ACTIONS = ("shoot", "charge", "fight", "dash", "fall back", "reposition", "guard", "pick up marker",
                "place marker", "operate hatch")


def _is_core_action(text: str) -> bool:
    """True for a core-rule action heading, with or without its cost ("Shoot (1AP)", "Fall Back 2AP")."""
    base = re.sub(r"\s*\(?\s*\d+\s*AP\s*\)?\s*$", "", text.strip(), flags=re.I)
    return base.strip().lower() in CORE_ACTIONS


def _is_chapter_heading(block) -> bool:
    return isinstance(block, TextBlock) and block.style.size == 18 and bool(re.search(r"[A-Za-z]", block.text))


# A heading at any of the tiers a real heading tag can land on (18 chapter, 16 subchapter, 14 section
# header) - used where a duplicate could repeat the page's title at a lower tier than its own (the
# FAQ box's per-team sub-heading is an <h3>, 14pt, even though the title itself is an <h1>, 18pt).
_HEADING_SIZES = (18.0, 16.0, 14.0)


def _is_any_heading(block) -> bool:
    return isinstance(block, TextBlock) and block.style.size in _HEADING_SIZES and bool(re.search(r"[A-Za-z]", block.text))


# Sizes a KILL_TEAM_SHEETS heading can land on: the page's own title is 18pt (its h1), but every
# section heading below it - including the ones in KILL_TEAM_SHEETS - is the same h2 tag, 16pt, on
# a real page. 14pt (an individual ploy/ability/card name) is never one of these section headings.
_SECTION_HEADING_SIZES = (18.0, 16.0)


def _is_section_heading(block) -> bool:
    return isinstance(block, TextBlock) and block.style.size in _SECTION_HEADING_SIZES and bool(re.search(r"[A-Za-z]", block.text))


_KILL_TEAM_SUFFIX = re.compile(r"\s*Kill Team$", re.I)


def _as_subheading(block: TextBlock) -> TextBlock:
    """An 18pt line inside a sheet becomes a 16pt subheading. The input block is not changed."""
    def small(st: Style) -> Style:
        return replace(st, size=16.0) if st.size == 18 else st
    runs = [(text, small(st)) for text, st in block.runs] if block.runs else None
    return TextBlock(text=block.text, style=small(block.style), indent=block.indent, bullet=block.bullet, runs=runs)


def _resized(block: TextBlock, size: float) -> TextBlock:
    """A copy of a text line at another size. The input block is not changed."""
    runs = [(text, replace(st, size=size)) for text, st in block.runs] if block.runs else None
    return TextBlock(text=block.text, style=replace(block.style, size=size), indent=block.indent,
                     bullet=block.bullet, runs=runs)


def _datacards_start(blocks: list) -> int | None:
    """Index of the first line after the Datacards chapter word (18pt) on a whole page, or None."""
    for i, block in enumerate(blocks):
        if isinstance(block, TextBlock) and block.style.size == 18 and block.text.strip().lower() == "datacards":
            return i + 1
    return None


def _normalize_chapter_headings(blocks: list) -> list:
    """"Faction Rules" and "Datacards" (see KILL_TEAM_CHAPTER_HEADINGS) each name a sheet's own chapter for
    RulesForge (js/rules-doc.js reads a sheet's chapter from its first line, and silently skips anything
    that doesn't land in one of its own size bands) - each is meant to appear exactly once, at the
    page-title tier (18pt). split_kill_team already forces the occurrence that opens a new sheet to 18pt,
    but a second, later occurrence of the same word on that same sheet (a repeated running header, a
    duplicate from how a real page happens to organise its own sections) would otherwise be written at
    whatever ordinary size it maps to - read as confusing, unwanted chapter content rather than skipped.
    This is a final, defensive pass over a sheet's own blocks: the first occurrence of either word is
    forced to 18pt (regardless of what it would otherwise have mapped to), and any further occurrence is
    dropped outright, rather than risk writing it at some other size. The input blocks are not changed."""
    out = []
    seen: set[str] = set()
    for block in blocks:
        if isinstance(block, TextBlock):
            key = block.text.strip().lower()
            if key in KILL_TEAM_CHAPTER_HEADINGS:
                if key in seen:
                    continue
                seen.add(key)
                out.append(_resized(block, KILL_TEAM_CHAPTER_HEADING_SIZE))
                continue
        out.append(block)
    return out


def _datacard_layout(blocks: list) -> list:
    """Lay the cards of a Datacards section out as the Night Lords Visionary template does.

    The first card's name is repeated at 14pt (the header size) under its flavour line, or before its first table when
    it has no flavour line. Cards need no end line: RulesForge ends each card at the next 16pt name, and the section
    ends where the sheet's text ends. The input blocks are not changed."""
    out = list(blocks)
    first = next((i for i, b in enumerate(out) if _is_card_name(out, i)), None)
    if first is not None:
        dup = _resized(out[first], 14.0)
        j = first + 1
        if j < len(out) and isinstance(out[j], TextBlock) and out[j].style.size == 11:
            at = j + 1  # after the flavour line
        else:
            at = next((k for k in range(j, len(out)) if isinstance(out[k], TableBlock)), len(out))
        out.insert(at, dup)
    return out


def _drop_redundant_title_headings(blocks: list) -> list:
    """The kill team's own name is already the page's title (the first 18pt heading). wahapedia
    repeats it twice more, as a heading each time, with no content of its own beyond the repeat:
    once as a second, 16pt heading reading "<Name> Kill Team" right before the roster list, and
    again as the FAQ box's 14pt per-team sub-heading, just "<Name>", naming which team's FAQ
    follows - needed on a page listing several teams, but redundant on a team's own dedicated page.
    Both are dropped rather than written out a second time; only the first (real) occurrence, the
    page's own title, is kept. A heading is matched at any of its possible tiers (18/16/14), since
    which tag wahapedia repeats it as varies by which of these two spots it's in."""
    name = next((b.text.strip().lower() for b in blocks if _is_chapter_heading(b)), None)
    if not name:
        return blocks
    out = []
    seen_title = False
    for block in blocks:
        if _is_any_heading(block):
            text = _KILL_TEAM_SUFFIX.sub("", block.text.strip()).strip().lower()
            if not seen_title:
                seen_title = True
            elif text == name:
                continue
        out.append(block)
    return out


def _is_all_caps(text: str) -> bool:
    """True for a line with no lowercase letters at all and at least one letter - a ploy or equipment name
    ("WE HAVE COME FOR YOU"), wahapedia's own small-caps styling, not real emphasis. Never true for ordinary
    sentence-case rules text."""
    return bool(re.search(r"[A-Za-z]", text)) and text == text.upper()


def _title_cased(text: str) -> str:
    """"WE HAVE COME FOR YOU" -> "We Have Come For You": each word's own first letter capitalised, the rest
    lowercased."""
    return " ".join(w.capitalize() for w in text.split())


def _recase_if_all_caps(block):
    """An ALL-CAPS line (see _is_all_caps) re-cased to Title Case; anything else - including ordinary
    sentence-case rules text - is returned unchanged. The input block is not changed."""
    if not isinstance(block, TextBlock) or not _is_all_caps(block.text):
        return block
    runs = [(_title_cased(t) if _is_all_caps(t) else t, st) for t, st in block.runs] if block.runs else None
    return replace(block, text=_title_cased(block.text), runs=runs)


def _title_case_faction_rules(blocks: list) -> list:
    """ALL-CAPS ploy and equipment names read oddly once bucketed as plain rules text, so within the Faction
    Rules section only - the same section split_kill_team gives its own sheet, from this same heading match -
    each one is re-cased to Title Case instead (see _recase_if_all_caps). Ordinary sentence-case body text, and
    anything outside Faction Rules (Datacards, Operatives, the FAQ, ...), is left exactly as it was. The input
    blocks are not changed."""
    out = []
    in_faction_rules = False
    seen_title = False
    for block in blocks:
        if _is_section_heading(block):
            text = block.text.strip()
            if not seen_title:
                seen_title = True
                in_faction_rules = False
            else:
                match = next((spec for spec in KILL_TEAM_SHEETS if spec[1].search(text)), None)
                if match:
                    in_faction_rules = match[0] == "Faction Rules"
        out.append(_recase_if_all_caps(block) if in_faction_rules else block)
    return out


def split_kill_team(blocks: list) -> tuple[list, list[dict]]:
    """Split a Kill Team page into sheets: (text before the title, [{"name", "key", "datacards", "blocks"}]).

    The first section heading (18pt, the page's own h1 title) names its own sheet exactly - the same text as
    Adjusted Output's own first line - and everything after it that isn't itself a later section heading stays
    on that sheet (Operatives, Archetype, Marker/Token Guide and the like). A later section heading (16pt on a
    real page - every section below the title uses the same h2 tag) starts a sheet of its own only when its
    text matches one of KILL_TEAM_SHEETS; any other section heading is just a line on whichever sheet is
    already open. A heading for a sheet that's already open (Firefight Ploys after Strategy Ploys) stays on
    that sheet as a subheading rather than starting a second one.
    The Datacards sheet stops at the first core-rule action (Shoot...): the rules after it are not written.
    """
    before: list = []
    parts: list[dict] = []
    for block in blocks:
        if parts and parts[-1]["datacards"] and not parts[-1].get("closed"):
            # The datacards end where the core rules start (Shoot, Charge...): what follows is the rules, not cards.
            if isinstance(block, TextBlock) and _is_core_action(block.text):
                parts[-1]["closed"] = True
        if parts and parts[-1].get("closed"):
            continue
        if not _is_section_heading(block):
            (parts[-1]["blocks"] if parts else before).append(block)
            continue
        text = block.text.strip()
        if not parts:
            # The kill team's own sheet, named for the page's own title exactly.
            parts.append({"name": text, "key": None, "datacards": False, "blocks": [block]})
            continue
        match = next((spec for spec in KILL_TEAM_SHEETS if spec[1].search(text)), None)
        if match and parts[-1]["key"] != match[0]:
            name, _, drop, datacards = match
            # Unlike a repeated or unmatched heading (below), one of these already arrives at the
            # page-title tier (18pt - see KILL_TEAM_CHAPTER_HEADING_SIZE in _map_pieces), and should
            # stay there on the delivered sheet rather than being demoted to an ordinary subheading.
            parts.append({"name": name, "key": name, "datacards": datacards,
                          "blocks": [] if drop else [_resized(block, 18.0)]})
        else:
            parts[-1]["blocks"].append(_as_subheading(block))
    return before, parts


# ---------------------------------------------------------------- WH40K faction datasheet export
# A completely different path from the Kill Team/rules pipeline above, for the "factions" layout: rather
# than reading the page's own font sizes and styling (there is no structured data to infer meaning from for
# those - see the rest of this file), a Wahapedia 40k datasheet page already carries its data in named CSS
# classes, confirmed against the live Crusader Squad page's own DOM and computed styles. So this reads
# those classes directly and writes one row per fact into sheets shaped like Wahapedia's own Export Data
# product (Export_Data_Specs_1.xlsx) - Datasheets, Datasheets_models, Datasheets_wargear, and so on, all in
# one workbook - rather than inferring anything from how the text looks.
#
# This is a simplified subset of that real schema, not a column-for-column clone: columns this page can't
# reliably supply (an ability's own stable id, a model's invulnerable save, a weapon's dice notation, ...)
# are left out rather than populated with guesses. Wahapedia's own numeric datasheet_id (e.g. 000002799 for
# Crusader Squad) is also never exposed on the live page itself - it only exists in Wahapedia's own backend
# export, which has no entry for a unit this converter hasn't been pointed at. _wh_slug_id stands in for
# it: a readable, stable slug built from the faction and unit names, which does the same job (grouping one
# unit's rows together across every sheet, and staying unique across a whole faction's worth of units) by a
# different means.
#
# Page sections that are shared across a whole detachment rather than specific to this one unit - ARMY
# RULES, STRATAGEMS, SUPPORTED BY, DETACHMENT ABILITY, ENHANCEMENTS (the same on every unit's page for a
# given detachment choice) - are deliberately left out; Wahapedia's own schema keeps those in their own
# top-level tables (Stratagems.csv, Detachment_abilities.csv, ...), not nested under a datasheet, and a
# per-unit converter has no reliable way to dedupe them across multiple units anyway.
FACTION_SHEET_COLUMNS = {
    "Datasheets": ("id", "name", "faction", "loadout"),
    "Datasheets_models": ("datasheet_id", "line", "name", "M", "T", "Sv", "inv_sv", "W", "Ld", "OC", "base_size"),
    # Not part of Wahapedia's own published CSV schema - the live page's own "CORE ABILITIES" / "ARMY
    # RULES" box (see _parse_unit_frame) already tells us which of a unit's ability names are generic
    # Core Rules abilities versus this faction's own Army Rules, so that split is captured directly here
    # instead of leaving a reader to re-derive it by name-matching later.
    "Datasheets_core_abilities": ("datasheet_id", "name"),
    "Datasheets_army_rules": ("datasheet_id", "name"),
    "Datasheets_wargear": ("datasheet_id", "line", "line_in_wargear", "name", "description",
                           "range", "type", "A", "BS_WS", "S", "AP", "D"),
    "Datasheets_abilities": ("datasheet_id", "line", "name", "description"),
    "Datasheets_keywords": ("datasheet_id", "keyword", "is_faction_keyword"),
    "Datasheets_unit_composition": ("datasheet_id", "line", "description"),
    "Datasheets_models_cost": ("datasheet_id", "line", "description", "cost"),
    "Datasheets_options": ("datasheet_id", "line", "description"),
    "Datasheets_leader": ("datasheet_id", "line", "leader"),
    # A faction's own rules page (".../factions/<slug>/", no unit segment) - see parse_wahapedia_faction_
    # rules - rather than a unit's own datasheet. "detachment"/"detachment_id" link an Enhancement,
    # Stratagem or Detachment_abilities row back to its own row in Detachments.
    "Abilities": ("id", "faction", "name", "legend", "description", "errata"),
    # "unique" is the page's own "UNIQUE: <tag>" label sitting directly in front of a Detachment's heading
    # (e.g. "Shield Host"); "errata" is any Errata entry belonging to that item, one entry per line. Both are
    # appended after the original columns, and blank when the page has nothing for that item.
    "Detachments": ("id", "faction", "name", "dp", "unique", "errata"),
    # "force_disposition" (one of Take and Hold / Purge the Foe / Disruption / Reconnaissance / Priority
    # Assets) is never written as the heading's own text on the live page - it's only ever shown as a
    # "Force Disposition: <name>" hover tooltip (an image's own "title" attribute) on the icon sitting next
    # to a Detachment's own "<name>NDP" heading; see parse_wahapedia_faction_rules's own h2 handling for
    # where that tooltip text is read and matched back to a short name.
    "Detachment_abilities": ("id", "faction", "detachment", "detachment_id", "force_disposition",
                             "name", "legend", "description", "errata"),
    # "type" is "Enhancement" or "Upgrade" (see parse_wahapedia_faction_rules): the live page marks an
    # Upgrade by appending the literal word "UPGRADE" straight onto its name with no space (e.g.
    # "Symphonic PayloadUPGRADE 10 pts"), with no such suffix on a plain Enhancement - that suffix is
    # stripped back off the name and recorded in this column instead.
    "Enhancements & Upgrades": ("id", "faction", "detachment", "detachment_id", "name", "type",
                               "legend", "description", "cost", "errata"),
    "Stratagems": ("id", "faction", "detachment", "detachment_id", "name", "cp_cost", "description", "errata"),
    # One row per Q:/A: pair found in a page's own 'div class="faq BreakInsideAvoid"' blocks (see
    # parse_wahapedia_faction_rules). Only ever created when a page actually has such a block. Named
    # "FAQ_Errata" rather than "FAQ/Errata": Excel does not allow "/" in a sheet name.
    "FAQ_Errata": ("question", "question_details", "answer", "answer_details"),
}
# Section headers (a .dsHeader's own text) this converter reads as part of the unit's own datasheet, and
# which FACTION_SHEET_COLUMNS table each one feeds - see parse_wahapedia_unit. Any other .dsHeader text
# (ARMY RULES, STRATAGEMS, SUPPORTED BY, DETACHMENT ABILITY, ENHANCEMENTS) is left out; see the note above.
FACTION_SECTIONS = {
    "ABILITIES": "abilities",
    "UNIT COMPOSITION": "composition",
    "WARGEAR OPTIONS": "options",
    "LED BY": "leader",
}


def _wh_text(el) -> str:
    return re.sub(r"\s+", " ", el.get_text(" ", strip=True)).strip() if el else ""


def _wh_slug(text: str) -> str:
    return re.sub(r"[^A-Z0-9]+", "-", text.upper()).strip("-")


def _wh_slug_id(faction: str, name: str) -> str:
    """A stable, readable stand-in for Wahapedia's own internal datasheet_id (see the module note above) -
    unique across a whole faction's worth of units, the same job the real numeric id does."""
    return _wh_slug(f"{faction} {name}") or "UNIT"


def _wh_faction_from_url(url: str) -> str:
    """The faction name, from a Wahapedia URL's own path - the segment right after "factions", whether
    that's a unit's own datasheet page (".../factions/space-marines/Crusader-Squad/" -> "Space Marines"),
    a faction's collated datasheets page (".../factions/adeptus-custodes/datasheets.html"), or the
    faction's own rules page with no further segment at all (".../factions/adeptus-custodes/"). Blank if
    the URL doesn't look like one of these pages at all, rather than guessing at some other segment."""
    segments = [s for s in urlparse(url).path.split("/") if s]
    try:
        idx = segments.index("factions")
    except ValueError:
        return ""
    if idx + 1 >= len(segments):  # need at least the faction's own segment after "factions"
        return ""
    return " ".join(word.capitalize() for word in re.split(r"[-_]+", segments[idx + 1]) if word)


def _wh_base_size(right_text: str) -> tuple[str, str]:
    """The model name(s) and base size out of a stat row's own "Name, Name(⌀28.5mm)" text - the ⌀ symbol
    is dropped to match Wahapedia's own Export Data wording for this field ("28.5mm", not "⌀28.5mm")."""
    match = re.match(r"^(.*?)\(([^()]*)\)\s*$", right_text.strip())
    if not match:
        return right_text.strip(), ""
    return match.group(1).strip(), match.group(2).strip().lstrip("⌀").strip()


def _wh_table_weapon_rows(table: Tag) -> list[tuple[str, list[str], Tag]]:
    """Every tr.dsWeaponRow in one table.wTable, paired with its own kind ("Ranged"/"Melee") and its own
    column header names - read off the plain header row immediately above it in THIS table, not assumed
    for the whole table from its first row. A single table.wTable commonly holds a RANGED WEAPONS section
    followed by a MELEE WEAPONS section as two separate header rows within the SAME table, rather than as
    two separate tables - confirmed live on both a squad datasheet (Crusader Squad) and a named character
    with a mixed ranged+melee loadout (Trajann Valoris), where classifying the whole table from its first
    header silently mislabelled every melee weapon after that header as Ranged. So the header is tracked as
    state while the table's rows are walked in document order, switching on "WS" (melee) or "BS" (ranged)
    appearing among a row's own cell text, rather than on a label like "MELEE WEAPONS" which is cosmetic
    and not guaranteed stable wording."""
    out = []
    kind, header_names = "Ranged", []
    for row in table.find_all("tr"):
        classes = row.get("class") or []
        if "dsWeaponRow" in classes:
            out.append((kind, header_names, row))
        elif "wTable2_long" in classes:
            continue  # hidden (display:none) duplicate name row for a narrow layout - not real data
        else:
            texts = [_wh_text(c) for c in row.find_all(["td", "th"])]
            if "WS" in texts:
                kind, header_names = "Melee", texts[2:]
            elif "BS" in texts:
                kind, header_names = "Ranged", texts[2:]
            # else: a blank spacer row between sections - carries no header, leave kind unchanged
    return out


def _parse_unit_frame(frame: Tag, faction: str) -> dict[str, list[dict]]:
    """One .dsOuterFrame.datasheet -> {sheet name: [row dict, ...]}, shaped like FACTION_SHEET_COLUMNS
    (see the module note above for why, and what's deliberately left out)."""
    name = _wh_text(frame.select_one(".dsH2Header")) or "Unit"
    uid = _wh_slug_id(faction, name)
    rows: dict[str, list[dict]] = {sheet: [] for sheet in FACTION_SHEET_COLUMNS}

    # Datasheets_models: one row per model NAME (Wahapedia's own schema gives "Sword Brother" and
    # "Initiate" separate rows even though they share one stat line and are shown together as "Sword
    # Brother, Initiate(...)" - see the module note above) - the M/T/Sv/W/Ld/OC label text (.dsCharName) is
    # only ever reliably present on a stat row's first group on the live page, so the fixed column order is
    # used instead of trusting every row's own label. The model name(s) and base size come from
    # .dsProfileWrapRight when it has text - confirmed live this is how a unit with more than one stat
    # block names each one (Crusader Squad: "Neophyte(...)" on one block, "Sword Brother, Initiate(...)" on
    # the other, both siblings of one shared .dsH2Header) - and fall back to the preceding .dsH2Header
    # otherwise, confirmed live this is how a unit with a single stat block is named instead (Blade
    # Champion: .dsProfileWrapRight is always empty there, and .dsH2Header alone carries "Blade
    # Champion(...)").
    stat_order = ("M", "T", "Sv", "W", "Ld", "OC")
    line = 0
    for base_wrap in frame.select(".dsProfileBaseWrap"):
        right_text = _wh_text(base_wrap.select_one(".dsProfileWrapRight"))
        header_text = _wh_text(base_wrap.find_previous_sibling(class_="dsH2Header"))
        names_text, base_size = _wh_base_size(right_text or header_text)
        invul_wrap = base_wrap.find_next_sibling(class_="dsInvulWrap")
        inv_sv = _wh_text(invul_wrap.select_one(".dsCharInvulValue")) if invul_wrap else ""
        values = [_wh_text(cw.select_one(".dsCharValue")) for cw in base_wrap.select(".dsCharWrap")]
        values += [""] * (len(stat_order) - len(values))
        stats = dict(zip(stat_order, values))
        for model_name in [n.strip() for n in names_text.split(",") if n.strip()]:
            line += 1
            row = {"datasheet_id": uid, "line": line, "name": model_name, "base_size": base_size,
                   "inv_sv": inv_sv}
            row.update(stats)
            rows["Datasheets_models"].append(row)

    # Datasheets_core_abilities / Datasheets_army_rules: the "CORE ABILITIES" / "ARMY RULES" box
    # (table.dsCoreArmy) near the top of the datasheet, confirmed live - each row is a label TD
    # ("CORE ABILITIES" or "ARMY RULES") and a value TD holding the unit's own comma-separated ability
    # names for that row (a unit missing one of the two kinds simply has no row for it).
    for core_army_row in frame.select("table.dsCoreArmy tr"):
        cells = core_army_row.find_all("td")
        if len(cells) < 2:
            continue
        label, value = _wh_text(cells[0]), _wh_text(cells[1])
        sheet = {"CORE ABILITIES": "Datasheets_core_abilities", "ARMY RULES": "Datasheets_army_rules"}.get(label)
        if sheet is None:
            continue
        for ability_name in [n.strip() for n in value.split(",") if n.strip()]:
            rows[sheet].append({"datasheet_id": uid, "name": ability_name})

    # Datasheets_wargear: table.wTable2_long rows are a hidden (display:none) duplicate of each weapon's
    # own name, for a narrow layout - confirmed against the live page's own computed style - so only
    # tr.dsWeaponRow rows (the visible ones) are read. The bare weapon name always lives in its own
    # <b class="dsWeaponName"> tag, read directly rather than reconstructed by stripping keyword badges
    # back out of the cell's full text - confirmed live that a badge's own markup is NOT consistent: on
    # Crusader Squad each ".kwbw" badge nests a ".kwb" span with the same text, but on Trajann Valoris
    # (Adeptus Custodes) the nested span is a page-specific ".tooltipNNNNN" class instead, so selecting
    # ".kwb" alone silently leaves the keyword text glued onto the weapon name for pages like that one.
    # The keywords themselves (CLOSE-QUARTERS, BLAST 1, ASSAULT, ...) are read from the ".kwbw" badges,
    # which were confirmed present and stable across both pages regardless of what each one nests inside.
    line = 0
    for table in frame.select("table.wTable"):
        stat_key = "BS_WS"
        current_base, line_in_wargear = None, 0
        for kind, header_names, wrow in _wh_table_weapon_rows(table):
            cells = wrow.find_all(["td", "th"])
            if len(cells) < 2:
                continue
            name_cell = cells[1]
            name_tag = name_cell.select_one(".dsWeaponName")
            weapon_name = _wh_text(name_tag) if name_tag is not None else _wh_text(name_cell)
            keywords = [_wh_text(b) for b in name_cell.select(".kwbw") if _wh_text(b)]
            stat_values = [_wh_text(c) for c in cells[2:2 + len(header_names)]]
            stat_map = dict(zip(header_names, stat_values))
            base_name = weapon_name.split(" - ")[0].strip()
            if base_name and base_name == current_base:
                line_in_wargear += 1
            else:
                current_base, line_in_wargear = base_name, 1
            line += 1
            rows["Datasheets_wargear"].append({
                "datasheet_id": uid, "line": line, "line_in_wargear": line_in_wargear,
                "name": weapon_name, "description": ", ".join(keywords),
                "range": stat_map.get("RANGE", ""), "type": kind, "A": stat_map.get("A", ""),
                stat_key: stat_map.get("WS" if kind == "Melee" else "BS", ""),
                "S": stat_map.get("S", ""), "AP": stat_map.get("AP", ""), "D": stat_map.get("D", ""),
            })

    # Datasheets_keywords: a "KEYWORDS: A; B; C" / "FACTION KEYWORDS: A; B" div holds the unit's real
    # keyword phrases, semicolon-joined - not the per-word .kwb badges inside it (a multi-word keyword like
    # "Adeptus Astartes" or "Black Templars" is rendered there as two separate single-word badges, which
    # would otherwise come out as four keywords instead of two). Confirmed live that both of these sit as
    # their own leaf div (no nested div) inside one shared two-column wrapper div - walking every div
    # without excluding that wrapper means its own get_text() joins both leaves' text into one run before
    # either leaf is reached on its own, producing one corrupted "KEYWORDS: ... FACTION KEYWORDS: ..." row
    # in addition to the two correct ones (the Trajann Valoris bug the user's export showed). Skipping any
    # div that itself contains a nested div (i.e. keeping only leaves) rules that out structurally, rather
    # than matching this one wrapper's class name, which is cosmetic and not guaranteed stable.
    for div in frame.find_all("div"):
        if div.find("div") is not None:
            continue
        text = _wh_text(div)
        if text.startswith("FACTION KEYWORDS:"):
            is_faction, body = True, text[len("FACTION KEYWORDS:"):]
        elif text.startswith("KEYWORDS:"):
            is_faction, body = False, text[len("KEYWORDS:"):]
        else:
            continue
        for keyword in body.split(";"):
            keyword = keyword.strip()
            if keyword:
                rows["Datasheets_keywords"].append(
                    {"datasheet_id": uid, "keyword": keyword, "is_faction_keyword": is_faction})

    # ABILITIES / UNIT COMPOSITION / WARGEAR OPTIONS / LED BY: a .dsHeader divides the column it's in into
    # sections (see FACTION_SECTIONS); .dsLeftColFlat and .dsRightColFlat are each scanned on their own
    # (rather than together) so a header in one column can't leak its section into content sitting in the
    # other, and only each column's own direct children are walked, matching the live page's own structure.
    ability_line = comp_line = leader_line = 0
    loadout_parts: list[str] = []
    for column in frame.select(".dsLeftColFlat, .dsRightColFlat"):
        section = None
        for el in column.find_all(recursive=False):
            classes = el.get("class", [])
            if "dsHeader" in classes:
                section = FACTION_SECTIONS.get(_wh_text(el))
                continue
            if section is None:
                continue
            if section == "options":
                # Each option is its own <li> inside the section's one <ul> (confirmed against the live
                # page); a page that renders one option with no list at all falls back to the whole block.
                for item in (el.select("li") or [el]):
                    text = _wh_text(item)
                    if text:
                        rows["Datasheets_options"].append(
                            {"datasheet_id": uid, "line": len(rows["Datasheets_options"]) + 1,
                             "description": text})
            elif section == "abilities":
                name_part, sep, desc_part = _wh_text(el).partition(":")
                if sep:
                    ability_line += 1
                    rows["Datasheets_abilities"].append({
                        "datasheet_id": uid, "line": ability_line,
                        "name": name_part.strip(), "description": desc_part.strip(),
                    })
            elif section == "composition":
                # One "UNIT COMPOSITION" .dsAbility div can hold all three of these at once (confirmed
                # against the live page): each composition line (e.g. "1 Sword Brother model") as its own
                # <ul class="dsUl">, the unit's default-wargear ("equipped with") text sitting loose
                # alongside them, and - in a second .dsAbility under the same header - the points-cost
                # table. None of the three is exclusive with the others, so all are checked every time
                # rather than picking just one.
                uls = el.find_all("ul", class_="dsUl")
                for ul in uls:
                    text = _wh_text(ul)
                    if text:
                        comp_line += 1
                        rows["Datasheets_unit_composition"].append(
                            {"datasheet_id": uid, "line": comp_line, "description": text})
                cost_table = el.find("table")
                if cost_table is not None:
                    cost_rows = cost_table.find_all("tr")
                    for cost_line, tr in enumerate(cost_rows[1:], start=1):  # [0] is "YOUR UNIT COSTS"
                        cells = tr.find_all(["td", "th"])
                        if len(cells) >= 2:
                            rows["Datasheets_models_cost"].append({
                                "datasheet_id": uid, "line": cost_line,
                                "description": _wh_text(cells[0]), "cost": _wh_text(cells[1]),
                            })
                # Loadout: whatever is left in this div once its own <ul>s and cost table (if any) are set
                # aside - the "equipped with" text can sit right alongside the composition <ul>s in the
                # very same div, so this always runs rather than only when there was nothing else to find.
                skip_ids = {id(ul) for ul in uls} | ({id(cost_table)} if cost_table is not None else set())
                for child in el.children:
                    if isinstance(child, Tag) and id(child) in skip_ids:
                        continue
                    if isinstance(child, Tag) and child.name == "br":
                        loadout_parts.append("\n")
                    elif isinstance(child, Tag):
                        text = _wh_text(child)
                        if text:
                            loadout_parts.append(text)
                    elif isinstance(child, NavigableString):
                        text = str(child).strip()
                        if text:
                            loadout_parts.append(text)
            elif section == "leader":
                # Each leader name is one <li> (confirmed against the live page), wrapped in an
                # <a class="kwbOne"> that itself holds one <span class="kwb"> per WORD of the name
                # (e.g. "Blade Champion" is two spans). Reading .kwb badges directly, as the weapon-
                # keyword code does, would split a multi-word name into one row per word, so the
                # whole <li> is read instead - falling back to .kwb badges only if a page has no <li>s.
                items = el.select("li") or el.select(".kwb")
                for item in items:
                    text = _wh_text(item)
                    if text:
                        leader_line += 1
                        rows["Datasheets_leader"].append(
                            {"datasheet_id": uid, "line": leader_line, "leader": text})

    loadout = re.sub(r"\n{3,}", "\n\n", " ".join(loadout_parts)).replace(" \n", "\n").strip()
    rows["Datasheets"].append({"id": uid, "name": name, "faction": faction, "loadout": loadout})
    return rows


def parse_wahapedia_units(html: bytes, url: str = "") -> list[dict[str, list[dict]]]:
    """Every unit datasheet on the page -> one {sheet name: [row dict, ...]} per unit, in page order. A
    collated "datasheets.html" faction page holds one .dsOuterFrame.datasheet per unit, back-to-back in the
    same document (confirmed live: 36 of them on the Adeptus Custodes factions/datasheets.html page), not
    one frame for the whole page - so parsing only the first (as a single-unit page's own template expects)
    silently dropped every other unit. Raises ValueError if the page doesn't look like a Wahapedia
    datasheet page at all (no .dsOuterFrame found anywhere)."""
    soup = BeautifulSoup(html, "html.parser")
    frames = soup.select(".dsOuterFrame.datasheet") or soup.select(".dsOuterFrame")
    if not frames:
        raise ValueError("this doesn't look like a Wahapedia datasheet page (no .dsOuterFrame found)")
    faction = _wh_faction_from_url(url)
    return [_parse_unit_frame(frame, faction) for frame in frames]


def parse_wahapedia_unit(html: bytes, url: str = "") -> dict[str, list[dict]]:
    """A single-unit Wahapedia 40k datasheet page -> {sheet name: [row dict, ...]} for its one unit. A thin
    convenience wrapper around parse_wahapedia_units for callers (and existing tests) that only ever expect
    one unit; convert_sources itself calls parse_wahapedia_units directly so a collated multi-unit page is
    not silently truncated to its first unit."""
    return parse_wahapedia_units(html, url)[0]


def _wh_direct_text(tag: Tag) -> str:
    """A tag's own direct text, ignoring any nested element's text entirely - used for a heading like
    "Guardians of the Throne<span class='dpPts'>3DP</span>" where get_text() would glue the DP cost onto
    the name; this gives just "Guardians of the Throne"."""
    return re.sub(r"\s+", " ", "".join(
        str(c) for c in tag.children if isinstance(c, NavigableString))).strip()


def _wh_card_text(card: Tag, skip: list) -> str:
    """A content card's own text (its ABILITIES-section loadout-style reconstruction: direct children only,
    <br> becomes a newline), skipping the given already-claimed child tags (typically the card's own name
    heading and legend paragraph) - the same skip-by-id pattern parse_wahapedia_unit's own composition
    section uses, for the same reason: a card can hold its name, its flavour text and its rules text as
    plain siblings with no wrapping element of their own to select instead."""
    skip_ids = {id(tag) for tag in skip if tag is not None}
    parts: list[str] = []
    for child in card.children:
        if isinstance(child, Tag) and id(child) in skip_ids:
            continue
        if isinstance(child, Tag) and child.name == "a" and not child.get_text(strip=True):
            continue  # an empty <a name="..."> anchor, not real content
        if isinstance(child, Tag) and child.name == "br":
            parts.append("\n")
        elif isinstance(child, Tag):
            text = _wh_text(child)
            if text:
                parts.append(text)
        elif isinstance(child, NavigableString):
            text = str(child).strip()
            if text:
                parts.append(text)
    return re.sub(r"\n{3,}", "\n\n", " ".join(parts)).replace(" \n", "\n").strip()


def _join_force_disposition(raw: str) -> str:
    """Wahapedia's own tooltip joins more than one Force Disposition with "; " (e.g. "Priority Assets;
    Purge the Foe" for a Detachment that supports both) - rendered here the way this converter renders any
    other multi-value list elsewhere on these pages, joined with " & " instead."""
    return " & ".join(part.strip() for part in raw.split(";") if part.strip())


_FAQ_MARKER_RE = re.compile(r"(?:(?<=\s)|^)([QA]):\s*")


def _faq_rows(div_text: str) -> list[dict]:
    """One FAQ/Errata block's flattened text -> one row per Q:/A: pair: "Q:" and its text, "A:" and its text.
    Text before the first marker is dropped only when it is just the page's own "Show FAQ" toggle label;
    anything else in a block with no Q:/A: markers at all is kept whole in question_details rather than lost."""
    text = " ".join(div_text.split())
    parts = _FAQ_MARKER_RE.split(text)  # [before, "Q", text, "A", text, ...]
    if len(parts) == 1:
        return [{"question": "", "question_details": text, "answer": "", "answer_details": ""}] if text else []
    rows: list[dict] = []
    pre = parts[0].strip()
    if pre and not re.fullmatch(r"show\s+(faq|errata)(\s*/\s*(faq|errata))?", pre, re.I):
        rows.append({"question": "", "question_details": pre, "answer": "", "answer_details": ""})
    row = None
    for k in range(1, len(parts) - 1, 2):
        marker, body = parts[k], parts[k + 1].strip()
        if marker == "Q":
            row = {"question": "Q:", "question_details": body, "answer": "", "answer_details": ""}
            rows.append(row)
        else:
            if row is None or row["answer"]:
                row = {"question": "", "question_details": "", "answer": "", "answer_details": ""}
                rows.append(row)
            row["answer"], row["answer_details"] = "A:", body
    return rows


def _el_text(el: Tag) -> str:
    """One element's text the way the rest of this converter reads a page: every line styled_lines
    produces for it, tooltip/image markers included. Each line stays its own line (joined with "\n"),
    so a rule's separate lines, list items and effects don't run together in one cell. Blank lines are
    dropped and the spaces inside each line are kept as they were."""
    lines = (_line_text(line).strip() for line in styled_lines(el))
    return "\n".join(line for line in lines if line)


def _is_pad_header(tag: Tag) -> bool:
    return tag.name == "h3" and "padHeader" in (tag.get("class") or [])


def _is_stratagem_wrap(tag: Tag) -> bool:
    return tag.name == "div" and any(re.fullmatch(r"str\d+Wrap", c) for c in (tag.get("class") or []))


def _structural_hook(tag: Tag) -> bool:
    """True for the page elements this parser reads its structure from: a chapter/detachment heading, a
    sub-section heading, a rule card's own heading, an enhancement list or a stratagem."""
    classes = tag.get("class") or []
    return (tag.name == "h2" and (any(c.startswith("outline_header") for c in classes) or bool(tag.get("id")))
            or _is_pad_header(tag) or _is_stratagem_wrap(tag)
            or (tag.name == "ul" and "EnhancementsPts" in classes))


def _unhide_structure(main: Tag) -> None:
    """A saved Wahapedia page can carry 'display: none' on a container that still holds real rules (found
    on the Space Marines page, where every detachment sits inside one such collapsed 'clFl' div, so the
    generic hidden-content clean-up would otherwise throw all of them away). Every hidden ancestor of one
    of the elements this parser reads its structure from is un-hidden first; hidden content that holds none
    of them (tooltip pop-ups, ad slots) is still removed by clean_document as usual."""
    for hook in main.find_all(_structural_hook):
        for node in (hook, *hook.parents):
            if node is main:
                break
            if is_hidden(node):
                css = parse_css(node.get("style"))
                css.pop("display", None)
                css.pop("visibility", None)
                if css:
                    node["style"] = "; ".join(f"{k}: {v}" for k, v in css.items())
                else:
                    node.attrs.pop("style", None)
                node.attrs.pop("hidden", None)


def _force_disposition_of(heading: Tag) -> str:
    """The Force Disposition(s) shown beside a detachment's DP cost: every outermost element inside the
    heading whose title reads "Force Disposition: ..." (one grouping span carrying all of them, or one icon
    each), joined with " & ". Empty if the heading has none."""
    def _fd(t: Tag) -> bool:
        return (t.get("title") or "").strip().lower().startswith("force disposition:")
    parts = []
    for tag in heading.find_all(attrs={"title": True}):
        if _fd(tag) and not any(p is not heading and _fd(p) for p in tag.parents):
            parts.append(re.sub(r"(?i)^force disposition:\s*", "", " ".join(tag["title"].split())))
    return _join_force_disposition("; ".join(parts))


def _errata_owner(box: Tag) -> Tag | None:
    """What a FAQ/Errata toggle box belongs to: the nearest enclosing stratagem, enhancement/upgrade table
    cell or rule card (a 'BreakInsideAvoid' holding a 'padHeader' heading). None if it sits in none of them."""
    for anc in box.parents:
        classes = anc.get("class") or []
        if _is_stratagem_wrap(anc):
            return anc
        if anc.name == "td" and anc.select_one("ul.EnhancementsPts") is not None:
            return anc
        if anc.name == "div" and "BreakInsideAvoid" in classes and anc.find(_is_pad_header) is not None:
            return anc
    return None


def parse_wahapedia_faction_rules(html: bytes, url: str = "") -> dict[str, list[dict]]:
    """A faction's own rules page (".../factions/<slug>/") -> {sheet name: [row dict, ...]}, shaped like the
    matching tables in FACTION_SHEET_COLUMNS. Every row's id is filled in later by _apply_rule_ids.

    Reads the page by its own structure (verified on the Custodes, Sororitas, Orks, Space Marines and Chaos
    Space Marines pages - nothing here depends on a faction's or detachment's name or on a detachment's
    content):
      - chapters are 'h2.outline_header' headings in page order. 'Army Rules' (id Army-Rules) holds the
        faction-wide rules; a chapter whose heading carries a 'dpPts' element (its DP cost, plus its Force
        Disposition icons) is a Detachment; any other chapter (Introduction, Crusade Rules, ...) is skipped;
        'Boarding Actions' is the last chapter and ends the read - it is not converted;
      - inside a Detachment, plain 'h2' sub-headings starting "Detachment Rule" (singular on some
        factions), "Enhancement" or "Stratagem" label what follows, though what follows is also recognised
        by its own markup so a stratagem on a detachment without a "Stratagems" heading is still kept;
      - a rule is a card: an 'h3.padHeader' (name) inside its own 'div.BreakInsideAvoid'; everything else in
        that card is its description. Army Rules cards -> Abilities; Detachment Rules cards ->
        Detachment_abilities (with the Detachment's Force Disposition);
      - an Enhancement/Upgrade is each <li> of a 'ul.EnhancementsPts' (name span, then a "N pts" span; an
        extra 'EnhUpgrade' span inside the name marks an Upgrade), its text being the rest of its table cell;
      - a Stratagem is a 'div.str<N>Wrap' - name, CP cost and text each in their own child element;
      - every 'div.faq.BreakInsideAvoid' goes to FAQ_Errata and the FAQ/Errata toggle boxes are then removed,
        so their text can't leak into a rule's description."""
    soup = BeautifulSoup(html, "html.parser")
    main = soup.find(id="wahMainContent")
    if main is None or main.find("h2", id="Army-Rules") is None:
        raise ValueError("this doesn't look like a Wahapedia faction rules page (no Army Rules found)")
    faction = _wh_faction_from_url(url)
    rows: dict[str, list[dict]] = {sheet: [] for sheet in (
        "Abilities", "Detachments", "Detachment_abilities", "Enhancements & Upgrades", "Stratagems",
        "FAQ_Errata")}

    # The Boarding Actions chapter (and anything after it) is not converted: dropped before anything is read.
    boarding = main.find("h2", id="Boarding-Actions")
    if boarding is not None:
        for node in list(boarding.find_all_next()):
            node.extract()
        boarding.extract()

    _unhide_structure(main)
    clean_document(main)
    # FAQ blocks -> their own sheet, then the whole FAQ/Errata toggle box out of the tree.
    seen: list = []
    for faq_div in main.select("div.faq.BreakInsideAvoid"):
        if any(faq_div in prev.descendants for prev in seen):
            continue
        seen.append(faq_div)
        rows["FAQ_Errata"].extend(_faq_rows(_el_text(faq_div)))
    # Errata entries ('div.errata_H' heading + 'div.errata' text, inside a FAQ/Errata toggle box) belong to
    # whatever rule/enhancement/stratagem the box sits in: collected per owner, then the boxes are removed.
    errata: dict[int, list[str]] = {}
    for entry in main.select("div.errata"):
        box = entry.find_parent(class_="faqErrataSpoiler")
        if box is None:
            continue
        owner = _errata_owner(box)
        wrapper = entry.parent if entry.parent is not box else entry
        text = _el_text(wrapper)
        if owner is None:
            heading = box.find_previous("h2", class_=lambda c: c and "outline_header" in c)
            owner = heading
        if owner is not None and text and text not in errata.setdefault(id(owner), []):
            errata[id(owner)].append(text)
    for box in main.select(".faqErrataSpoiler"):
        if box.parent is not None:
            box.decompose()
    for faq_div in seen:
        if faq_div.parent is not None:
            faq_div.decompose()

    top: tuple | None = None  # ("army",) or ("detachment", name, force_disposition)
    subsection: str | None = None
    for el in main.find_all(True):
        if el.parent is None:
            continue  # already taken out of the tree
        classes = el.get("class") or []
        if el.name == "h2":
            if any(c.startswith("outline_header") for c in classes):
                name_text = _wh_text(el)
                dp_tag = el.select_one(".dpPts")
                if el.get("id") == "Army-Rules" or name_text == "Army Rules":
                    top, subsection = ("army",), None
                elif dp_tag is not None:
                    name = _wh_direct_text(el)
                    dp = re.sub(r"\D", "", _wh_text(dp_tag))
                    top, subsection = ("detachment", name, _force_disposition_of(el)), None
                    # "UNIQUE: <tag>" is its own element sitting directly in front of the heading.
                    label = el.find_previous_sibling()
                    unique = ""
                    if label is not None and "H2Unique" in (label.get("class") or []):
                        unique = re.sub(r"(?i)^\s*unique:\s*", "", _wh_text(label))
                    rows["Detachments"].append({
                        "faction": faction, "name": name, "dp": dp, "unique": unique,
                        "errata": "\n".join(errata.get(id(el), []))})
                else:
                    top, subsection = None, None
            else:
                label = _wh_text(el).lower()
                if label.startswith("detachment rule"):
                    subsection = "rules"
                elif label.startswith("enhancement"):
                    subsection = "enhancements"
                elif label.startswith("stratagem"):
                    subsection = "stratagems"
        elif _is_pad_header(el):
            card = el.find_parent("div", class_=lambda c: c and "BreakInsideAvoid" in c)
            if card is None or top is None:
                continue
            name = _wh_text(el)
            el.decompose()  # the name is read; what is left of the card is its description
            description = _el_text(card)
            if top[0] == "army":
                rows["Abilities"].append(
                    {"faction": faction, "name": name, "legend": "", "description": description,
                     "errata": "\n".join(errata.get(id(card), []))})
            elif subsection == "rules":
                rows["Detachment_abilities"].append({
                    "faction": faction, "detachment": top[1], "force_disposition": top[2], "name": name,
                    "legend": "", "description": description,
                    "errata": "\n".join(errata.get(id(card), []))})
        elif el.name == "ul" and "EnhancementsPts" in classes and top and top[0] == "detachment":
            cell = el.find_parent("td") or el.parent
            legend_tag = cell.select_one("p.legend2") if cell is not None else None
            legend = _el_text(legend_tag) if legend_tag is not None else ""
            body = copy.copy(cell)
            for part in body.select("ul.EnhancementsPts, p.legend2"):
                part.decompose()
            description = _el_text(body)
            for li in el.find_all("li", recursive=False):
                spans = li.find_all("span", recursive=False)
                if len(spans) < 2:
                    continue
                is_upgrade = li.select_one(".EnhUpgrade") is not None
                name = _wh_direct_text(spans[0]) if is_upgrade else _wh_text(spans[0])
                cost = re.search(r"\d+", _wh_text(spans[-1]))
                rows["Enhancements & Upgrades"].append({
                    "faction": faction, "detachment": top[1], "name": name,
                    "type": "Upgrade" if is_upgrade else "Enhancement", "legend": legend,
                    "description": description, "cost": cost.group(0) if cost else "",
                    "errata": "\n".join(errata.get(id(cell), []))})
        elif _is_stratagem_wrap(el) and top and top[0] == "detachment":
            name_tag = el.select_one('[class*="Name"]')
            cp_tag = el.select_one('[class$="CP"]')
            text_tag = el.select_one('[class$="TextWrap"]')
            rows["Stratagems"].append({
                "faction": faction, "detachment": top[1],
                "name": _wh_text(name_tag), "cp_cost": _wh_text(cp_tag),
                "description": _el_text(text_tag) if text_tag is not None else "",
                "errata": "\n".join(errata.get(id(el), []))})
    return rows


def parse_wahapedia_source(html: bytes, url: str = "") -> tuple[str, list[dict] | dict]:
    """Figures out which of the two Wahapedia 40k page shapes this is - one or more unit datasheets, or a
    faction's own rules page - and parses it accordingly, so the Factions layout can take either kind of
    URL as a source and combine them into one workbook. Returns ("units", [one rows_by_sheet dict per unit
    on the page]) or ("faction_rules", one rows_by_sheet dict). Raises ValueError if the page is neither.
    """
    soup = BeautifulSoup(html, "html.parser")
    frames = soup.select(".dsOuterFrame.datasheet") or soup.select(".dsOuterFrame")
    if frames:
        faction = _wh_faction_from_url(url)
        return "units", [_parse_unit_frame(frame, faction) for frame in frames]
    main = soup.find(id="wahMainContent")
    if main is not None and any(_wh_text(h2).strip() == "Army Rules" for h2 in main.find_all("h2")):
        return "faction_rules", parse_wahapedia_faction_rules(html, url)
    raise ValueError("this doesn't look like a Wahapedia datasheets or faction-rules page")


def _faction_sheet(wb: Workbook, name: str):
    """The named Datasheets_* sheet in wb, creating it (with its header row written once) if this is the
    first unit to add anything to it - every unit converted in one run appends its own rows to these same
    sheets, so a whole faction ends up as one workbook with one sheet per table, not one workbook per unit."""
    if name in wb.sheetnames:
        return wb[name]
    ws = wb.create_sheet(name)
    for col, header in enumerate(FACTION_SHEET_COLUMNS[name], start=1):
        ws.cell(1, col, header).font = Font(bold=True)
    return ws


# Text columns that are written wrapped, so their own line breaks show in the cell.
_WRAPPED_FACTION_COLUMNS = {"legend", "description", "errata", "question_details", "answer_details"}
_FACTION_CELL_CHARS = 80  # roughly how many characters fit on one line of a wrapped text cell
_FACTION_COLUMN_WIDTH = 70  # Excel column width (in characters) for those cells
_FACTION_LINE_HEIGHT = 15  # points per line of text
_EXCEL_MAX_ROW_HEIGHT = 409  # Excel's own limit: a taller row is cut short


def _wrapped_line_count(text: str) -> int:
    """How many lines a wrapped cell's text takes: its own line breaks, each line long enough to wrap."""
    return sum(max(1, math.ceil(len(line) / _FACTION_CELL_CHARS)) for line in str(text).split("\n")) or 1


def write_faction_rows(wb: Workbook, rows_by_sheet: dict[str, list[dict]]) -> None:
    """Appends parse_wahapedia_unit's rows to wb, one row per dict, in each sheet's own FACTION_SHEET_COLUMNS
    order - called once per unit page converted, so rows from every unit pile up in the same sheets.
    Text columns (see _WRAPPED_FACTION_COLUMNS) are wrapped, and each row is made tall enough for its
    longest one, so the separate lines of a rule show in the cell instead of running on."""
    for sheet_name, rows in rows_by_sheet.items():
        if not rows:
            continue
        ws = _faction_sheet(wb, sheet_name)
        columns = FACTION_SHEET_COLUMNS[sheet_name]
        for row in rows:
            ws.append([row.get(col, "") for col in columns])
            row_number = ws.max_row
            lines = 1
            for index, col in enumerate(columns, start=1):
                if col not in _WRAPPED_FACTION_COLUMNS:
                    continue
                cell = ws.cell(row_number, index)
                cell.alignment = Alignment(wrap_text=True, vertical="top")
                lines = max(lines, _wrapped_line_count(cell.value or ""))
            if lines > 1:
                ws.row_dimensions[row_number].height = min(
                    lines * _FACTION_LINE_HEIGHT + 4, _EXCEL_MAX_ROW_HEIGHT)
        for index, col in enumerate(columns, start=1):
            if col in _WRAPPED_FACTION_COLUMNS:
                ws.column_dimensions[get_column_letter(index)].width = _FACTION_COLUMN_WIDTH


def _apply_datasheet_id(rows_by_sheet: dict[str, list[dict]], unit_id: int) -> None:
    """Swaps every row's placeholder id (parse_wahapedia_unit's own slug, used only so every row it builds
    agrees with every other) for the real, persistent numeric id assign_unit_id gives this unit."""
    for row in rows_by_sheet.get("Datasheets", []):
        row["id"] = unit_id
    for sheet_name, rows in rows_by_sheet.items():
        if sheet_name == "Datasheets":
            continue
        for row in rows:
            row["datasheet_id"] = unit_id


# ---------------------------------------------------------------- faction/unit id registry
# A faction converted once should be recognised the next time its own units (or a sibling unit of the same
# faction) are converted, so every datasheet a RulesForge Game Pack ever sees keeps one stable id rather
# than a fresh one every run - this is the persistent half of the id scheme parse_wahapedia_unit's own
# per-run slug (_wh_slug_id) stands in for until assign_unit_id replaces it (see _apply_datasheet_id).
#
# Faction ids start at FACTION_ID_STEP and climb by it for each new faction (10000, 20000, 30000, ...); a
# faction's own units start at its id plus UNIT_ID_OFFSET (so a faction's first unit always has its
# faction's id with its last four digits replaced by "1000" - e.g. faction 20000's first unit is 21000) and
# climb by 1 from there, leaving room for up to UNIT_ID_OFFSET * 9 units before the next faction's own
# block begins.
FACTION_ID_STEP = 10000
UNIT_ID_OFFSET = 1000


def _faction_registry_path() -> str:
    """Where faction/unit ids persist between runs - one small file in the user's own home folder, not
    tied to any particular output file or folder, so it's found again however the app is next pointed at
    a faction."""
    return os.path.join(os.path.expanduser("~"), ".html2excel", "faction_ids.json")


def load_faction_registry(path: str | None = None) -> dict:
    """{"next_faction_id": ..., "factions": {"<faction name>": {"id": ..., "next_unit_id": ..., "units":
    {"<unit name>": <id>, ...}, "next_rule_id": ..., "rules": {"<kind>::<name>": <id>, ...}}}}. "rules"
    covers every faction-level row parse_wahapedia_faction_rules can produce (an Army Rule ability, a
    Detachment, a Detachment Rule ability, an Enhancement, a Stratagem) sharing one id sequence that starts
    at the faction's own id (see assign_rule_id) - separate from "units"'s own sequence, which starts 1000
    higher (see UNIT_ID_OFFSET), so the two never collide regardless of which kind a run converts first.
    Starts empty if the file doesn't exist yet, or can't be read as the shape above (a hand-edited or
    corrupted file is treated as empty rather than raising). A registry saved before faction rules existed
    (no "next_rule_id"/"rules" on a faction's entry) is backfilled here rather than erroring, so an older
    save still works once the faction's own units are converted again."""
    path = path or _faction_registry_path()
    try:
        with open(path, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        if isinstance(data, dict) and isinstance(data.get("factions"), dict):
            data.setdefault("next_faction_id", FACTION_ID_STEP)
            for entry in data["factions"].values():
                entry.setdefault("next_unit_id", entry["id"] + UNIT_ID_OFFSET)
                entry.setdefault("units", {})
                entry.setdefault("next_rule_id", entry["id"])
                entry.setdefault("rules", {})
            return data
    except (OSError, ValueError):
        pass
    return {"next_faction_id": FACTION_ID_STEP, "factions": {}}


def save_faction_registry(registry: dict, path: str | None = None) -> None:
    path = path or _faction_registry_path()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(registry, fh, indent=2, sort_keys=True)


def assign_unit_id(registry: dict, faction: str, unit: str, log=lambda msg: None) -> int:
    """The persistent numeric id for this (faction, unit) pair - creating the faction's own entry in
    registry if this is the first time it's been seen, and the unit's own entry under it likewise (see the
    module note above for the numbering scheme) - and logging which happened either way, so a conversion's
    log says plainly whether each faction and unit was already known or is new. A blank faction name (the
    page's own URL didn't look like a Wahapedia factions page) falls back to "Unknown Faction" rather than
    silently merging every such unit under one blank key."""
    faction_key = faction.strip() or "Unknown Faction"
    unit_key = unit.strip() or "Unknown Unit"
    factions = registry.setdefault("factions", {})
    entry = factions.get(faction_key)
    if entry is None:
        faction_id = registry.get("next_faction_id", FACTION_ID_STEP)
        registry["next_faction_id"] = faction_id + FACTION_ID_STEP
        entry = factions[faction_key] = {
            "id": faction_id, "next_unit_id": faction_id + UNIT_ID_OFFSET, "units": {},
            "next_rule_id": faction_id, "rules": {},
        }
        log(f"Faction: {faction_key} (new, id {faction_id})")
    else:
        log(f"Faction: {faction_key} (already converted, id {entry['id']})")

    units = entry.setdefault("units", {})
    if unit_key in units:
        unit_id = units[unit_key]
        log(f"  Unit: {unit_key} (already converted, id {unit_id})")
    else:
        unit_id = entry.get("next_unit_id", entry["id"] + UNIT_ID_OFFSET)
        entry["next_unit_id"] = unit_id + 1
        units[unit_key] = unit_id
        log(f"  Unit: {unit_key} (new, id {unit_id})")
    return unit_id


def assign_rule_id(registry: dict, faction: str, kind: str, name: str, log=lambda msg: None) -> int:
    """The persistent numeric id for this faction-level rule - an Army Rule ability (kind "ability"), a
    Detachment itself (kind "detachment"), a Detachment Rule ability (kind "detachment_ability"), an
    Enhancement (kind "enhancement") or a Stratagem (kind "stratagem"). All five kinds share ONE id
    sequence per faction, starting at the faction's own id and climbing by 1 for each new one found -
    "faction rules start at the beginning" - which is why a faction's units (assign_unit_id) start 1000
    higher instead of at 0: that gap is the room left for a faction's own rules. kind+name together are the
    lookup key, so a Stratagem and an Enhancement that happen to share a name are still tracked separately."""
    faction_key = faction.strip() or "Unknown Faction"
    rule_key = f"{kind}::{name.strip() or 'Unknown'}"
    factions = registry.setdefault("factions", {})
    entry = factions.get(faction_key)
    if entry is None:
        faction_id = registry.get("next_faction_id", FACTION_ID_STEP)
        registry["next_faction_id"] = faction_id + FACTION_ID_STEP
        entry = factions[faction_key] = {
            "id": faction_id, "next_unit_id": faction_id + UNIT_ID_OFFSET, "units": {},
            "next_rule_id": faction_id, "rules": {},
        }
        log(f"Faction: {faction_key} (new, id {faction_id})")
    else:
        entry.setdefault("next_rule_id", entry["id"])
        entry.setdefault("rules", {})
        log(f"Faction: {faction_key} (already converted, id {entry['id']})")

    rules = entry["rules"]
    label = kind.replace("_", " ").capitalize()
    if rule_key in rules:
        rule_id = rules[rule_key]
        log(f"  {label}: {name} (already converted, id {rule_id})")
    else:
        rule_id = entry["next_rule_id"]
        entry["next_rule_id"] = rule_id + 1
        rules[rule_key] = rule_id
        log(f"  {label}: {name} (new, id {rule_id})")
    return rule_id


def _apply_rule_ids(rows_by_sheet: dict[str, list[dict]], registry: dict, faction: str,
                    log=lambda msg: None) -> None:
    """Assigns every faction-rule row parse_wahapedia_faction_rules produced its own persistent id (see
    assign_rule_id), in the same order they appear on the page: every Army Rule ability first (there's
    only ever one such section, and it always comes first), then each Detachment in turn - its own row,
    then its own Detachment Rule(s), Enhancements and Stratagems, in that order, stamping its own id onto
    each of those rows as detachment_id so they can still be linked back to their own Detachments row."""
    for row in rows_by_sheet.get("Abilities", []):
        row["id"] = assign_rule_id(registry, faction, "ability", row["name"], log=log)
    for det_row in rows_by_sheet.get("Detachments", []):
        det_name = det_row["name"]
        det_row["id"] = assign_rule_id(registry, faction, "detachment", det_name, log=log)
        for sheet_name, kind in (("Detachment_abilities", "detachment_ability"),
                                 ("Enhancements & Upgrades", "enhancement"), ("Stratagems", "stratagem")):
            for row in rows_by_sheet.get(sheet_name, []):
                if row.get("detachment") == det_name and "id" not in row:
                    # An Enhancements & Upgrades row's own type ("Enhancement" or "Upgrade") picks which
                    # registry bucket - "enhancement" or "upgrade" - its id and log line fall under,
                    # instead of always logging an Upgrade as if it were an Enhancement.
                    row_kind = kind if kind != "enhancement" else row.get("type", "Enhancement").lower()
                    row["id"] = assign_rule_id(registry, faction, row_kind, row["name"], log=log)
                    row["detachment_id"] = det_row["id"]


# ---------------------------------------------------------------- public API
def export_folder_for(out_path: str) -> str:
    """Folder that receives the workbook and the HTML/CSS files when saving with HTML.

    For a chosen name such as ~/Desktop/websites.xlsx this is ~/Desktop/websites/.
    """
    return os.path.splitext(out_path)[0]


# ---------------------------------------------------------------- core rules (Wahapedia's "Core Rules" page)
# The "core_rules" layout, for Wahapedia's own core rules page: one sheet per chapter, one row per heading or
# FAQ/Errata box, in the same spirit as the faction sheets. Chapters are the numbered outline headings
# (01 Core Concepts ... 25 Muster Armies) plus the un-numbered Introduction and the BASIC RULES super header
# (named "Basic Rules"); the other super headers only group chapters and are dropped. An un-numbered outline
# heading inside a chapter is a subchapter (Attack Sequence Examples). Each picture is written into the text
# where it sits as "[image: images/<name>.png]" and saved, cropped, to an images/ folder beside the workbook.
CORE_RULES_COLUMNS = ("Section", "Subchapter", "Heading", "Level", "Text")
CORE_RULES_KEPT_SUPER = {"BASIC RULES"}
_CORE_SKIP_CLASSES = {"page_ads_wrapper", "page_ads_br1", "page_ads_br2", "page_ads_br3",
                      "page_breaker_ads", "noprint"}
_CORE_SKIP_IMG_CLASSES = {"logo2", "book_img", "img-inv"}   # phase logos, book cover, report icons
_CORE_SKIP_IMG_FILES = {"ArrowRight.png"}                  # decorative arrow, used as a separator
_CORE_BREAK_TAGS = {"p", "div", "ul", "ol", "table", "tr", "blockquote", "section", "article", "dl",
                    "dt", "dd", "hr", "caption", "h1", "h2", "h3", "h4", "h5", "h6"}
_CORE_EMPTY_OK = {"Chapter", "Section", "Sub-heading", "Subchapter"}


def _heading_title(tag: Tag) -> str:
    """A heading's own text, without its section number badge."""
    clone = copy.copy(tag)
    for el in clone.select(".h_number, .h_number_red, .h_number_red2"):
        el.decompose()
    return re.sub(r"\s+", " ", clone.get_text(" ")).strip()


def _is_heading(tag: Tag) -> bool:
    if tag.name not in ("h2", "h3"):
        return False
    classes = set(tag.get("class") or [])
    return bool(classes & {"super_header", "outline_header"}) or tag.has_attr("id") \
        or tag.find(class_=["h_number", "h_number_red", "h_number_red2"]) is not None


def _tidy_core_text(raw: str) -> str:
    text = raw.replace("\xa0", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r" *\n *", "\n", text)
    return re.sub(r"\n{3,}", "\n\n", text).strip()


class _CoreRulesWalk:
    """Walks the core rules page in document order and collects one row per heading or FAQ/Errata box."""

    def __init__(self, base_url: str):
        self.base_url = base_url
        self.started = False          # nothing counts before the Introduction heading (the Books list is skipped)
        self.row: dict | None = None
        self.chapter = ""
        self.subchapter = ""
        self.section = ""
        self.heading = ""
        self.rows_by_sheet: dict[str, list[dict]] = {}
        self.images: dict[str, str] = {}       # file name -> absolute URL
        self.image_names: dict[str, str] = {}  # absolute URL -> file name

    # ---- rows
    def _new_row(self, level: str, section: str, heading: str, subchapter: str) -> None:
        self.row = {"section": section, "subchapter": subchapter, "heading": heading,
                    "level": level, "parts": []}
        self.rows_by_sheet[self.chapter].append(self.row)

    def _start_chapter(self, sheet: str, title: str) -> None:
        self.chapter = sheet
        self.rows_by_sheet.setdefault(sheet, [])
        self.subchapter = self.section = ""
        self.heading = title
        self._new_row("Chapter", "", title, "")

    def _add(self, text: str) -> None:
        if self.row is not None:
            self.row["parts"].append(text)

    # ---- headings
    def _on_heading(self, tag: Tag) -> None:
        classes = set(tag.get("class") or [])
        title = _heading_title(tag)
        num_tag = tag.find(class_=["h_number", "h_number_red", "h_number_red2"])
        number_match = re.match(r"\s*(\d+(?:\.\d+)*)", num_tag.get_text(" ")) if num_tag else None
        number = number_match.group(1) if number_match else ""
        if "super_header" in classes:
            if self.started and title.upper() in CORE_RULES_KEPT_SUPER:
                self._start_chapter(title.title(), title.title())
            return
        if "outline_header" in classes:
            if not number:
                if title == "Introduction":
                    self.started = True
                    self._start_chapter("Introduction", "Introduction")
                elif self.started:                       # un-numbered: a subchapter of the current chapter
                    self.subchapter = self.heading = title
                    self.section = ""
                    self._new_row("Subchapter", "", title, title)
                return
            if self.started:
                self._start_chapter(f"{number} {title}", title)
            return
        if not self.started:
            return
        if number:
            self.section = number
        self.heading = title
        self._new_row("Section" if tag.name == "h2" else "Sub-heading", self.section, title, self.subchapter)

    # ---- FAQ / Errata boxes (they belong to the section they sit in)
    def _on_faq(self, box: Tag) -> None:
        head = box.find(class_="faqErrataHead")
        h3 = head.find("h3") if head else None
        kind = "Errata" if h3 is not None and "errata" in h3.get_text().lower() else "FAQ"
        body = box.find(class_="faqErrataSpoilerBody") or box
        self._new_row(kind, self.section, self.heading, self.subchapter)
        self._walk(body)
        self._new_row("Continued", self.section, self.heading, self.subchapter)

    # ---- pictures
    def _image_name(self, absolute: str, filename: str) -> str:
        if absolute in self.image_names:
            return self.image_names[absolute]
        stem = re.sub(r"[^\w.-]+", "_", os.path.splitext(filename)[0]).strip("_") or "image"
        taken = {n.lower() for n in self.images}
        name, n = f"{stem}.png", 2
        while name.lower() in taken:
            name, n = f"{stem}_{n}.png", n + 1
        self.images[name] = absolute
        self.image_names[absolute] = name
        return name

    def _on_image(self, tag: Tag) -> None:
        src = (tag.get("src") or "").strip()
        if not src or src.startswith("data:"):
            return
        filename = unquote(urlparse(src).path).rsplit("/", 1)[-1]
        if set(tag.get("class") or []) & _CORE_SKIP_IMG_CLASSES or filename in _CORE_SKIP_IMG_FILES:
            return
        absolute = urljoin(self.base_url, src) if self.base_url else src
        self._add(f"\n[image: images/{self._image_name(absolute, filename)}]\n")

    # ---- the walk
    @staticmethod
    def _skip(tag: Tag) -> bool:
        if tag.name in ("script", "style", "noscript", "button", "svg", "select", "input"):
            return True
        classes = set(tag.get("class") or [])
        if classes & _CORE_SKIP_CLASSES or any(c.startswith("wah-report") for c in classes):
            return True
        if str(tag.get("id") or "").startswith("tooltip_content"):
            return True
        return is_hidden(tag)

    def _walk(self, node: Tag) -> None:
        for child in node.children:
            if type(child) is NavigableString:
                self._add(re.sub(r"\s+", " ", str(child)))
                continue
            if not isinstance(child, Tag) or self._skip(child):
                continue
            if _is_heading(child):
                self._on_heading(child)
                continue
            if "faqErrataSpoiler" in (child.get("class") or []):
                if self.row is not None:
                    self._on_faq(child)
                continue
            if child.name == "img":
                self._on_image(child)
                continue
            if child.name == "br":
                self._add("\n")
                continue
            if child.name in ("td", "th") and child.find_previous_sibling(["td", "th"]) is not None:
                self._add(" | ")
            breaks = child.name in _CORE_BREAK_TAGS or child.name == "li"
            if breaks:
                self._add("\n- " if child.name == "li" else "\n")
            self._walk(child)
            if breaks:
                self._add("\n")

    def finish(self) -> dict[str, list[dict]]:
        out: dict[str, list[dict]] = {}
        for sheet, rows in self.rows_by_sheet.items():
            final = []
            for row in rows:
                text = _tidy_core_text("".join(row["parts"]))
                if not text and row["level"] not in _CORE_EMPTY_OK:
                    continue
                final.append({"Section": row["section"], "Subchapter": row["subchapter"],
                              "Heading": row["heading"], "Level": row["level"], "Text": text})
            out[sheet] = final
        return out


def parse_wahapedia_core_rules(html: bytes, url: str = "") -> tuple[dict[str, list[dict]], dict[str, str]]:
    """Wahapedia's "Core Rules" page -> (rows per chapter sheet, {image file name: absolute image URL}).
    See the note above _CoreRulesWalk. Raises ValueError if the page has no Introduction heading to start from."""
    soup = BeautifulSoup(html, "html.parser")
    walk = _CoreRulesWalk(url)
    # The whole body, not wahMainContent: on the live page that wrapper closes before the later chapters (Command
    # Phase onward), so starting there drops them. Nothing before the Introduction heading counts (see _CoreRulesWalk).
    walk._walk(soup.body or soup)
    rows_by_sheet = walk.finish()
    if not walk.started:
        raise ValueError("this doesn't look like Wahapedia's core rules page (no Introduction heading)")
    return rows_by_sheet, walk.images


def write_core_rules_rows(wb: Workbook, rows_by_sheet: dict[str, list[dict]]) -> None:
    """One sheet per chapter, headed by CORE_RULES_COLUMNS. Text and heading cells are wrapped, and each row
    is made tall enough for its text, the same way the faction sheets are."""
    widths = {"Section": 10, "Subchapter": 26, "Heading": 30, "Level": 14, "Text": 100}
    for sheet_name, rows in rows_by_sheet.items():
        ws = wb.create_sheet(_sheet_name(wb, sheet_name))
        for index, col in enumerate(CORE_RULES_COLUMNS, start=1):
            ws.cell(1, index, col).font = Font(bold=True)
            ws.column_dimensions[get_column_letter(index)].width = widths[col]
        for row in rows:
            ws.append([row[col] for col in CORE_RULES_COLUMNS])
            row_number = ws.max_row
            for index, col in enumerate(CORE_RULES_COLUMNS, start=1):
                if col in ("Heading", "Text"):
                    ws.cell(row_number, index).alignment = Alignment(wrap_text=True, vertical="top")
            lines = _wrapped_line_count(row["Text"])
            if lines > 1:
                ws.row_dimensions[row_number].height = min(lines * _FACTION_LINE_HEIGHT + 4, _EXCEL_MAX_ROW_HEIGHT)
        ws.freeze_panes = "A2"


def _save_core_rules(wb: Workbook, results: list, out_path: str, images: dict, log=print,
                     cancel: threading.Event | None = None) -> list:
    """The core_rules workbook and its images, in one folder: <name>/<name>.xlsx with <name>/images/*.png.
    An image that can't be downloaded is logged; its name is still in the cell where it belongs."""
    folder = export_folder_for(out_path)
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, os.path.basename(workbook_path(out_path)))
    wb.save(path)
    log(f"Saved {path}")
    if images:
        images_dir = os.path.join(folder, "images")
        os.makedirs(images_dir, exist_ok=True)
        saved = failed = 0
        for name, (url, referer) in images.items():
            if cancel and cancel.is_set():
                break
            try:
                raw = _read_image_bytes(url, referer)
                png, _, _ = prepare_full_detail_image(raw, trim=True)
                with open(os.path.join(images_dir, name), "wb") as fh:
                    fh.write(png)
                saved += 1
            except Exception as exc:
                failed += 1
                log(f"  Image not saved ({exc}): {name}")
        msg = f"  {saved} image(s) saved to {images_dir}"
        if failed:
            msg += f"; {failed} could not be downloaded (their names stay in the cells)"
        log(msg)
    return results


SOURCES = ("general", "wahapedia")


def convert_sources(sources: list[str], out_path: str,
                    log=print, borders: bool = True,
                    cancel: threading.Event | None = None,
                    include_images: bool = True, trim_images: bool = True,
                    save_html: bool = False, layout: str = "kill_teams",
                    source: str = "general") -> list[SiteResult]:
    """Convert each URL / local HTML file into one unstyled workbook, named after out_path.

    layout "kill_teams" (the default): each page gets "Original Output" (styled) and "Adjusted Output" (unstyled,
    sizes changed) sheets, then the chapter sheets from split_kill_team (kill team, ploys, faction equipment,
    datacards). layout "rules": one sheet per page. See the workbook notes above.

    source "general" (the default) sizes everything from the page's own CSS. source "wahapedia" additionally
    applies wahapedia_override_css() - wahapedia's own structural classes (see WAHAPEDIA_CLASS_SIZES), pinned to
    the sizes this converter expects, regardless of what the page's own cascade computes for them.

    With save_html, the workbook, the HTML, its stylesheets and the images (with include_images) go into
    export_folder_for(out_path). Those images are saved for the HTML only; they are not written into the
    workbook.

    Kill Team layout only, separately from save_html/include_images above: every picture that falls on
    one of the three split sheets (between the kill team's own chapter heading and the end of its last
    datacard - split_kill_team already cuts the page there) is downloaded, cropped to its own content and
    written as "[image: images/<file>.png]", RulesForge's own convention for a page picture (see
    js/rules-viewer.js in Taptap91/40K-Gameforge), in place of the picture itself. The cropped PNGs are
    saved to an images/ folder beside workbook_path(out_path) - the file the split sheets go into - so
    dropping that file and its images/ folder into a RulesForge Game Pack together is enough to show them.
    A crop whose own encoded size passes RULESFORGE_IMAGE_FLAG_BYTES is logged as large rather than shrunk;
    see _embed_rulesforge_images.

    A source that fails is logged and skipped. Raises RuntimeError if nothing converts.
    If `cancel` is set, stops before the next source and saves nothing.
    """
    if layout not in LAYOUTS:
        raise ValueError(f"layout must be one of {LAYOUTS}, not {layout!r}")
    if source not in SOURCES:
        raise ValueError(f"source must be one of {SOURCES}, not {source!r}")
    wb = Workbook()
    wb.remove(wb.active)
    # Kill Team layout only: a second workbook for the sheets split_kill_team divides the page
    # into ("<Name>", "Faction Rules", "Datacards", ...), saved separately from "Original Output"/
    # "Adjusted Output" (which move to raw_workbook_path's "_output" file in that case) - see
    # workbook_path. Left empty (and never saved) for "rules" layout.
    wb_split = Workbook()
    wb_split.remove(wb_split.active)
    # Factions layout only: the faction/unit id registry (see assign_unit_id) persists between runs, so a
    # faction or unit converted before is recognised and keeps its id rather than being given a new one.
    faction_registry = load_faction_registry() if layout == "factions" else None
    # core_rules layout only: image file name -> (absolute image URL, page URL), downloaded at the end.
    core_images: dict[str, tuple[str, str]] = {}
    results: list[SiteResult] = []
    # result index, label, html, stylesheets, base URL, (image URL, trimmed PNG or None)
    to_save: list[tuple[int, str, bytes, StyleSheets, str, list[tuple[str, bytes | None]]]] = []
    image_cache: dict = {}
    raw_images: dict[str, bytes] = {}  # image URL -> original bytes
    # Kill Team layout only: every "[image: ...]" picture collected across every source this run converts
    # (filename, PNG bytes), written to the images/ folder beside the split-sheet workbook once all sources
    # are done; and the ones among them worth a human's attention (filename, width, height, byte size).
    rf_manifest: list[tuple[str, bytes]] = []
    rf_flagged: list[tuple[str, int, int, int]] = []

    for src in sources:
        if cancel and cancel.is_set():
            log("Cancelled; nothing was saved.")
            return results
        created: list = []  # (workbook, sheet) made for this source, removed if it fails
        try:
            log(f"Fetching {src} …")
            label, data, location, base = load_source(src)
            if layout == "factions":
                # A completely separate path from everything below: there's no page styling to read
                # meaning from here (see the module note above parse_wahapedia_unit) - just named CSS
                # classes to read data out of directly. Every source in this run adds its own rows to the
                # same wb, so a whole faction's worth of units AND its own rules end up as one workbook,
                # regardless of how many source pages (or of which of the two page kinds below) it took to
                # gather them. parse_wahapedia_source figures out which kind this source is - it's either
                # a unit datasheets page (one source page can itself hold many units - a collated
                # "datasheets.html" faction page has one per unit, back to back, confirmed live: 36 on the
                # Adeptus Custodes page - so every unit found on it gets its own id and its own log line,
                # not just the first) or the faction's own rules page (Army Rules, Detachments, each with
                # its own Detachment Rule(s)/Enhancements/Stratagems) - so the user can add both a
                # datasheets URL and the faction's own rules URL as sources in the same run and get them
                # combined into the one workbook they asked for, rather than converting each separately.
                kind, parsed = parse_wahapedia_source(data, url=src)
                if kind == "units":
                    unit_names = []
                    total_rows = total_sheets = 0
                    for rows_by_sheet in parsed:
                        unit = rows_by_sheet["Datasheets"][0]["name"] if rows_by_sheet["Datasheets"] else label
                        faction = (rows_by_sheet["Datasheets"][0]["faction"]
                                   if rows_by_sheet["Datasheets"] else "")
                        unit_id = assign_unit_id(faction_registry, faction, unit, log=log)
                        _apply_datasheet_id(rows_by_sheet, unit_id)
                        write_faction_rows(wb, rows_by_sheet)
                        total_sheets += sum(1 for v in rows_by_sheet.values() if v)
                        total_rows += sum(len(v) for v in rows_by_sheet.values())
                        unit_names.append(f"{unit} (id {unit_id})")
                    log(f"  {total_rows} row(s) across {total_sheets} sheet(s), {len(parsed)} unit(s)")
                    summary = ", ".join(unit_names) if len(unit_names) <= 3 else (
                        f"{len(unit_names)} units ({unit_names[0]}, ..., {unit_names[-1]})")
                else:  # "faction_rules"
                    rows_by_sheet = parsed
                    faction = rows_by_sheet["Abilities"][0]["faction"] if rows_by_sheet["Abilities"] else (
                        rows_by_sheet["Detachments"][0]["faction"] if rows_by_sheet["Detachments"] else "")
                    _apply_rule_ids(rows_by_sheet, faction_registry, faction, log=log)
                    write_faction_rows(wb, rows_by_sheet)
                    n_sheets = sum(1 for v in rows_by_sheet.values() if v)
                    n_rows = sum(len(v) for v in rows_by_sheet.values())
                    n_detachments = len(rows_by_sheet["Detachments"])
                    log(f"  {n_rows} row(s) across {n_sheets} sheet(s), {n_detachments} detachment(s)")
                    # More than a couple of Detachments but nothing at all in any of the sheets that sit
                    # under them is a sign that this page's markup doesn't match what this parser looks
                    # for (its own class names can differ by faction or by game edition - see the
                    # dsColorGradAC note above _parse_unit_frame's own h3 check) rather than the page
                    # genuinely having none of this content, so it's worth a clear flag rather than a
                    # quietly thin workbook.
                    if n_detachments > 2 and not any(rows_by_sheet[s] for s in (
                            "Abilities", "Detachment_abilities", "Enhancements & Upgrades", "Stratagems")):
                        log("  WARNING: no Abilities, Detachment Rules, Enhancements/Upgrades or "
                            "Stratagems were found on this page at all - its markup likely doesn't match "
                            "what this converter looks for (it may use different class names for this "
                            "faction or game edition); the Detachments sheet alone is not a sign anything "
                            "went wrong, but double-check this page's content got through.")
                    summary = f"Faction rules ({n_detachments} detachment(s))"
                results.append(SiteResult(src, True, f"{summary} added to the faction workbook"))
                continue
            if layout == "core_rules":
                # Wahapedia's own "Core Rules" page: one sheet per chapter (see parse_wahapedia_core_rules).
                rows_by_sheet, page_images = parse_wahapedia_core_rules(data, url=base)
                write_core_rules_rows(wb, rows_by_sheet)
                for name, url in page_images.items():
                    core_images.setdefault(name, (url, base))
                n_rows = sum(len(v) for v in rows_by_sheet.values())
                log(f"  {len(rows_by_sheet)} chapter sheet(s), {n_rows} row(s), {len(page_images)} image(s)")
                results.append(SiteResult(src, True, f"{len(rows_by_sheet)} chapter sheet(s), "
                                                     f"{len(page_images)} image(s)"))
                continue
            sheets = collect_stylesheets(data, base, location, log=log, cancel=cancel)
            if sheets.texts:
                log(f"  {len(sheets.texts)} stylesheet(s) found")
            # The page as its stylesheets render it: what is hidden by CSS stays out, and orange words keep their colour.
            # Wahapedia's own classes (added last, so they win) override that where its CSS can't be trusted.
            css_texts = list(sheets.texts) + ([wahapedia_override_css()] if source == "wahapedia" else [])
            title, blocks = parse_html(data, base_url=base, css_texts=css_texts)
            image_pairs: list[tuple[str, bytes | None]] = []
            if include_images and save_html:
                embedded, failed = fetch_images(blocks, referer=location, log=log, cancel=cancel,
                                                trim=trim_images, cache=image_cache, raw_store=raw_images)
                log(f"  {embedded} image(s)" + (f" ({failed} skipped)" if failed else "") + " saved with the HTML")
                image_pairs = [(b.src, b.png) for b in iter_images(blocks)]
            n_tables = sum(isinstance(b, TableBlock) for b in blocks)
            if layout == "kill_teams":
                # The whole page, styled as the page shows it.
                ws = wb.create_sheet(_sheet_name(wb, "Original Output"))
                created.append((wb, ws))
                write_sheet(ws, _with_contents_struck(blocks), heading=title, url=src, borders=borders, pictures=False)
                log(f"  {ws.title}")
                # The whole page again, unstyled, with the sizes changed (the same mapping as the chapter sheets).
                ws = wb.create_sheet(_sheet_name(wb, "Adjusted Output"))
                created.append((wb, ws))
                whole = _drop_redundant_title_headings(unstyled_blocks(_trim_to_page_body(blocks), layout, full_page=True))
                whole = _title_case_faction_rules(whole)
                cards_from = _datacards_start(whole)
                whole_sheet = whole[:cards_from] + _datacard_layout(whole[cards_from:]) if cards_from is not None else whole
                write_sheet(ws, whole_sheet, heading="", url="", borders=borders, cards_from=cards_from)
                log(f"  {ws.title}")
                # Chapters are split on these already-bucketed (Adjusted Output) sizes, not the
                # page's raw CSS sizes: a real page's own CSS can render a chapter heading at any
                # point size (capped at 28pt), so only the bucketed 18/16/14/12/11 ladder is a
                # reliable signal for "this is a chapter heading".
                _, sheets_of_page = split_kill_team(whole)
                # One running counter and one download cache per kill team, shared across its three
                # sheets, so a picture used more than once is only fetched once and every file name
                # stays unique; the stem names every file after the kill team itself (its own sheet is
                # always first - see split_kill_team), matching RulesForge's own per-doc naming.
                rf_cache: dict = {}
                rf_counter = [0]
                slug_base = _rulesforge_image_stem(sheets_of_page[0]["name"] if sheets_of_page else title)
                n_images_before = len(rf_manifest)
                for part in sheets_of_page:
                    ws = wb_split.create_sheet(_sheet_name(wb_split, part["name"]))
                    created.append((wb_split, ws))
                    part_blocks = unstyled_blocks(part["blocks"], layout, keep_large=part["datacards"])
                    part_blocks = _normalize_chapter_headings(part_blocks)
                    # The Datacards sheet is split into per-operative cards and a [datacard: ...] line is
                    # built for each (see _write_datacards_sheet) rather than needing the duplicated-name
                    # convention _datacard_layout exists for - that stays only for Adjusted Output above.
                    part_blocks = _embed_rulesforge_images(part_blocks, referer=location, slug_base=slug_base,
                                                           counter=rf_counter, cache=rf_cache, manifest=rf_manifest,
                                                           flagged=rf_flagged, log=log, cancel=cancel)
                    write_sheet(ws, part_blocks, heading="", url="", borders=borders, cards=part["datacards"])
                    log(f"  {ws.title}")
                n_images = len(rf_manifest) - n_images_before
                if n_images:
                    log(f"  {n_images} image(s) cropped for the split sheets")
                chapters = sheets_of_page
            else:
                ws = wb.create_sheet(_sheet_name(wb, label))
                created.append((wb, ws))
                write_sheet(ws, unstyled_blocks(blocks, layout), heading="", url="", borders=borders)
                log(f"  {ws.title}")
                chapters = []
            msg = f"{len(chapters)} chapter sheet(s), {n_tables} table(s), {len(blocks) - n_tables} text block(s)"
            results.append(SiteResult(src, True, msg))
            if save_html:
                to_save.append((len(results) - 1, label, data, sheets, base, image_pairs))
        except Exception as exc:  # keep going with the other sites
            for wb_, ws in created:
                wb_.remove(ws)
            log(f"  FAILED: {exc}")
            results.append(SiteResult(src, False, str(exc)))

    if cancel and cancel.is_set():
        log("Cancelled; nothing was saved.")
        return results
    if faction_registry is not None:
        save_faction_registry(faction_registry)
    if not any(r.ok for r in results):
        raise RuntimeError("No pages could be converted, so no file was saved.")
    if layout == "core_rules":
        return _save_core_rules(wb, results, out_path, core_images, log=log, cancel=cancel)
    folder = export_folder_for(out_path) if save_html else None
    # Kill Team layout: "Original Output"/"Adjusted Output" move to the "_output" file, so the
    # chosen name itself (workbook_path) is free for the split sheets below. "rules" layout has
    # no split sheets, so wb keeps the chosen name as it always has.
    path = raw_workbook_path(out_path) if layout == "kill_teams" else workbook_path(out_path)
    if folder:
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, os.path.basename(path))
    else:
        os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    wb.save(path)
    log(f"Saved {path}")
    if wb_split.sheetnames:
        # Only a Kill Team layout ever puts sheets on wb_split; "rules" layout leaves it empty,
        # so nothing is written for it.
        # The split sheets go in a folder of their own (kill_team_delivery_path), holding just the
        # workbook and its images/ folder - the two things a RulesForge Game Pack needs for one kill
        # team, nothing else (the raw "_output" workbook, any saved HTML/CSS, stay outside it) - so
        # the whole folder is one self-contained piece a volunteer can drag straight into
        # packs/incoming/.../Kill Teams/ (see Taptap91/40K-Gameforge's own incoming/README.md).
        split_path = kill_team_delivery_path(out_path)
        if folder:
            split_path = os.path.join(folder, os.path.relpath(split_path, os.path.dirname(out_path) or "."))
        delivery_dir = os.path.dirname(split_path)
        os.makedirs(delivery_dir, exist_ok=True)
        wb_split.save(split_path)
        log(f"Saved {split_path}")
        if rf_manifest:
            images_dir = os.path.join(delivery_dir, "images")
            os.makedirs(images_dir, exist_ok=True)
            for filename, png in rf_manifest:
                with open(os.path.join(images_dir, filename), "wb") as fh:
                    fh.write(png)
            log(f"Saved {len(rf_manifest)} image(s) to {images_dir}")
            if rf_flagged:
                log(f"  {len(rf_flagged)} of them may be worth a closer look (large enough to slow a load):")
                for filename, w, h, size in rf_flagged:
                    log(f"    {filename}: {size // 1024} KB at {w}x{h}px")

    if folder:
        used: set[str] = set()
        for index, label, data, sheets, base, image_pairs in to_save:
            # A space is kept, so the saved page name reads in normal text (e.g. "Nemesis Claw").
            name = re.sub(r"[^\w .-]+", "_", label).strip("_ ") or "page"
            stem, n = name, 2
            while stem.lower() in used:
                stem, n = f"{name}_{n}", n + 1
            used.add(stem.lower())

            files_dir = f"{stem}_files"
            # Originals are what the saved HTML links to, so it renders like the site.
            # Trimmed copies are the versions placed in the Excel sheet, kept for reference.
            trimmed_for: dict[str, bytes] = {}
            for url, png in image_pairs:
                if png and url not in trimmed_for:
                    trimmed_for[url] = png
            img_map: dict[str, str] = {}
            used_images: set[str] = set()
            used_trimmed: set[str] = set()
            for url in dict.fromkeys(url for url, _ in image_pairs):  # unique, in page order
                if url not in raw_images:
                    continue  # not downloaded: the HTML keeps pointing at the web
                raw = raw_images[url]
                base_name = os.path.basename(urlparse(url).path) or "image"
                name = _unique_file_name(base_name, used_images, _image_extension(raw, base_name))
                originals_dir = os.path.join(folder, files_dir, "originals")
                os.makedirs(originals_dir, exist_ok=True)
                with open(os.path.join(originals_dir, name), "wb") as fh:
                    fh.write(raw)
                img_map[url] = f"{files_dir}/originals/{name}"
                if url in trimmed_for:
                    trimmed_dir = os.path.join(folder, files_dir, "trimmed")
                    os.makedirs(trimmed_dir, exist_ok=True)
                    trimmed_name = _unique_file_name(os.path.splitext(name)[0] + ".png",
                                                     used_trimmed)
                    with open(os.path.join(trimmed_dir, trimmed_name), "wb") as fh:
                        fh.write(trimmed_for[url])
            html_bytes = build_saved_html(data, base, sheets.link_map, files_dir, img_map)
            html_path = os.path.join(folder, stem + ".html")
            with open(html_path, "wb") as fh:
                fh.write(html_bytes)
            if sheets.files:
                css_dir = os.path.join(folder, files_dir)
                os.makedirs(css_dir, exist_ok=True)
                for file_name, text in sheets.files.items():
                    with open(os.path.join(css_dir, file_name), "w", encoding="utf-8") as fh:
                        fh.write(text)
                log(f"Saved {len(sheets.files)} stylesheet(s) to {css_dir}")
            results[index].html_path = html_path
            log(f"Saved HTML: {html_path}")
    return results
