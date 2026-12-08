"""Turn a PPTX deck into one HTML page and PNG per slide."""

import argparse
import html
import logging
import math
import os
import re
import shutil
import signal
import subprocess
import tempfile
import zipfile
import time
from pathlib import Path
from urllib.parse import urlparse

import fitz
from pptx import Presentation
from pptx.oxml.ns import qn

log = logging.getLogger("pptx_tool.convert")


STYLE = """body{font:16px/1.55 system-ui,sans-serif;max-width:1050px;margin:2rem auto;padding:0 1rem;color:#222}
article{margin:0 0 3rem}h2{font-size:1.25rem}.slide{position:relative;line-height:0}
.slide img{display:block;width:100%;height:auto}.slide a{position:absolute;display:block;outline-offset:2px}
.slide a:focus-visible{outline:3px solid #1675cc}.notes{white-space:pre-wrap;line-height:1.55}
.page-number{text-align:center;margin:1.4rem 0;color:#555;font-size:14px}
"""

FONTS = {
    "original": None,
    "arial": "Arial,Helvetica,sans-serif",
    "georgia": "Georgia,serif",
    "verdana": "Verdana,Geneva,sans-serif",
    "times": "'Times New Roman',Times,serif",
}


def _safe_url(value):
    value = (value or "").strip()
    try:
        parsed = urlparse(value)
    except ValueError:
        return None
    return value if parsed.scheme.lower() in ("http", "https", "mailto") else None


URL_PATTERN = re.compile(r"(?:https?://|mailto:)[^\s<>\"']+", re.IGNORECASE)


def _note_link(label, url, new_tab):
    target = ' target="_blank" rel="noopener noreferrer"' if new_tab else ""
    return f'<a href="{html.escape(url, quote=True)}"{target}>{html.escape(label)}</a>'


def _linkify_plain_text(text, new_tab):
    parts = []
    cursor = 0
    for match in URL_PATTERN.finditer(text):
        url = match.group().rstrip(".,;:!?)")
        parts.append(html.escape(text[cursor:match.start()]))
        if _safe_url(url):
            parts.append(_note_link(url, url, new_tab))
        else:
            parts.append(html.escape(url))
        cursor = match.start() + len(url)
    parts.append(html.escape(text[cursor:]))
    return "".join(parts)


def _notes_html(frame, new_tab):
    if frame is None:
        return ""

    paragraphs = []
    for paragraph in frame.paragraphs:
        runs = iter(paragraph.runs)
        parts = []
        plain = []
        for child in paragraph._element.content_children:
            url = None
            if child.tag == qn("a:r"):
                run = next(runs)
                try:
                    url = _safe_url(run.hyperlink.address)
                except KeyError:
                    pass
            if url:
                parts.append(_linkify_plain_text("".join(plain), new_tab))
                plain.clear()
                parts.append(_note_link(child.text, url, new_tab))
            else:
                plain.append(child.text)
        parts.append(_linkify_plain_text("".join(plain), new_tab))
        paragraphs.append("".join(parts))
    return "\n".join(paragraphs)


def _shape_links(slide, width, height, new_tab):
    links = []
    for shape in slide.shapes:
        try:
            url = _safe_url(shape.click_action.hyperlink.address)
        except (AttributeError, KeyError, TypeError, ValueError):
            url = None
        if not url:
            continue
        x = max(0, shape.left / width * 100)
        y = max(0, shape.top / height * 100)
        w = min(100 - x, shape.width / width * 100)
        h = min(100 - y, shape.height / height * 100)
        if w <= 0 or h <= 0:
            continue
        target = ' target="_blank" rel="noopener noreferrer"' if new_tab else ""
        links.append(f'<a href="{html.escape(url, quote=True)}"{target} '
                     f'aria-label="Open {html.escape(url, quote=True)}" '
                     f'style="left:{x:.5f}%;top:{y:.5f}%;width:{w:.5f}%;height:{h:.5f}%"></a>')
    return "\n".join(links)


def _pdf_links(page, new_tab):
    links = []
    width, height = page.rect.width, page.rect.height
    target = ' target="_blank" rel="noopener noreferrer"' if new_tab else ""
    for link in page.get_links():
        url = _safe_url(link.get("uri"))
        if not url:
            continue
        box = link["from"] & page.rect
        if box.is_empty:
            continue
        address = html.escape(url, quote=True)
        links.append(
            f'<a href="{address}"{target} aria-label="Open {address}" '
            f'style="left:{100*box.x0/width:.5f}%;top:{100*box.y0/height:.5f}%;'
            f'width:{100*box.width/width:.5f}%;height:{100*box.height/height:.5f}%"></a>'
        )
    return "".join(links)


# Fonts LibreOffice renders with on the server, mapped back to the deck's own fonts for the HTML.
FONT_NAMES = {
    "carlito": "Calibri,Carlito,sans-serif",
    "caladea": "Constantia,Cambria,Caladea,Georgia,serif",
    "liberationserif": "'Times New Roman',Times,'Liberation Serif',serif",
    "liberationsans": "Arial,Helvetica,'Liberation Sans',sans-serif",
    "liberationmono": "'Courier New',Courier,monospace",
    "dejavusans": "Verdana,'DejaVu Sans',sans-serif",
    "dejavuserif": "Georgia,'DejaVu Serif',serif",
}


EMBED_FAMILIES = {
    "carlito": "Carlito", "caladea": "Caladea",
    "liberationserif": "Liberation Serif", "liberationsans": "Liberation Sans",
    "liberationmono": "Liberation Mono", "dejavusans": "DejaVu Sans", "dejavuserif": "DejaVu Serif",
}


def _embed_fonts(used, destination):
    """Copy the fonts used by the slide text next to the pages and return @font-face rules."""
    rules = []
    for key, bold, italic in sorted(used):
        family = EMBED_FAMILIES[key]
        style = " ".join(word for word, on in (("Bold", bold), ("Italic", italic)) if on) or "Regular"
        try:
            path = subprocess.run(["fc-match", "-f", "%{file}", f"{family}:style={style}"],
                                  capture_output=True, text=True, timeout=10).stdout.strip()
        except (OSError, subprocess.SubprocessError):
            continue
        if not path or key not in re.sub(r"[^a-z]", "", Path(path).name.lower()):
            continue
        name = "font-" + Path(path).name
        shutil.copyfile(path, destination / name)
        rules.append(f"@font-face{{font-family:'Slide {family}';src:url({name});"
                     f"font-weight:{'bold' if bold else 'normal'};font-style:{'italic' if italic else 'normal'}}}")
    log.info("stage=embed_fonts files=%d", len(rules))
    return "".join(rules)


def _css_family(span, used=None):
    name = re.sub(r"^[A-Z]{6}\+", "", span["font"]).split("-")[0].split(",")[0]
    key = re.sub(r"[^a-z]", "", name.lower())
    known = FONT_NAMES.get(key)
    if known and used is not None and key in EMBED_FAMILIES:
        used.add((key, bool(span["flags"] & 16), bool(span["flags"] & 2)))
        return f"'Slide {EMBED_FAMILIES[key]}',{known}"
    if known:
        return known
    fallback = "monospace" if span["flags"] & 8 else ("serif" if span["flags"] & 4 else "sans-serif")
    safe = re.sub(r"[^A-Za-z0-9 ]", "", name).strip()
    return f"'{safe}',{fallback}" if safe else fallback


# Bullets drawn with Wingdings/Symbol characters. LibreOffice has no Wingdings fonts and
# drew some of them as check boxes, so they become ordinary Unicode bullets before rendering.
BULLET_MAP = {
    "": "•",  # Wingdings 2 small round bullet
    "": "•", "·": "•",  # Symbol bullet
    "": "▪",  # Wingdings small square
    "": "■",  # Wingdings square
    "": "●",  # Wingdings circle
    "": "➢",  # Wingdings arrowhead
    "": "✓",  # Wingdings check mark
    "": "❖",  # Wingdings diamond cluster
    "": "❏",  # Wingdings hollow box
}
SYMBOL_FONTS = ("wingdings", "webdings", "symbol")
_BULLET = re.compile(r'<a:buFont typeface="([^"]*)"[^>]*/>(\s*)<a:buChar char="([^"]*)"')
_BULLET_PARTS = re.compile(r"ppt/(slides|slideLayouts|slideMasters|notesMasters)/[^/]+\.xml")


def _plain_bullets(source, target):
    """Copy the deck, replacing symbol-font bullets with ordinary Unicode bullets."""
    replaced = 0

    def swap(match):
        nonlocal replaced
        font, space, chars = match.groups()
        if not any(name in font.lower() for name in SYMBOL_FONTS):
            return match.group(0)
        replaced += 1
        plain = "".join(BULLET_MAP.get(char, "•") for char in html.unescape(chars)) or "•"
        typeface = "Arial" if plain in ("•", "▪", "■", "●") else "DejaVu Sans"
        return f'<a:buFont typeface="{typeface}"/>{space}<a:buChar char="{html.escape(plain, quote=True)}"'

    with zipfile.ZipFile(source) as original, zipfile.ZipFile(target, "w") as copy:
        for item in original.infolist():
            data = original.read(item)
            if _BULLET_PARTS.fullmatch(item.filename):
                data = _BULLET.sub(swap, data.decode("utf-8")).encode("utf-8")
            copy.writestr(item, data, compress_type=item.compress_type)
    return replaced


def _slide_text_layer(page, used=None):
    """Copy the slide's PDF text into positioned HTML spans."""
    parts = []
    width, height = page.rect.width, page.rect.height
    flags = fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES
    for block in page.get_text("dict", flags=flags)["blocks"]:
        for line in block.get("lines", []):
            cos, sin = line["dir"]
            angle = math.degrees(math.atan2(sin, cos))
            rotate = (f"transform-origin:0 0;transform:rotate({angle:.3f}deg) translateY(-.8em);"
                      if abs(angle) > 0.05 else "")
            for span in line["spans"]:
                label = span["text"]
                if not label.strip():
                    continue
                x, y = span["origin"]
                font = _css_family(span, used)
                weight = "bold" if span["flags"] & 16 else "normal"
                style = "italic" if span["flags"] & 2 else "normal"
                parts.append(
                    f'<span style="left:{100*x/width:.5f}%;top:{100*y/height:.5f}%;{rotate}'
                    f'font:{style} {weight} {100*span["size"]/width:.5f}cqw {font};'
                    f'color:#{span["color"]:06x}">{html.escape(label)}</span>'
                )
    return "".join(parts)


# Text drawn by the PDF is hidden in the PNG with PDF text render mode 3 (invisible)
# instead of redactions, which took over two minutes per slide on some decks.
_BT = re.compile(rb"(?<![^\s\]\)>}])BT(?=[\s\[\(<\/]|$)")
_TR = re.compile(rb"(?<![^\s])([0-7])(\s+)Tr(?=\s|$)")


def _hide_text(data):
    data = _TR.sub(lambda m: (b"7" if int(m.group(1)) >= 4 else b"3") + m.group(2) + b"Tr", data)
    return _BT.sub(b"BT 3 Tr", data)


def _text_free_copy(pdf_path):
    """Open a copy of the PDF whose text draws invisibly, used only for the PNGs."""
    doc = fitz.open(pdf_path)
    seen = set()
    for page in doc:
        xrefs = list(page.get_contents()) + [item[0] for item in page.get_xobjects()]
        for xref in xrefs:
            if xref in seen or not doc.xref_is_stream(xref):
                continue
            seen.add(xref)
            doc.update_stream(xref, _hide_text(doc.xref_stream(xref)))
    return doc


def _pdf_from_libreoffice(office, source, temp):
    profile = (temp / "lo-profile").as_uri()
    started = time.monotonic()
    proc = subprocess.Popen([office, f"-env:UserInstallation={profile}", "--headless",
                             "--convert-to", "pdf", "--outdir", str(temp), str(source)],
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
                            start_new_session=True)
    try:
        stdout, stderr = proc.communicate(timeout=180)
    except subprocess.TimeoutExpired:
        os.killpg(proc.pid, signal.SIGKILL)
        proc.communicate()
        raise RuntimeError("LibreOffice did not finish within 180 seconds")
    finally:
        try:
            os.killpg(proc.pid, signal.SIGKILL)
        except ProcessLookupError:
            pass
    log.info("stage=libreoffice_pdf seconds=%.1f returncode=%s", time.monotonic() - started, proc.returncode)
    pdf_path = temp / f"{source.stem}.pdf"
    if proc.returncode or not pdf_path.exists():
        raise RuntimeError(f"LibreOffice conversion failed: {stderr or stdout}")
    return pdf_path


def convert(source: Path, destination: Path, *, dpi: int = 144, new_tab: bool = True,
            legacy: bool = False, image_width: int = 607, slide_font: str = "georgia",
            body_font_size: int = 17, create_index: bool = False, progress=None):
    report = progress or (lambda *args: None)
    source = source.resolve()
    if source.suffix.lower() != ".pptx" or not source.is_file():
        raise ValueError("Input must be an existing .pptx file")
    if not 72 <= dpi <= 300:
        raise ValueError("DPI must be between 72 and 300")
    if image_width not in (480, 607, 720) or slide_font not in FONTS or body_font_size not in (14, 17, 20):
        raise ValueError("Invalid display setting")
    office = shutil.which("libreoffice") or shutil.which("soffice")
    if not office:
        mac_office = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
        if mac_office.is_file():
            office = str(mac_office)
    if not office:
        raise RuntimeError("LibreOffice is required to render slides")

    deck = Presentation(source)
    log.info("stage=open_pptx slides=%d size_mb=%.1f", len(deck.slides), source.stat().st_size / 1e6)
    destination.mkdir(parents=True, exist_ok=True)
    pages = []
    used_fonts = set()
    with tempfile.TemporaryDirectory() as temp:
        temp = Path(temp)
        report("libreoffice", 0, len(deck.slides))
        prepared = temp / source.name
        replaced = _plain_bullets(source, prepared)
        log.info("stage=prepare symbol_bullets_replaced=%d", replaced)
        pdf_path = _pdf_from_libreoffice(office, prepared, temp)
        with fitz.open(pdf_path) as pdf:
            if len(pdf) != len(deck.slides):
                raise RuntimeError(f"Slide count mismatch: PPTX {len(deck.slides)}, PDF {len(pdf)}")
            started = time.monotonic()
            raster = _text_free_copy(pdf_path) if legacy else pdf
            log.info("stage=pdf_ready pages=%d pdf_mb=%.1f hide_text=%.2fs",
                     len(pdf), pdf_path.stat().st_size / 1e6, time.monotonic() - started)
            try:
                for index, (slide, page) in enumerate(zip(deck.slides, pdf), 1):
                    report("slides", index - 1, len(pdf))
                    t0 = time.monotonic()
                    png_name = f"background{index}.png" if legacy else f"slide-{index:03}.png"
                    pdf_links = _pdf_links(page, new_tab) if legacy else ""
                    text_layer = _slide_text_layer(page, used_fonts if slide_font == "original" else None) if legacy else ""
                    t1 = time.monotonic()
                    raster[index - 1].get_pixmap(matrix=fitz.Matrix(dpi / 72, dpi / 72),
                                                 alpha=False).save(destination / png_name)
                    log.info("stage=slide n=%d/%d text=%.2fs spans=%d png=%.2fs", index, len(pdf),
                             t1 - t0, text_layer.count("<span"), time.monotonic() - t1)
                    notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
                    links = pdf_links or _shape_links(slide, deck.slide_width, deck.slide_height, new_tab)
                    heading = "" if legacy else f'<h2>Slide {index}</h2>'
                    pages.append(f'<article id="slide-{index}">{heading}'
                                 f'<div class="slide"><img src="{png_name}" alt="Slide {index}">'
                                 f'{text_layer}{links}</div><div class="notes">{_notes_html(notes, new_tab)}</div></article>')
            finally:
                if raster is not pdf:
                    raster.close()
    if legacy:
        override = "" if slide_font == "original" else f";font-family:{FONTS[slide_font]}!important"
        style = _embed_fonts(used_fonts, destination) + STYLE + (
            f'body{{font-family:Arial,sans-serif;font-size:{body_font_size}px;max-width:{max(745, image_width+40)}px;margin:29px auto;padding:0 13px}}'
            f'.slide{{container-type:inline-size;width:min({image_width}px,100%);margin:auto}}'
            f'.slide span{{position:absolute;white-space:pre;transform:translateY(-.8em){override}}}'
            f'.notes{{font-size:{body_font_size}px;line-height:1.3;margin-top:30px}}'
        )
        for index, body in enumerate(pages, 1):
            title = html.escape(source.stem)
            navigation = (f'<nav><a href="index.html">Contents</a></nav>' if create_index else "")
            markup = (
                '<!doctype html><html lang="en"><meta charset="utf-8">'
                '<meta name="viewport" content="width=device-width, initial-scale=1">'
                f'<title>{title} - page {index} of {len(pages)}</title>'
                f'<style>{style}</style><body><main id="pageTable">'
                f'<a id="page{index}"></a>{navigation}{body}'
                f'<div class="page-number">{index} / {len(pages)}</div></main></body></html>'
            )
            (destination / f"pg_{index}.html").write_text(markup, encoding="utf-8")
        if create_index:
            listing = "<ol>" + "".join(f'<li><a href="pg_{n}.html">Page {n}</a></li>' for n in range(1, len(pages)+1)) + "</ol>"
            (destination / "index.html").write_text(
                f'<!doctype html><html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
                f'<title>{title} - Contents</title><style>{style}</style><body><main><h1>{title}</h1>{listing}</main></body></html>',
                encoding="utf-8")
        return len(pages)

    title = html.escape(source.stem)
    head = (f'<!doctype html>\n<html lang="en"><head><meta charset="utf-8">'
            f'<meta name="viewport" content="width=device-width, initial-scale=1">'
            f'<title>{title}</title><style>{STYLE}'
            f'body{{font-family:Arial,sans-serif;font-size:{body_font_size}px;max-width:{max(745, image_width+40)}px}}'
            f'.slide{{width:min({image_width}px,100%);margin:auto}}'
            f'</style></head><body>')
    for index, page in enumerate(pages, 1):
        navigation = "<nav>"
        if index > 1:
            navigation += f'<a href="pg_{index-1}.html">Previous</a> '
        if create_index:
            navigation += '<a href="index.html">Contents</a> '
        if index < len(pages):
            navigation += f' <a href="pg_{index+1}.html">Next</a>'
        navigation += "</nav>"
        (destination / f"pg_{index}.html").write_text(
            head + navigation + page + f'<div class="page-number">{index} / {len(pages)}</div></body></html>', encoding="utf-8")
    if create_index:
        listing = "<ol>" + "".join(f'<li><a href="pg_{n}.html">Slide {n}</a></li>' for n in range(1, len(pages)+1)) + "</ol>"
        (destination / "index.html").write_text(head + f"<h1>{title}</h1>{listing}</body></html>", encoding="utf-8")
    return len(pages)


def main():
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(name)s %(message)s")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--dpi", type=int, default=144)
    parser.add_argument("--same-tab", action="store_true", help="Open slide links in the current tab")
    args = parser.parse_args()
    count = convert(args.pptx, args.output, dpi=args.dpi, new_tab=not args.same_tab)
    print(f"Converted {count} slides to {args.output / 'index.html'} and pg_1.html through pg_{count}.html")


if __name__ == "__main__":
    main()
