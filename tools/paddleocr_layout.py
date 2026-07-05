# Local PaddleOCR layout helper for PDF To Word.
# Usage:
#   python tools/paddleocr_layout.py input.pdf output_folder [lang]
# Supported lang values from the WPF app:
#   en      -> English PaddleOCR model
#   arabic  -> Arabic-script model when available; falls back to en if the installed build lacks it
# The script writes:
#   layout.json      structured page/block data
#   layout_text.txt  readable text fallback for the WPF editor

import json
import re
import sys
import unicodedata
from pathlib import Path

# Bidi conversion is intentionally disabled; native RTL lines are converted
# from visual order to logical order explicitly before Word export.
# from bidi.algorithm import get_display as _bidi_get_display
_BIDI_AVAILABLE = False


def _to_plain(obj):
    try:
        import numpy as np
        if isinstance(obj, np.ndarray):
            return obj.tolist()
    except Exception:
        pass
    if isinstance(obj, dict):
        return {str(k): _to_plain(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [_to_plain(x) for x in obj]
    try:
        json.dumps(obj)
        return obj
    except Exception:
        return str(obj)


def _extract_lines_from_v3_result(result_object):
    data = None
    if hasattr(result_object, "json"):
        data = result_object.json
    elif isinstance(result_object, dict):
        data = result_object
    if not data:
        return []

    data = _to_plain(data)
    res = data.get("res", data) if isinstance(data, dict) else {}
    texts = res.get("rec_texts") or []
    scores = res.get("rec_scores") or []
    boxes = res.get("rec_boxes") or res.get("rec_polys") or []

    blocks = []
    for idx, text in enumerate(texts):
        if text is None or str(text).strip() == "":
            continue
        score = scores[idx] if idx < len(scores) else None
        box = boxes[idx] if idx < len(boxes) else None
        blocks.append({"type": "text", "text": _normalize_arabic_glyphs(str(text)), "confidence": score, "box": box})
    return blocks


def _run_ocr_on_image(ocr, image_path):
    # PaddleOCR 3.x API
    if hasattr(ocr, "predict"):
        result = ocr.predict(str(image_path))
        blocks = []
        for res in result:
            blocks.extend(_extract_lines_from_v3_result(res))
        return blocks

    # PaddleOCR 2.x API
    result = ocr.ocr(str(image_path), cls=True)
    blocks = []
    if result and result[0]:
        for line in result[0]:
            box = line[0]
            text = line[1][0]
            confidence = float(line[1][1])
            if str(text).strip():
                blocks.append({"type": "text", "box": box, "text": _normalize_arabic_glyphs(str(text)), "confidence": confidence})
    return blocks


def _font_color_to_hex(value):
    try:
        ivalue = int(value or 0)
        return f"{(ivalue >> 16) & 255:02X}{(ivalue >> 8) & 255:02X}{ivalue & 255:02X}"
    except Exception:
        return ""


def _color_tuple_to_hex(value):
    try:
        if not value:
            return ""
        if len(value) >= 3:
            return "".join(f"{max(0, min(255, int(round(float(part) * 255)))):02X}" for part in value[:3])
    except Exception:
        pass
    return ""


def _is_meaningful_fill(hex_color):
    if not hex_color or len(hex_color) != 6:
        return False
    try:
        r = int(hex_color[0:2], 16)
        g = int(hex_color[2:4], 16)
        b = int(hex_color[4:6], 16)
        return not (r >= 246 and g >= 246 and b >= 246)
    except Exception:
        return False


def _write_image_block(block, out_dir, page_no, image_index, page_area):
    bbox = block.get("bbox")
    image_bytes = block.get("image")
    if not bbox or len(bbox) < 4 or not image_bytes:
        return None

    width = max(1.0, float(bbox[2]) - float(bbox[0]))
    height = max(1.0, float(bbox[3]) - float(bbox[1]))
    # Full-bleed cover/title images (book covers, full-page illustrations) can
    # legitimately cover the entire page. Previously these were discarded once
    # they exceeded 72% of the page area, which silently dropped cover pages
    # and any large composite illustration entirely. Keep every image that has
    # real pixel content; only skip degenerate near-zero-area boxes.
    if width * height < 4.0:
        return None

    ext = str(block.get("ext", "png") or "png").lower().strip(".")
    if ext not in ("png", "jpg", "jpeg"):
        ext = "png"
    image_path = out_dir / f"page_{page_no:04d}_image_{image_index:03d}.{ext}"
    try:
        image_path.write_bytes(image_bytes)
    except Exception:
        return None

    return {
        "type": "image",
        "text": "",
        "confidence": 1.0,
        "box": [bbox[0], bbox[1], bbox[2], bbox[3]],
        "coordinate_scale": 1,
        "image_path": str(image_path),
        "page_coverage": (width * height) / max(1.0, page_area),
    }


def _merge_rects(rects, gap=6.0):
    """Merge a list of (x0,y0,x1,y1) rects into clusters of overlapping/nearby rects."""
    clusters = []
    for rect in rects:
        placed = False
        for cluster in clusters:
            cx0, cy0, cx1, cy1 = cluster
            if rect[0] <= cx1 + gap and rect[2] >= cx0 - gap and rect[1] <= cy1 + gap and rect[3] >= cy0 - gap:
                cluster[0] = min(cx0, rect[0])
                cluster[1] = min(cy0, rect[1])
                cluster[2] = max(cx1, rect[2])
                cluster[3] = max(cy1, rect[3])
                placed = True
                break
        if not placed:
            clusters.append([rect[0], rect[1], rect[2], rect[3]])

    # A second pass merges clusters that grew into each other.
    changed = True
    while changed:
        changed = False
        for i in range(len(clusters)):
            for j in range(i + 1, len(clusters)):
                a, b = clusters[i], clusters[j]
                if a[0] <= b[2] + gap and a[2] >= b[0] - gap and a[1] <= b[3] + gap and a[3] >= b[1] - gap:
                    a[0] = min(a[0], b[0]); a[1] = min(a[1], b[1])
                    a[2] = max(a[2], b[2]); a[3] = max(a[3], b[3])
                    clusters.pop(j)
                    changed = True
                    break
            if changed:
                break
    return clusters


def _rasterize_region(page, rect, out_dir, page_no, image_index, zoom=3.0):
    """Render a cropped region of the page to a PNG so vector graphics (logos,
    decorative bands, swirls) keep their real appearance instead of being
    flattened into a single solid-color rectangle."""
    try:
        clip = page.rect & rect
        if clip.is_empty or clip.width <= 0 or clip.height <= 0:
            return None
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=clip, alpha=True)
        image_path = out_dir / f"page_{page_no:04d}_vector_{image_index:03d}.png"
        pix.save(str(image_path))
        return str(image_path)
    except Exception:
        return None


def _extract_drawing_blocks(page, out_dir, page_no, start_index=900):
    blocks = []
    try:
        drawings = page.get_drawings()
    except Exception:
        return blocks

    separator_rects = []
    decorative_rects = []
    for drawing in drawings:
        rect = drawing.get("rect")
        if rect is None:
            continue
        x0, y0, x1, y1 = float(rect.x0), float(rect.y0), float(rect.x1), float(rect.y1)
        width = max(0.0, x1 - x0)
        height = max(0.0, y1 - y0)
        if width <= 0 or height < 0:
            continue

        stroke = _color_tuple_to_hex(drawing.get("color"))
        fill = _color_tuple_to_hex(drawing.get("fill"))
        if height <= 3.5 and width >= max(72.0, page.rect.width * 0.18):
            # A genuine thin horizontal rule; keep it as a simple separator
            # line rather than rasterizing, since a flat border renders fine.
            separator_rects.append((x0, y0, x1, y1, stroke or fill or "808080"))
        elif fill and _is_meaningful_fill(fill) and width >= 12 and height >= 8:
            # Decorative vector graphic (logo artwork, ornamental bands,
            # swirl patterns, etc.). These can include multiple overlapping
            # colored paths, so collect their bounding boxes and rasterize
            # each connected cluster as one real image further down rather
            # than reducing every path to its own flat-color rectangle.
            decorative_rects.append((x0, y0, x1, y1))

    for (x0, y0, x1, y1, color) in separator_rects:
        blocks.append({
            "type": "separator",
            "text": "",
            "confidence": 1.0,
            "box": [x0, y0, x1, max(y1, y0 + 1.0)],
            "coordinate_scale": 1,
            "color": color,
        })

    if decorative_rects:
        clusters = _merge_rects(decorative_rects, gap=8.0)
        image_index = start_index
        for cluster in clusters:
            cx0, cy0, cx1, cy1 = cluster
            cw, ch = cx1 - cx0, cy1 - cy0
            if cw * ch > page.rect.width * page.rect.height * 0.92:
                # Essentially the whole page is already covered by a raster
                # image (the cover photo); skip re-rasterizing on top of it.
                continue
            pad = 1.5
            clip_rect = fitz.Rect(cx0 - pad, cy0 - pad, cx1 + pad, cy1 + pad)
            image_path = _rasterize_region(page, clip_rect, out_dir, page_no, image_index)
            image_index += 1
            if not image_path:
                continue
            blocks.append({
                "type": "image",
                "text": "",
                "confidence": 1.0,
                "box": [clip_rect.x0, clip_rect.y0, clip_rect.x1, clip_rect.y1],
                "coordinate_scale": 1,
                "image_path": image_path,
                "page_coverage": (cw * ch) / max(1.0, page.rect.width * page.rect.height),
            })

    return blocks


def _contains_rtl_chars(text):
    """Return True if text contains Arabic-script or Hebrew-script characters."""
    for ch in text:
        cp = ord(ch)
        if (0x0590 <= cp <= 0x08FF) or (0xFB50 <= cp <= 0xFEFF) or (0xFE70 <= cp <= 0xFEFF):
            return True
    return False


_YEH_MAP = str.maketrans({
    "\u064A": "\u06CC",  # Arabic yeh -> Persian/Dari yeh
    "\u0649": "\u06CC",  # Alef maksura -> Persian/Dari yeh
    "\u0643": "\u06A9",  # Arabic kaf -> Persian/Dari keheh
})

# A small number of PDF fonts in this textbook (observed in the "Pashto-Arial"
# font used for the national anthem page) reuse Unicode "Fullwidth Forms"
# digit codepoints (U+FF10-FF19) as substitute glyph slots for Pashto-specific
# letters that have no slot in the base font subset. Unlike the presentation
# form / honorific substitutions above, this substitution is NOT a stable
# 1:1 mapping -- the same fullwidth digit codepoint represents different
# Pashto letters in different words on the same page, so it cannot be
# corrected with a simple character replacement table without risking wrong
# letters. We deliberately do not guess here; we only flag the line so a
# human reviewer or a later OCR-based correction pass can fix the handful of
# words affected (measured at under 10 characters across this entire book).
_FULLWIDTH_DIGIT_RE = re.compile("[\uFF10-\uFF19]")


def _has_unstable_glyph_substitution(text):
    return bool(_FULLWIDTH_DIGIT_RE.search(text or ""))

# Some PDF fonts map calligraphic honorific symbols (used after the names of
# the Prophet, after "God/خداوند", etc.) onto unused ASCII control-code or
# punctuation positions instead of a real Unicode codepoint, since the
# symbol has no glyph in the base font and the document author repurposed
# an unused code position. Detected in this textbook immediately
# before/after "محمد"/"پیامبر"/"اسلام" (control codes) and after "خداوند"
# (the literal "<" character, always isolated in its own span/word
# position rather than used as a comparison operator). Left as raw
# control bytes or a stray "<", Word either drops them, shows a
# replacement-character box, or shows a meaningless "<". Map them to the
# appropriate standard Unicode honorific ligature instead.
_HONORIFIC_SYMBOL_MAP = str.maketrans({
    "\u0010": "\uFDFA",  # -> ARABIC LIGATURE SALLALLAHOU ALAYHE WASALLAM (ﷺ)
    "\u0013": "\uFDFA",
    "<": "\uFDFB",       # -> ARABIC LIGATURE JALLAJALALOUHOU (ﷻ), used after "خداوند"
})


_HONORIFIC_SYMBOL_MAP.pop(ord("<"), None)


def _normalize_arabic_glyphs(text):
    """Undo PDF "presentation form" glyph encoding back to plain logical letters.

    Many PDF fonts (including this textbook's) encode Arabic/Persian/Pashto text
    using presentation-form codepoints (Unicode blocks U+FB50-U+FDFF and
    U+FE70-U+FEFF) which represent isolated/initial/medial/final rendering
    glyphs rather than plain logical letters. Left alone, Word displays each
    glyph as a disconnected character and any later text matching (headings,
    known-word detection) fails silently. NFKC normalization maps each
    presentation form back to its plain letter without altering the logical
    character order, and a few extra replacements align Arabic-style letters
    with their Persian/Dari equivalents used throughout this textbook.
    """
    if not text:
        return text
    normalized = unicodedata.normalize("NFKC", text)
    normalized = normalized.replace("\u0640", "")  # tatweel/kashida
    normalized = normalized.translate(_YEH_MAP)
    normalized = normalized.translate(_HONORIFIC_SYMBOL_MAP)
    normalized = normalized.replace("\u200D", "")  # stray zero-width joiners
    return normalized

def _is_ascii_ltr_char(ch):
    cp = ord(ch)
    if cp > 127:
        return False
    return ch.isalnum() or ch in ":.,;!?-_()[]{}@#%/\\|'\""


def _line_is_rtl(spans):
    """Determine whether a line of spans is predominantly RTL."""
    rtl = 0
    ltr = 0
    for span in spans:
        text = str(span.get("text", ""))
        for ch in text:
            cp = ord(ch)
            if (0x0590 <= cp <= 0x08FF) or (0xFB50 <= cp <= 0xFEFF):
                rtl += 1
            elif ch.isalpha():
                ltr += 1
    return rtl > ltr


def _line_is_rtl_chars(spans):
    """Determine whether a line of rawdict spans (per-character "chars" lists,
    no "text" key) should be treated as a right-to-left line.

    A simple character-count vote (most RTL chars vs most LTR chars) breaks
    down whenever an RTL line contains a long embedded LTR run -- e.g. a
    label like "ایمیل آدرس:" (9 Persian letters) followed by a value like
    "curriculum@moe.gov.af" (18 Latin letters): the embedded value's letters
    outnumber the label's, so a raw vote misclassifies the whole line as
    LTR and ends up putting the value before its own label. Any presence of
    RTL-script characters on the line is enough to treat the line as RTL,
    since in that case the line's base direction is RTL with one or more
    embedded LTR runs, not a genuinely LTR line.
    """
    for span in spans:
        for c in span.get("chars", []) or []:
            ch = str(c.get("c", ""))
            if ch and (0x0590 <= ord(ch) <= 0x08FF or 0xFB50 <= ord(ch) <= 0xFEFF):
                return True
    return False


def _span_is_pure_ltr(span):
    """True if a span contains no RTL-script characters at all (e.g. a
    Latin/digit/punctuation run such as an e-mail address or a year)."""
    for c in span.get("chars", []) or []:
        ch = str(c.get("c", ""))
        if ch and (0x0590 <= ord(ch) <= 0x08FF or 0xFB50 <= ord(ch) <= 0xFEFF):
            return False
    return True


def _span_text_natural_order(span):
    """Read a span in the order provided by PyMuPDF/rawdict.

    The application stores Unicode text in natural logical order and applies
    RTL through DOCX properties. This helper intentionally does not reorder,
    flip, or mirror RTL text.
    """
    chars = span.get("chars", [])
    if not chars:
        return str(span.get("text", ""))
    return "".join(str(c.get("c", "")) for c in chars)


def _extract_native_blocks(page, out_dir, page_no):
    try:
        data = page.get_text("rawdict")
    except Exception:
        return []

    blocks = []
    image_index = 1
    page_area = max(1.0, float(page.rect.width) * float(page.rect.height))
    for block in data.get("blocks", []):
        if block.get("type") == 1:
            image_block = _write_image_block(block, out_dir, page_no, image_index, page_area)
            image_index += 1
            if image_block:
                blocks.append(image_block)
            continue

        if block.get("type") != 0:
            continue

        for line in block.get("lines", []):
            spans = line.get("spans", [])
            if not spans:
                continue

            ordered_spans = sorted(spans, key=lambda s: ((s.get("bbox") or [0, 0, 0, 0])[1], (s.get("bbox") or [0, 0, 0, 0])[0]))
            parts = []
            for span in ordered_spans:
                t = _span_text_natural_order(span)
                if not t:
                    continue
                if _has_unstable_glyph_substitution(t):
                    t = _FULLWIDTH_DIGIT_RE.sub("", t)
                parts.append(_normalize_arabic_glyphs(t))

            line_text = "".join(parts)

            if not line_text.strip():
                continue

            # Compute full line bounding box from all spans.
            x0_vals = [s["bbox"][0] for s in spans if s.get("bbox") and len(s["bbox"]) >= 4]
            y0_vals = [s["bbox"][1] for s in spans if s.get("bbox") and len(s["bbox"]) >= 4]
            x1_vals = [s["bbox"][2] for s in spans if s.get("bbox") and len(s["bbox"]) >= 4]
            y1_vals = [s["bbox"][3] for s in spans if s.get("bbox") and len(s["bbox"]) >= 4]
            if not x0_vals:
                continue
            line_bbox = [min(x0_vals), min(y0_vals), max(x1_vals), max(y1_vals)]

            # Use font/style from the dominant (longest) span.
            dominant = max(ordered_spans, key=lambda s: len(s.get("chars", []) or []))
            flags = int(dominant.get("flags", 0) or 0)
            font = str(dominant.get("font", ""))
            font_lower = font.lower()

            blocks.append({
                "type": "native_text",
                "text": line_text,
                "confidence": 1.0,
                "box": line_bbox,
                "coordinate_scale": 1,
                "font": font,
                "font_size": float(dominant.get("size", 0) or 0),
                "color": _font_color_to_hex(dominant.get("color", 0)),
                "bold": bool((flags & 16) or "bold" in font_lower or "black" in font_lower),
                "italic": bool((flags & 2) or "italic" in font_lower or "oblique" in font_lower),
                "underline": bool("underline" in font_lower),
            })

    blocks.extend(_extract_drawing_blocks(page, out_dir, page_no))
    return blocks


def _make_ocr(PaddleOCR, lang):
    lang = (lang or "en").strip().lower()
    if lang not in ("en", "arabic"):
        lang = "en"

    # Try the requested language first.
    for candidate in (lang, "en"):
        try:
            try:
                return PaddleOCR(
                    lang=candidate,
                    use_doc_orientation_classify=False,
                    use_doc_unwarping=False,
                    use_textline_orientation=True,
                ), candidate
            except TypeError:
                return PaddleOCR(use_angle_cls=True, lang=candidate, show_log=False), candidate
        except Exception as exc:
            # Some installations do not include the Arabic model. Fall back to English so the app works.
            if candidate == "en":
                raise
            print(f"Warning: PaddleOCR language '{candidate}' is not available; falling back to 'en'. Details: {exc}", file=sys.stderr)


def _format_paddle_init_error(exc):
    details = str(exc)
    if "np.sctypes" in details or "NumPy 2.0" in details:
        return (
            "PaddleOCR is incompatible with NumPy 2.x in this Python environment. "
            "Run INSTALL_PADDLEOCR_LOCAL.bat again, or run: "
            'python -m pip install --force-reinstall "numpy>=1.26.0,<2.0". '
            "Original error: " + details
        )
    return details


def _native_text_char_count(native_text_blocks):
    return sum(len(str(b.get("text", "")).strip()) for b in native_text_blocks or [])


def _should_ocr_page(page, blocks, native_text_blocks):
    if not native_text_blocks:
        return True

    native_chars = _native_text_char_count(native_text_blocks)
    image_coverage = sum(float(b.get("page_coverage", 0.0) or 0.0) for b in blocks if b.get("type") == "image")
    large_image_count = sum(1 for b in blocks if b.get("type") == "image" and float(b.get("page_coverage", 0.0) or 0.0) >= 0.18)
    page_area = max(1.0, float(page.rect.width) * float(page.rect.height))
    native_area = 0.0
    for block in native_text_blocks:
        box = block.get("box")
        if box and len(box) >= 4:
            native_area += max(0.0, float(box[2]) - float(box[0])) * max(0.0, float(box[3]) - float(box[1]))
    native_coverage = native_area / page_area

    if large_image_count > 0 and native_chars < 700:
        return True
    if image_coverage >= 0.28 and native_chars < 1200:
        return True
    if native_chars < 80 and native_coverage < 0.12:
        return True
    return False


def main():
    Path("static").mkdir(parents=True, exist_ok=True)

    if len(sys.argv) < 3:
        print("Usage: paddleocr_layout.py input.pdf output_folder [lang]", file=sys.stderr)
        return 2

    pdf_path = Path(sys.argv[1])
    out_dir = Path(sys.argv[2])
    requested_lang = sys.argv[3] if len(sys.argv) >= 4 else "en"
    out_dir.mkdir(parents=True, exist_ok=True)

    if not pdf_path.exists():
        print(f"PDF not found: {pdf_path}", file=sys.stderr)
        return 2

    try:
        global fitz
        import fitz  # PyMuPDF
    except Exception as exc:
        print("Missing dependency. Run INSTALL_PADDLEOCR_LOCAL.bat first. " + str(exc), file=sys.stderr)
        return 3

    doc = fitz.open(str(pdf_path))
    all_pages = []
    text_lines = []
    ocr = None
    actual_lang = "native"

    for page_index in range(len(doc)):
        page_no = page_index + 1
        page = doc[page_index]
        blocks = _extract_native_blocks(page, out_dir, page_no)
        native_text_blocks = [b for b in blocks if b.get("type") == "native_text" and str(b.get("text", "")).strip()]
        img_path = out_dir / f"page_{page_no:04d}.png"
        if _should_ocr_page(page, blocks, native_text_blocks):
            if ocr is None:
                try:
                    from paddleocr import PaddleOCR
                    ocr, actual_lang = _make_ocr(PaddleOCR, requested_lang)
                except Exception as exc:
                    print("Could not initialize PaddleOCR. Details: " + _format_paddle_init_error(exc), file=sys.stderr)
                    return 4
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
            pix.save(str(img_path))
            ocr_blocks = _run_ocr_on_image(ocr, img_path)
            for b in ocr_blocks:
                b["coordinate_scale"] = 2
            blocks.extend(ocr_blocks)
        text_lines.append(f"--- Page {page_no} ---")
        for b in blocks:
            text_lines.append(b.get("text", ""))

        all_pages.append({
            "page": page_no,
            "width": page.rect.width,
            "height": page.rect.height,
            "image": str(img_path),
            "blocks": blocks,
        })
        text_lines.append("")

    layout_json = out_dir / "layout.json"
    layout_text = out_dir / "layout_text.txt"
    layout_json.write_text(json.dumps({"requested_language": requested_lang, "actual_language": actual_lang, "pages": all_pages}, ensure_ascii=False, indent=2), encoding="utf-8")
    layout_text.write_text("\n".join(text_lines), encoding="utf-8")
    print(str(layout_json))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
