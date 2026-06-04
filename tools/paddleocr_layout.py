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
import sys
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
        blocks.append({"type": "text", "text": str(text), "confidence": score, "box": box})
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
                blocks.append({"type": "text", "box": box, "text": text, "confidence": confidence})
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
    if width * height > page_area * 0.72:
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
    }


def _extract_drawing_blocks(page):
    blocks = []
    try:
        drawings = page.get_drawings()
    except Exception:
        return blocks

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
            blocks.append({
                "type": "separator",
                "text": "",
                "confidence": 1.0,
                "box": [x0, y0, x1, max(y1, y0 + 1.0)],
                "coordinate_scale": 1,
                "color": stroke or fill or "808080",
            })
        elif fill and _is_meaningful_fill(fill) and width >= 12 and height >= 8 and (width * height) <= (page.rect.width * page.rect.height * 0.22):
            blocks.append({
                "type": "shape",
                "text": "",
                "confidence": 1.0,
                "box": [x0, y0, x1, y1],
                "coordinate_scale": 1,
                "color": stroke,
                "fill": fill,
            })
    return blocks


def _contains_rtl_chars(text):
    """Return True if text contains Arabic-script or Hebrew-script characters."""
    for ch in text:
        cp = ord(ch)
        if (0x0590 <= cp <= 0x08FF) or (0xFB50 <= cp <= 0xFEFF) or (0xFE70 <= cp <= 0xFEFF):
            return True
    return False

def _to_logical_order(visual_rtl_text):
    # Do NOT reorder - PyMuPDF already provides logical order for well-formed PDFs.
    return visual_rtl_text
# def _to_logical_order(visual_rtl_text):
#     """
#     Convert visually-ordered RTL text (as extracted from PDF) to logical Unicode order.
#     When python-bidi is available it uses the Unicode Bidi Algorithm.
#     When not available it returns the text unchanged (C# RTL properties handle rendering).
#     """
#     if not visual_rtl_text or not _contains_rtl_chars(visual_rtl_text):
#         return visual_rtl_text
#     if _BIDI_AVAILABLE:
#         try:
#             # get_display converts visual -> logical by reversing the bidi algorithm.
#             # base_dir='R' treats the paragraph as RTL.
#             return _bidi_get_display(visual_rtl_text, base_dir='R')
#         except Exception:
#             pass
#     return visual_rtl_text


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


def _extract_native_blocks(page, out_dir, page_no):
    try:
        data = page.get_text("dict")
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

            rtl_line = _line_is_rtl(spans)

            # PyMuPDF returns spans in visual order (right-to-left on page for RTL text).
            # To get stable Unicode text we must:
            #   - For RTL lines: keep spans as-is, then reverse the resulting string.
            #   - For LTR lines: use spans left-to-right (sort by x0).
            # We then join them into a single text block per line so downstream C# code
            # never needs to re-sort individual spans, eliminating the reversal bug.
            if rtl_line:
                # Spans are in visual right-to-left order for RTL.
                ordered_spans = spans
            else:
                # Sort LTR spans left-to-right by their left edge.
                ordered_spans = sorted(spans, key=lambda s: (s.get("bbox") or [0])[0])

            # Build one text block per line with correct logical ordering.
            parts = []
            for span in ordered_spans:
                t = str(span.get("text", ""))
                if t:
                    parts.append(t)

            line_text = " ".join(parts).strip() if rtl_line else "".join(parts)
            # For RTL, PyMuPDF sometimes includes trailing/leading spaces in spans;
            # clean them up and re-join with a single space as word separator.
            if rtl_line:
                line_text = " ".join(p.strip() for p in parts if p.strip())
                # Reverse the entire string to convert visual order -> logical order.
                line_text = line_text[::-1]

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
            dominant = max(ordered_spans, key=lambda s: len(str(s.get("text", ""))))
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

    blocks.extend(_extract_drawing_blocks(page))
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


def main():
    Path("static").mkdir(parents=True, exist_ok=True)
    Path(__file__).resolve().parent.joinpath("static").mkdir(parents=True, exist_ok=True)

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
        if not native_text_blocks:
            if ocr is None:
                try:
                    from paddleocr import PaddleOCR
                    ocr, actual_lang = _make_ocr(PaddleOCR, requested_lang)
                except Exception as exc:
                    print("Could not initialize PaddleOCR. Details: " + str(exc), file=sys.stderr)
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
