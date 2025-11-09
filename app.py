#!/usr/bin/env python3
"""
app.py — updated full script

Changes included:
- Replaced sanitize_filename with a robust, Windows-safe implementation
  (removes control chars, zero-width, forbidden chars, collapses whitespace,
  replaces spaces with underscores, trims trailing dots, and truncates).
- Adds auto-incrementing filename if a file with the same name already exists.
- Keeps all prior functionality (Excel reading, PDF/text rendering with Pango/PIL/ReportLab fallback).
- Safe handling of temporary font file cleanup.

Usage:
- Run in the same environment you were using previously. This file replaces your existing app.py.
"""

import os
import sys
import glob
import io
import re
import unicodedata
import traceback
from io import BytesIO
from tempfile import NamedTemporaryFile
from pathlib import Path

import pandas as pd
import streamlit as st
from reportlab.pdfgen import canvas
from reportlab.pdfbase import ttfonts
from reportlab.pdfbase import pdfmetrics
from reportlab.lib.utils import ImageReader
from pypdf import PdfReader, PdfWriter
from PIL import Image, ImageDraw, ImageFont

# Try optional backends
try:
    from gi.repository import PangoCairo, Pango, cairo  # type: ignore
    PANGO_AVAILABLE = True
except Exception:
    PANGO_AVAILABLE = False

try:
    import pdfplumber
    PDFPLUMBER_AVAILABLE = True
except Exception:
    PDFPLUMBER_AVAILABLE = False

# ---------------- UI / startup ----------------
st.set_page_config(layout="wide", page_title="Batch-print names - numeric coordinates")
st.title("Batch-print names — numeric X/Y placement (PDF preview disabled)")

# Create required directories at startup
static_dir = Path("static")
static_dir.mkdir(exist_ok=True)
output_dir = Path("output_pdfs")
output_dir.mkdir(exist_ok=True)

st.sidebar.write(f"pdfplumber available: {PDFPLUMBER_AVAILABLE} (NOT used for rendering)")
st.sidebar.write(f"Pango available: {PANGO_AVAILABLE}")

st.markdown(
    "PDF preview/rendering has been disabled to avoid rendering errors. "
    "Upload your PDF (multi-page) to allow reading page sizes. "
    "Set X/Y coordinates numerically (points from left / from bottom)."
)

uploaded_pdf = st.file_uploader("Upload PDF (multi-page)", type=["pdf"])
uploaded_excel = st.file_uploader("Upload Excel with names (may include FontSize/X/Y/Color/Centered columns)", type=["xls", "xlsx"])
st.markdown("---")

col_left, col_right = st.columns([2, 1])
with col_left:
    page_index = st.number_input("Select page index (1-based)", min_value=1, value=1, step=1)
    st.info("PDF will NOT be visually previewed. Use numeric X/Y below to place text.")
with col_right:
    font_size = st.number_input("Default font size (points)", min_value=6, max_value=200, value=36)
    color = st.color_picker("Default text color (hex)", "#000000")

st.markdown("Upload TTF (recommended: Mangal).")
uploaded_font = st.file_uploader("Upload .ttf font (optional)", type=["ttf"])
out_folder = st.text_input("Output folder path (absolute)", value=str(Path.cwd() / "output_pdfs"))
os.makedirs(out_folder, exist_ok=True)
st.markdown("---")

# session-state for cached pdf bytes
if "pdf_bytes_cached" not in st.session_state:
    st.session_state.pdf_bytes_cached = None

# ---------------- Helpers ----------------
def _truthy(val):
    if pd.isna(val):
        return False
    v = str(val).strip().lower()
    return v in ("1", "true", "yes", "y", "t")

# Robust sanitize_filename (Windows-safe) and unique filename helper
def sanitize_filename(name: str, max_length: int = 200) -> str:
    """
    Produce a safe filename from `name`.
    - preserves Devanagari and basic letters/digits
    - removes control characters (including newlines)
    - removes Windows-forbidden characters <>:"/\\|?* and zero-width joiners
    - replaces commas/semicolons with space, collapses whitespace
    - replaces spaces with underscore, trims trailing dots/spaces
    - limits length to max_length
    """
    if name is None:
        return "unnamed"
    s = str(name)
    s = unicodedata.normalize("NFC", s)

    # Remove control characters including newline, tab, carriage return
    s = re.sub(r'[\x00-\x1f\x7f-\x9f]+', ' ', s)

    # Replace common separators with space
    s = re.sub(r'[,\;]+', ' ', s)

    # Remove characters forbidden in Windows filenames and zero-width, BOM etc.
    s = re.sub(r'[<>:"/\\|?*\u200b\u200c\u200d\uFEFF]', '', s)

    # Collapse runs of whitespace to single space, trim
    s = re.sub(r'\s+', ' ', s).strip()

    # Replace spaces with underscore for filename
    s = s.replace(' ', '_')

    # Remove trailing dots/spaces (Windows problem)
    s = s.rstrip('. ')

    # Truncate to safe length, leaving room for extension
    if len(s) > max_length:
        s = s[:max_length].rstrip('_-.')

    if not s:
        s = "unnamed"

    return s

def unique_filepath(folder: str, base_name: str, ext: str = ".pdf") -> str:
    """
    Return a unique path in `folder` with base_name and extension ext.
    If file exists, append (1), (2), etc.
    """
    base = base_name
    candidate = os.path.join(folder, base + ext)
    i = 1
    while os.path.exists(candidate):
        candidate = os.path.join(folder, f"{base} ({i}){ext}")
        i += 1
    return candidate

# Prefix removal and normalization helpers (kept from previous script)
import unicodedata as _unicodedata

_REMOVE_PREFIX_TOKENS = [
    r"श्रीमान", r"श्रीमती", r"श्रीमति", r"श्रीमान्", r"श्री", r"सुश्री", r"कु\.",
    r"कुमार", r"कुमारी", r"श्रीमंत", r"डॉ", r"डॉ\.", r"डा\.", r"डा", r"प्रो", r"प्रो\.",
    r"mr", r"mrs", r"ms", r"dr", r"prof", r"shri", r"shree", r"sri", r"smt", r"kumari",
    r"kum\.", r"miss", r"mrs\.", r"mr\.", r"dr\.", r"prof\."
]
TOKEN_PATTERN = r'^(?:' + r'|'.join(_REMOVE_PREFIX_TOKENS) + r')(?=[\s\.\-\:\,]|$)'
_REMOVE_PREFIX_REGEX = re.compile(TOKEN_PATTERN, flags=re.IGNORECASE | re.UNICODE)
_REMOVE_MALFORMED_SHRI_REGEX = re.compile(
    r'^(?:श[\u094D\s]*र[\u093E-\u094C]*|श\s*री|शरी)(?=[\s\.\-\:\,]|$)',
    flags=re.UNICODE
)

def normalize_devanagari_name(s: str) -> str:
    if not isinstance(s, str):
        return s
    s = s.strip()
    s = _unicodedata.normalize("NFC", s)
    s = re.sub(r'[\u200c\u200d\uFEFF\u00A0\u2060]', '', s)
    s = s.replace('\ufeff', '')
    return _unicodedata.normalize("NFC", s)

def strip_all_prefixes(name: str) -> str:
    if not isinstance(name, str):
        return name
    s = name.strip()
    if not s:
        return s
    s = _unicodedata.normalize("NFC", s)
    s = _REMOVE_MALFORMED_SHRI_REGEX.sub("", s)
    s = _REMOVE_PREFIX_REGEX.sub("", s)
    s = re.sub(r'^[\s\-\:\.,]+', '', s)
    return s.strip()

# ---------------- Excel reading / font registration helpers ----------------
def read_names_from_excel(file_bytes: bytes):
    df = pd.read_excel(BytesIO(file_bytes))
    if df.shape[1] == 0:
        return []
    cols = list(df.columns)
    name_col = None
    for c in cols:
        if str(c).strip().lower() in ("name", "naam", "नाम"):
            name_col = c
            break
    if name_col is None:
        name_col = cols[0]
    font_col = x_col = y_col = color_col = centered_col = None
    for c in cols:
        low = str(c).strip().lower()
        if low in ("fontsize", "font_size", "size"):
            font_col = c
        if low in ("x", "x_pos", "xposition", "x_position"):
            x_col = c
        if low in ("y", "y_pos", "yposition", "y_position"):
            y_col = c
        if low in ("color", "colour", "hex"):
            color_col = c
        if low in ("centered", "centre", "center"):
            centered_col = c
    rows = []
    for _, r in df.iterrows():
        name = str(r.get(name_col, "")).strip()
        if name == "" or pd.isna(name):
            continue
        entry = {"name": name}
        try:
            fs = r.get(font_col) if font_col is not None else None
            entry["font_size"] = int(fs) if (fs is not None and not pd.isna(fs)) else None
        except:
            entry["font_size"] = None
        try:
            xv = r.get(x_col) if x_col is not None else None
            entry["x"] = float(xv) if (xv is not None and not pd.isna(xv)) else None
        except:
            entry["x"] = None
        try:
            yv = r.get(y_col) if y_col is not None else None
            entry["y"] = float(yv) if (yv is not None and not pd.isna(yv)) else None
        except:
            entry["y"] = None
        try:
            cv = r.get(color_col) if color_col is not None else None
            entry["color"] = str(cv).strip() if (cv is not None and not pd.isna(cv)) else None
        except:
            entry["color"] = None
        rows.append(entry)
    return rows

def register_font_from_bytes(font_bytes: bytes, desired_name: str = None):
    tmp = NamedTemporaryFile(delete=False, suffix=".ttf")
    tmp.write(font_bytes)
    tmp.flush()
    tmp.close()
    font_path = tmp.name
    font_key = desired_name if desired_name else Path(font_path).stem
    pdfmetrics.registerFont(ttfonts.TTFont(font_key, font_path))
    return font_key, font_path

# ---------------- UI preview of names ----------------
if uploaded_pdf is not None:
    try:
        if st.session_state.pdf_bytes_cached is None:
            st.session_state.pdf_bytes_cached = uploaded_pdf.read()
        pdf_bytes = st.session_state.pdf_bytes_cached
        reader = PdfReader(BytesIO(pdf_bytes))
        st.write(f"PDF has {len(reader.pages)} pages")
        if 1 <= page_index <= len(reader.pages):
            page = reader.pages[page_index - 1]
            media_box = page.mediabox
            st.write(f"Page size: {float(media_box.width):.1f} × {float(media_box.height):.1f} pts")
        else:
            st.error(f"Page index out of range (1..{len(reader.pages)})")
    except Exception as e:
        st.error(f"Unable to read uploaded PDF: {e}")

if uploaded_excel is not None:
    try:
        uploaded_excel.seek(0)
        preview_rows = read_names_from_excel(uploaded_excel.read())
        preview_norm = [strip_all_prefixes(normalize_devanagari_name(r['name'])) for r in preview_rows[:10]]
        if preview_norm:
            st.subheader("Preview (first 10 cleaned names)")
            for i, nm in enumerate(preview_norm, 1):
                st.write(f"{i}. {nm}")
    except Exception as e:
        st.warning(f"Preview read failed: {e}")

st.markdown("---")
col1, col2 = st.columns(2)
with col1:
    default_x = st.number_input("Default X (points from left)", min_value=0.0, value=140.0)
with col2:
    default_y = st.number_input("Default Y (points from bottom)", min_value=0.0, value=200.0)

run_button = st.button("Generate PDFs (use numeric center)")

# -------- Main generation ----------- 
if run_button:
    if uploaded_pdf is None or uploaded_excel is None:
        st.error("Upload both PDF and Excel first.")
        st.stop()

    uploaded_excel.seek(0)
    rows = read_names_from_excel(uploaded_excel.read())
    if not rows:
        st.error("No names found in Excel.")
        st.stop()

    orig_pdf_bytes = st.session_state.pdf_bytes_cached
    reader = PdfReader(BytesIO(orig_pdf_bytes))
    if page_index < 1 or page_index > len(reader.pages):
        st.error("Page index out of range.")
        st.stop()
    page = reader.pages[page_index - 1]
    media_box = page.mediabox
    page_width, page_height = float(media_box.width), float(media_box.height)

    tmp_font_path, font_name = None, None
    try:
        if uploaded_font:
            uploaded_font.seek(0)
            font_bytes = uploaded_font.read()
            key = Path(uploaded_font.name).stem
            font_name, tmp_font_path = register_font_from_bytes(font_bytes, desired_name=key)
            st.success(f"Registered font: {font_name}")
        else:
            candidates = [
                r"C:\Windows\Fonts\Mangal.ttf",
                "/usr/share/fonts/truetype/mangal/Mangal.ttf",
                "/usr/share/fonts/truetype/noto/NotoSansDevanagari-Regular.ttf",
            ]
            for p in candidates:
                if os.path.exists(p):
                    font_name = Path(p).stem
                    pdfmetrics.registerFont(ttfonts.TTFont(font_name, p))
                    tmp_font_path = p
                    st.success(f"Registered system font: {font_name}")
                    break
            if font_name is None:
                st.warning("No Devanagari font found — upload Mangal.ttf for best results.")
                font_name = "Helvetica"
    except Exception as e:
        st.error(f"Font registration failed: {e}")
        st.stop()

    progress = st.progress(0)
    written = []

    # parameters for PIL shaping fallback
    PIL_DPI = 300  # high DPI for better quality

    for i, row in enumerate(rows):
        try:
            raw_name = row["name"]
            name_norm = normalize_devanagari_name(raw_name)
            name = strip_all_prefixes(name_norm)
            if not name:
                st.warning(f"Row {i+1}: empty name after cleaning — skipping.")
                progress.progress((i+1)/len(rows))
                continue

            this_font_size = row.get("font_size") or font_size
            this_x_center = row.get("x") or default_x
            this_y_center = row.get("y") or default_y
            this_color = (row.get("color") or color).strip().lstrip("#")

            try:
                rr = int(this_color[0:2], 16) / 255.0
                gg = int(this_color[2:4], 16) / 255.0
                bb = int(this_color[4:6], 16) / 255.0
            except Exception:
                rr, gg, bb = 0.0, 0.0, 0.0

            overlay_pdf_bytes = None

            # 1) Try Pango raster render if available (preferred)
            if PANGO_AVAILABLE and tmp_font_path:
                try:
                    font_family = font_name
                    font_size_pt = int(this_font_size)
                    surface = cairo.ImageSurface(cairo.FORMAT_ARGB32, 3000, 800)
                    ctx = cairo.Context(surface)
                    pc = PangoCairo.create_context(ctx)
                    layout = Pango.Layout.new(pc)
                    font_desc = Pango.FontDescription(f"{font_family} {font_size_pt}")
                    layout.set_font_description(font_desc)
                    layout.set_text(name, -1)
                    ink_rect, logical_rect = layout.get_pixel_extents()
                    w = max(1, logical_rect.width + 6*2)
                    h = max(1, logical_rect.height + 6*2)
                    surface = cairo.ImageSurface(cairo.FORMAT_ARGB32, int(w), int(h))
                    ctx = cairo.Context(surface)
                    ctx.set_source_rgba(1,1,1,0)
                    ctx.paint()
                    pc = PangoCairo.create_context(ctx)
                    layout = Pango.Layout.new(pc)
                    layout.set_font_description(font_desc)
                    layout.set_text(name, -1)
                    ink_rect, logical_rect = layout.get_pixel_extents()
                    ctx.translate(6 - logical_rect.x, 6 - logical_rect.y)
                    ctx.set_source_rgb(rr, gg, bb)
                    PangoCairo.show_layout(ctx, layout)
                    buf = io.BytesIO()
                    surface.write_to_png(buf)
                    png_bytes = buf.getvalue()
                    img = Image.open(io.BytesIO(png_bytes)).convert("RGBA")
                    img_w_px, img_h_px = img.size
                    img_w_pts = img_w_px * 72.0 / 96.0
                    img_h_pts = img_h_px * 72.0 / 96.0
                    use_x = float(this_x_center) - (img_w_pts / 2.0)
                    use_y = float(this_y_center) - (img_h_pts / 2.0)
                    overlay_stream = BytesIO()
                    c = canvas.Canvas(overlay_stream, pagesize=(page_width, page_height))
                    img_reader = ImageReader(img)
                    c.drawImage(img_reader, use_x, use_y, width=img_w_pts, height=img_h_pts, mask='auto')
                    c.save()
                    overlay_stream.seek(0)
                    overlay_pdf_bytes = overlay_stream.read()
                except Exception:
                    overlay_pdf_bytes = None

            # 2) PIL rendering fallback
            if overlay_pdf_bytes is None:
                try:
                    pil_font_size_px = max(6, int(this_font_size * PIL_DPI / 72.0))
                    pil_font_path = tmp_font_path if tmp_font_path else None
                    if pil_font_path is None and font_name and os.path.exists(font_name):
                        pil_font_path = font_name
                    if pil_font_path is None:
                        candidates2 = [
                            r"C:\Windows\Fonts\Mangal.ttf",
                            "/usr/share/fonts/truetype/mangal/Mangal.ttf",
                            "/usr/share/fonts/truetype/noto/NotoSansDevanagari-Regular.ttf",
                        ]
                        for p in candidates2:
                            if os.path.exists(p):
                                pil_font_path = p
                                break

                    if pil_font_path is None:
                        raise RuntimeError("No TTF path available for PIL rendering. Upload Mangal.ttf in UI.")

                    img_tmp = Image.new("RGBA", (4000, 1200), (255,255,255,0))
                    draw = ImageDraw.Draw(img_tmp)
                    try:
                        pil_font = ImageFont.truetype(pil_font_path, pil_font_size_px)
                    except Exception:
                        pil_font = ImageFont.load_default()

                    bbox = draw.textbbox((0,0), name, font=pil_font)
                    text_w_px = bbox[2] - bbox[0]
                    text_h_px = bbox[3] - bbox[1]
                    if text_w_px <= 0 or text_h_px <= 0:
                        raise RuntimeError("PIL measured zero size for text.")

                    pad_px = int(4 * PIL_DPI / 72.0)
                    left = max(0, bbox[0] - pad_px)
                    top = max(0, bbox[1] - pad_px)
                    right = min(img_tmp.width, bbox[2] + pad_px)
                    bottom = min(img_tmp.height, bbox[3] + pad_px)
                    img_cropped = Image.new("RGBA", (right-left, bottom-top), (255,255,255,0))
                    draw_c = ImageDraw.Draw(img_cropped)
                    draw_c.text((-left + 0, -top + 0), name, font=pil_font, fill=(int(rr*255), int(gg*255), int(bb*255), 255))

                    img_w_px, img_h_px = img_cropped.size
                    img_w_pts = img_w_px * 72.0 / PIL_DPI
                    img_h_pts = img_h_px * 72.0 / PIL_DPI
                    use_x = float(this_x_center) - (img_w_pts / 2.0)
                    use_y = float(this_y_center) - (img_h_pts / 2.0)

                    overlay_stream = BytesIO()
                    c = canvas.Canvas(overlay_stream, pagesize=(page_width, page_height))
                    img_reader = ImageReader(img_cropped)
                    c.drawImage(img_reader, use_x, use_y, width=img_w_pts, height=img_h_pts, mask='auto')
                    c.save()
                    overlay_stream.seek(0)
                    overlay_pdf_bytes = overlay_stream.read()
                except Exception:
                    # final fallback: ReportLab text draw
                    try:
                        overlay_stream = BytesIO()
                        c = canvas.Canvas(overlay_stream, pagesize=(page_width, page_height))
                        c.setFillColorRGB(rr, gg, bb)
                        chosen_font = font_name if font_name else "Helvetica"
                        chosen_font_size = float(this_font_size)
                        try:
                            c.setFont(chosen_font, chosen_font_size)
                        except Exception:
                            c.setFont("Helvetica", chosen_font_size)
                        text_width = pdfmetrics.stringWidth(name, chosen_font, chosen_font_size)
                        use_x = float(this_x_center) - (text_width / 2.0)
                        use_y = float(this_y_center) - (chosen_font_size / 2.0)
                        c.drawString(use_x, use_y, name)
                        c.save()
                        overlay_stream.seek(0)
                        overlay_pdf_bytes = overlay_stream.read()
                    except Exception as e2:
                        st.error(f"Failed to render '{name}' with any method: {e2}")
                        overlay_pdf_bytes = None

            if overlay_pdf_bytes is None:
                st.error(f"Skipping row {i+1} — could not render text.")
                progress.progress((i+1)/len(rows))
                continue

            # --- Merge overlay into a fresh copy of the original PDF (prevent accumulation) ---
            overlay_reader = PdfReader(BytesIO(overlay_pdf_bytes))
            overlay_page = overlay_reader.pages[0]

            orig_reader = PdfReader(BytesIO(orig_pdf_bytes))  # fresh reader each iteration
            writer = PdfWriter()
            for pi in range(len(orig_reader.pages)):
                page_obj = orig_reader.pages[pi]
                if pi == (page_index - 1):
                    page_obj.merge_page(overlay_page)
                writer.add_page(page_obj)

            safe_base = sanitize_filename(name)
            out_path = unique_filepath(out_folder, safe_base, ext=".pdf")
            with open(out_path, "wb") as f:
                writer.write(f)
            written.append(out_path)

            if i < 3:
                st.write({
                    "row_index": i+1,
                    "raw_name": raw_name,
                    "final_name": name,
                    "out_path": out_path,
                })

        except Exception as e:
            st.error(f"Error processing row {i+1} ('{row.get('name','')}'): {e}")
            traceback.print_exc()
        progress.progress((i+1)/len(rows))

    st.success(f"Done — created {len(written)} files in: {out_folder}")
    for p in written[:50]:
        st.write(p)

    # cleanup temp font file if used and uploaded_font provided
    if tmp_font_path and os.path.exists(tmp_font_path) and uploaded_font:
        try:
            os.remove(tmp_font_path)
        except Exception:
            pass
