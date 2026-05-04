#!/usr/bin/env python3
"""
beamer2ppt.py — Convert LaTeX Beamer PDF slides to PowerPoint (PPTX)
with maximum visual fidelity and optional editable text overlay.

Usage:
    python beamer2ppt.py input.pdf output.pptx [--dpi 300] [--mode image_only|hybrid]

Modes:
    image_only  (default) — Each slide is a full-resolution PNG image. Safest,
                            pixel-perfect replication of the Beamer PDF.
    hybrid      — Image background + invisible, selectable text boxes overlaid
                  at approximate positions for copy-paste / accessibility.

Requirements:
    pip install PyMuPDF python-pptx Pillow
"""

import argparse
import io
import logging
import shutil
import sys
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import List, Optional

# ---------------------------------------------------------------------------
# Dependency guard — give a clear message before any import fails silently
# ---------------------------------------------------------------------------
try:
    import fitz  # PyMuPDF
except ImportError:
    sys.exit(
        "[ERROR] PyMuPDF is not installed.\n"
        "        Run:  pip install PyMuPDF"
    )

try:
    from pptx import Presentation
    from pptx.util import Emu, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
except ImportError:
    sys.exit(
        "[ERROR] python-pptx is not installed.\n"
        "        Run:  pip install python-pptx"
    )

try:
    from PIL import Image
except ImportError:
    sys.exit(
        "[ERROR] Pillow is not installed.\n"
        "        Run:  pip install Pillow"
    )

# ---------------------------------------------------------------------------
# Logging setup (kept for --verbose / DEBUG internal traces only)
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.WARNING,          # silent by default; -v lowers to DEBUG
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("beamer2ppt")


# ---------------------------------------------------------------------------
# ANSI colour / style codes
# ---------------------------------------------------------------------------
class _C:
    """Terminal colour constants. All reset on RESET."""
    RESET   = "\033[0m"
    BOLD    = "\033[1m"
    DIM     = "\033[2m"
    CYAN    = "\033[96m"
    BLUE    = "\033[94m"
    GREEN   = "\033[92m"
    YELLOW  = "\033[93m"
    RED     = "\033[91m"
    WHITE   = "\033[97m"
    MAGENTA = "\033[95m"

    # Composed shortcuts
    TITLE   = BOLD + CYAN       # tool name
    LABEL   = DIM  + WHITE      # key labels in info rows
    VALUE   = WHITE             # values
    SUCCESS = BOLD + GREEN
    ERROR   = BOLD + RED
    WARN    = BOLD + YELLOW


def _supports_color() -> bool:
    """Return True when stdout is a real terminal that honours ANSI codes."""
    return hasattr(sys.stdout, "isatty") and sys.stdout.isatty()


def _c(code: str, text: str) -> str:
    """Wrap *text* in an ANSI code + reset, or return plain text if no colour."""
    if _supports_color():
        return f"{code}{text}{_C.RESET}"
    return text


# ---------------------------------------------------------------------------
# Banner
# ---------------------------------------------------------------------------

def print_banner() -> None:
    """
    Print a centered, Unicode-boxed, ANSI-styled banner to stdout.

    Layout (inside the box):
        ██████  BEAMER2PPT
              LaTeX → PowerPoint Converter
        ──────────────────────────────────
        Author  │  Yash Mangesh Pawar
        Org     │  Institute of Science, Mumbai
    """
    tw = shutil.get_terminal_size(fallback=(80, 24)).columns
    # Cap box width so it never looks ridiculous on very wide terminals
    box_w = min(tw - 2, 66)

    # Unicode box chars
    TL, TR, BL, BR = "╔", "╗", "╚", "╝"
    H, V           = "═", "║"
    DIV            = "╟" + "─" * (box_w - 2) + "╢"

    top    = TL + H * (box_w - 2) + TR
    bottom = BL + H * (box_w - 2) + BR

    def row(text: str, styled: str = "") -> str:
        """
        Return one │-bordered row.

        *text*   = plain version (used for width maths)
        *styled* = ANSI-coded version (printed); defaults to *text*
        """
        visible_len = len(text)
        pad_total   = box_w - 2 - visible_len        # inner width minus borders
        pad_l       = pad_total // 2
        pad_r       = pad_total - pad_l
        inner       = " " * pad_l + (styled or text) + " " * pad_r
        return V + inner + V

    def blank_row() -> str:
        return V + " " * (box_w - 2) + V

    # --- assemble lines -----------------------------------------------------
    tool_plain  = "  BEAMER2PPT"
    tool_styled = "  " + _c(_C.TITLE, "BEAMER2PPT")

    sub_plain   = "LaTeX  →  PowerPoint Converter"
    sub_styled  = (
        _c(_C.DIM, "LaTeX")
        + _c(_C.CYAN, "  →  ")
        + _c(_C.DIM, "PowerPoint Converter")
    )

    # Author / org rows — left-aligned with a label column
    def info_row(label: str, value: str) -> str:
        label_w   = 8
        plain     = f"  {label:<{label_w}}  {value}"
        styled_in = (
            "  "
            + _c(_C.LABEL, f"{label:<{label_w}}")
            + "  "
            + _c(_C.VALUE, value)
        )
        visible_len = len(plain)
        pad = box_w - 2 - visible_len
        return V + "  " + _c(_C.LABEL, f"{label:<{label_w}}") + "  " + _c(_C.VALUE, value) + " " * pad + V

    lines = [
        _c(_C.CYAN, top),
        blank_row(),
        row(tool_plain, tool_styled),
        row(sub_plain,  sub_styled),
        blank_row(),
        _c(_C.CYAN, DIV),
        info_row("Author", "Yash Mangesh Pawar"),
        info_row("Org",    "Institute of Science, Mumbai"),
        blank_row(),
        _c(_C.CYAN, bottom),
    ]

    # Centre the entire box in the terminal
    box_offset = max(0, (tw - box_w) // 2) * " "
    print()
    for line in lines:
        print(box_offset + line)
    print()


# ---------------------------------------------------------------------------
# Clean progress / result helpers (replace log.info for user-facing output)
# ---------------------------------------------------------------------------

def _print_info(label: str, value: str) -> None:
    """Print a simple key → value info line."""
    print(f"  {_c(_C.LABEL, f'{label:<10}')}  {_c(_C.VALUE, value)}")


def _print_step(msg: str) -> None:
    """Print a progress step line (with a dim arrow prefix)."""
    arrow = _c(_C.CYAN, "  ›")
    print(f"{arrow}  {msg}")


def _print_success(n_slides: int, size_mb: float, out_path: Path) -> None:
    """Print the final success message."""
    tw  = shutil.get_terminal_size(fallback=(80, 24)).columns
    sep = _c(_C.DIM, "─" * min(tw, 68))
    tick = _c(_C.SUCCESS, "✔")
    print(f"\n{sep}")
    print(
        f"  {tick}  "
        + _c(_C.SUCCESS, f"Done!  {n_slides} slide(s) saved")
        + _c(_C.DIM, f"  •  {size_mb:.1f} MB")
    )
    print(f"     {_c(_C.DIM, str(out_path))}")
    print(f"{sep}\n")


# ---------------------------------------------------------------------------
# Data containers
# ---------------------------------------------------------------------------

@dataclass
class TextBlock:
    """A single extracted text span from a PDF page."""
    text: str
    x0: float          # left   (PDF units = points)
    y0: float          # top
    x1: float          # right
    y1: float          # bottom
    font_size: float
    bold: bool = False
    is_title_candidate: bool = False


@dataclass
class PageData:
    """Everything we need from one PDF page before building the slide."""
    page_index: int
    width_pt: float    # page width  in PDF points
    height_pt: float   # page height in PDF points
    image_bytes: bytes # PNG image data
    text_blocks: List[TextBlock] = field(default_factory=list)


# ---------------------------------------------------------------------------
# 1. PDF loading
# ---------------------------------------------------------------------------

def load_pdf(pdf_path: Path) -> fitz.Document:
    """
    Open a PDF file with PyMuPDF and return the Document object.

    Raises SystemExit with a friendly message on common errors.
    """
    if not pdf_path.exists():
        sys.exit(f"[ERROR] File not found: {pdf_path}")
    if pdf_path.suffix.lower() != ".pdf":
        log.warning("Input file does not have a .pdf extension — continuing anyway.")

    try:
        doc = fitz.open(str(pdf_path))
    except fitz.FileDataError as exc:
        sys.exit(f"[ERROR] Cannot open PDF (file may be corrupted): {exc}")
    except Exception as exc:  # noqa: BLE001
        sys.exit(f"[ERROR] Unexpected error opening PDF: {exc}")

    if doc.page_count == 0:
        sys.exit("[ERROR] The PDF has no pages.")

    log.debug("Opened '%s' — %d page(s)", pdf_path.name, doc.page_count)
    return doc


# ---------------------------------------------------------------------------
# 2. Image rendering
# ---------------------------------------------------------------------------

def render_page_to_png(
    page: fitz.Page,
    dpi: int = 300,
) -> bytes:
    """
    Rasterise a single PDF page to a lossless PNG at the requested DPI.

    PyMuPDF's coordinate system: 1 PDF point = 1/72 inch.
    The zoom factor converts that to the target DPI.

    Returns raw PNG bytes (in-memory; no temp files created).
    """
    zoom = dpi / 72.0          # e.g. 300 DPI → zoom 4.1667×
    matrix = fitz.Matrix(zoom, zoom)

    # colorspace=fitz.csRGB ensures consistent RGB output regardless of PDF colorspace
    pix = page.get_pixmap(matrix=matrix, colorspace=fitz.csRGB, alpha=False)

    # Convert to PIL Image and back to PNG bytes — ensures we get a clean PNG
    # even if the internal pixmap format differs slightly across PyMuPDF versions.
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    buf = io.BytesIO()
    img.save(buf, format="PNG", optimize=False, compress_level=1)  # fast, low compression
    return buf.getvalue()


# ---------------------------------------------------------------------------
# 3. Text extraction
# ---------------------------------------------------------------------------

def _is_bold(flags: int) -> bool:
    """PyMuPDF font flags: bit 4 (value 16) indicates bold."""
    return bool(flags & 16)


def extract_text_blocks(page: fitz.Page) -> List[TextBlock]:
    """
    Extract positioned text blocks from a PDF page using PyMuPDF's
    detailed dictionary output.

    Returns a list of TextBlock objects with bounding-box coordinates
    in PDF points (origin at top-left of page).
    """
    blocks: List[TextBlock] = []
    page_dict = page.get_text("dict", flags=fitz.TEXT_PRESERVE_WHITESPACE)

    for block in page_dict.get("blocks", []):
        if block.get("type") != 0:   # type 0 = text; skip images
            continue
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                raw_text = span.get("text", "").strip()
                if not raw_text:
                    continue
                bbox = span["bbox"]          # (x0, y0, x1, y1)
                size = span.get("size", 12)
                flags = span.get("flags", 0)
                blocks.append(
                    TextBlock(
                        text=raw_text,
                        x0=bbox[0], y0=bbox[1],
                        x1=bbox[2], y1=bbox[3],
                        font_size=size,
                        bold=_is_bold(flags),
                    )
                )

    # Heuristic: mark the largest-font text block(s) as title candidates
    if blocks:
        max_size = max(b.font_size for b in blocks)
        for b in blocks:
            if b.font_size >= max_size * 0.9:   # within 10 % of largest
                b.is_title_candidate = True

    return blocks


# ---------------------------------------------------------------------------
# 4. Main processing loop: build PageData list
# ---------------------------------------------------------------------------

def process_pdf(
    doc: fitz.Document,
    dpi: int,
    extract_text: bool,
) -> List[PageData]:
    """
    Iterate over every page: render it to PNG and (optionally) extract text.

    Returns a list of PageData, one per page.
    """
    pages: List[PageData] = []
    total = doc.page_count

    for idx in range(total):
        log.debug("  Processing page %d / %d …", idx + 1, total)
        page = doc.load_page(idx)
        rect = page.rect               # fitz.Rect with width/height in points

        image_bytes = render_page_to_png(page, dpi=dpi)

        text_blocks: List[TextBlock] = []
        if extract_text:
            text_blocks = extract_text_blocks(page)

        pages.append(
            PageData(
                page_index=idx,
                width_pt=rect.width,
                height_pt=rect.height,
                image_bytes=image_bytes,
                text_blocks=text_blocks,
            )
        )

    return pages


# ---------------------------------------------------------------------------
# 5. PowerPoint generation helpers
# ---------------------------------------------------------------------------

# 1 PDF point = 1/72 inch → EMU = inch × 914400
_PT_TO_EMU = 914400 / 72.0


def pt_to_emu(points: float) -> int:
    """Convert PDF/typographic points to English Metric Units (EMU)."""
    return int(round(points * _PT_TO_EMU))


def _set_slide_dimensions(prs: Presentation, width_pt: float, height_pt: float) -> None:
    """Set the presentation's slide size to match the PDF page dimensions."""
    prs.slide_width  = pt_to_emu(width_pt)
    prs.slide_height = pt_to_emu(height_pt)


def _add_image_slide(
    prs: Presentation,
    page: PageData,
) -> None:
    """
    Add one slide to *prs* whose entire surface is filled by the rendered
    PNG of the PDF page. No text layer.
    """
    blank_layout = prs.slide_layouts[6]  # "Blank" layout — no placeholders
    slide = prs.slides.add_slide(blank_layout)

    slide_w = prs.slide_width
    slide_h = prs.slide_height

    buf = io.BytesIO(page.image_bytes)
    slide.shapes.add_picture(buf, left=0, top=0, width=slide_w, height=slide_h)


def _add_hybrid_slide(
    prs: Presentation,
    page: PageData,
) -> None:
    """
    Add one slide that has:
      1. The rendered PNG as a full-slide background image.
      2. Invisible text boxes over each extracted text block so the text
         is selectable / copy-pasteable in PowerPoint, but does not alter
         the visual appearance (white text, 0 % opacity background).

    Note on 'invisible' text: python-pptx does not expose true 0-opacity
    text. The practical trick is to set text colour to *match* the slide
    background or make the text colour fully transparent via XML surgery.
    We use the XML approach here for genuine invisibility.
    """
    from lxml import etree  # bundled with python-pptx; safe to import here

    blank_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank_layout)

    slide_w = prs.slide_width
    slide_h = prs.slide_height
    pw = page.width_pt    # PDF page dimensions in points
    ph = page.height_pt

    # --- background image (always added first so it is at z-index 0) -------
    buf = io.BytesIO(page.image_bytes)
    slide.shapes.add_picture(buf, left=0, top=0, width=slide_w, height=slide_h)

    # --- text overlay -------------------------------------------------------
    for blk in page.text_blocks:
        if not blk.text.strip():
            continue

        # Map PDF point coordinates to EMU, scaling to slide dimensions
        left   = pt_to_emu(blk.x0 * (slide_w / _PT_TO_EMU) / pw * _PT_TO_EMU / slide_w * slide_w)
        top    = pt_to_emu(blk.y0 * (slide_h / _PT_TO_EMU) / ph * _PT_TO_EMU / slide_h * slide_h)
        width  = pt_to_emu(max(blk.x1 - blk.x0, 1) * slide_w / _PT_TO_EMU / pw * _PT_TO_EMU / slide_w * slide_w)
        height = pt_to_emu(max(blk.y1 - blk.y0, 1) * slide_h / _PT_TO_EMU / ph * _PT_TO_EMU / slide_h * slide_h)

        # Clamp to slide bounds
        left   = max(0, min(left,  slide_w - 914))   # keep at least 1 EMU wide
        top    = max(0, min(top,   slide_h - 914))
        width  = max(914,  min(width,  slide_w - left))
        height = max(914,  min(height, slide_h - top))

        txBox = slide.shapes.add_textbox(left, top, width, height)
        tf = txBox.text_frame
        tf.word_wrap = False

        para = tf.paragraphs[0]
        run = para.add_run()
        run.text = blk.text
        run.font.size = Pt(blk.font_size)
        run.font.bold = blk.bold

        # Make text fully transparent via direct XML manipulation.
        # <a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:solidFill>
        rPr = run._r.get_or_add_rPr()
        # Remove any existing fill children
        for child in list(rPr):
            if child.tag.endswith("}solidFill") or child.tag.endswith("}noFill"):
                rPr.remove(child)

        nsmap_a = "http://schemas.openxmlformats.org/drawingml/2006/main"
        solidFill = etree.SubElement(rPr, f"{{{nsmap_a}}}solidFill")
        srgbClr   = etree.SubElement(solidFill, f"{{{nsmap_a}}}srgbClr")
        srgbClr.set("val", "FFFFFF")
        alpha     = etree.SubElement(srgbClr, f"{{{nsmap_a}}}alpha")
        alpha.set("val", "0")           # 0 = fully transparent

        # No fill / border on the text box shape itself
        txBox.fill.background()
        txBox.line.fill.background()


# ---------------------------------------------------------------------------
# 6. PPTX orchestration
# ---------------------------------------------------------------------------

def build_pptx(
    pages: List[PageData],
    output_path: Path,
    mode: str,
) -> None:
    """
    Build and save the PowerPoint file.

    Args:
        pages:       Pre-processed page data (images + optional text).
        output_path: Destination .pptx file path.
        mode:        'image_only' or 'hybrid'.
    """
    if not pages:
        sys.exit("[ERROR] No pages to process.")

    prs = Presentation()

    # Use first page's dimensions to set slide size (Beamer is usually uniform)
    first = pages[0]
    _set_slide_dimensions(prs, first.width_pt, first.height_pt)

    # Remove the default blank slide added by python-pptx
    # (python-pptx starts with an empty XML structure — no default slides)

    add_slide_fn = _add_hybrid_slide if mode == "hybrid" else _add_image_slide

    for i, page in enumerate(pages):
        log.debug("  Building slide %d / %d …", i + 1, len(pages))
        add_slide_fn(prs, page)

    try:
        prs.save(str(output_path))
    except PermissionError:
        sys.exit(f"[ERROR] Cannot write to '{output_path}' — check permissions.")
    except Exception as exc:  # noqa: BLE001
        sys.exit(f"[ERROR] Failed to save PPTX: {exc}")

    log.debug("Saved '%s'", output_path)


# ---------------------------------------------------------------------------
# 7. CLI interface
# ---------------------------------------------------------------------------

def parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="beamer2ppt",
        description=(
            "Convert a LaTeX Beamer PDF to a PowerPoint presentation "
            "with pixel-perfect visual fidelity."
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python beamer2ppt.py slides.pdf slides.pptx
  python beamer2ppt.py slides.pdf slides.pptx --dpi 600
  python beamer2ppt.py slides.pdf slides.pptx --dpi 300 --mode hybrid
        """,
    )
    parser.add_argument(
        "input",
        metavar="INPUT.pdf",
        help="Path to the source Beamer PDF file.",
    )
    parser.add_argument(
        "output",
        metavar="OUTPUT.pptx",
        help="Path for the generated PowerPoint file.",
    )
    parser.add_argument(
        "--dpi",
        type=int,
        default=300,
        metavar="N",
        help=(
            "Rendering resolution in dots per inch (default: 300). "
            "Use 600 for print-quality output. Higher values increase file size."
        ),
    )
    parser.add_argument(
        "--mode",
        choices=["image_only", "hybrid"],
        default="image_only",
        help=(
            "image_only (default): each slide is a pure image — safest, no visual artefacts. "
            "hybrid: adds invisible selectable text boxes on top of the image."
        ),
    )
    parser.add_argument(
        "--verbose",
        action="store_true",
        help="Enable DEBUG-level logging.",
    )
    return parser.parse_args(argv)


# ---------------------------------------------------------------------------
# 8. Entry point
# ---------------------------------------------------------------------------

def main(argv: Optional[List[str]] = None) -> None:
    args = parse_args(argv)

    if args.verbose:
        logging.getLogger().setLevel(logging.DEBUG)

    # --- Banner -------------------------------------------------------------
    print_banner()

    # --- Validate DPI -------------------------------------------------------
    if args.dpi < 72:
        print(f"  {_c(_C.WARN, '⚠  DPI is very low — output may look blurry. Consider 300+.')}")
    if args.dpi > 1200:
        print(f"  {_c(_C.WARN, '⚠  DPI is extremely high — this may use a lot of memory.')}")

    # --- Resolve paths -------------------------------------------------------
    pdf_path  = Path(args.input).expanduser().resolve()
    pptx_path = Path(args.output).expanduser().resolve()
    pptx_path.parent.mkdir(parents=True, exist_ok=True)

    # --- Session info block -------------------------------------------------
    _print_info("Input",  str(pdf_path))
    _print_info("Output", str(pptx_path))
    _print_info("DPI",    str(args.dpi))
    _print_info("Mode",   args.mode)
    print()

    # --- Step 1: Open PDF ---------------------------------------------------
    _print_step("Loading PDF …")
    doc = load_pdf(pdf_path)
    page_count = doc.page_count
    _print_step(f"Found {_c(_C.CYAN, str(page_count))} page(s)")

    # --- Step 2: Render pages -----------------------------------------------
    _print_step(f"Rendering slides at {_c(_C.CYAN, str(args.dpi))} DPI …")
    t0 = time.perf_counter()
    extract_text = (args.mode == "hybrid")
    pages = process_pdf(doc, dpi=args.dpi, extract_text=extract_text)
    doc.close()
    elapsed_render = time.perf_counter() - t0
    _print_step(f"Rendered {len(pages)} slide(s) in {elapsed_render:.1f}s")

    # --- Step 3: Build PPTX -------------------------------------------------
    _print_step("Building PowerPoint file …")
    t1 = time.perf_counter()
    build_pptx(pages, pptx_path, mode=args.mode)
    elapsed_pptx = time.perf_counter() - t1
    _print_step(f"PPTX assembled in {elapsed_pptx:.1f}s")

    # --- Done ---------------------------------------------------------------
    size_mb = pptx_path.stat().st_size / 1_048_576
    _print_success(len(pages), size_mb, pptx_path)


if __name__ == "__main__":
    main()
