from __future__ import annotations

import tempfile
from dataclasses import dataclass
from pathlib import Path

import fitz
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from PIL import Image, ImageDraw


IMAGE_BOX_WIDTH = Inches(3027600 / 914400)
IMAGE_BOX_HEIGHT = Inches(1944000 / 914400)
PAGE_WIDTH = Inches(8.5)
PAGE_HEIGHT = Inches(11)
MARGIN_TOP = Inches(1)
MARGIN_BOTTOM = Inches(1)
MARGIN_LEFT = Inches(0.75)
MARGIN_RIGHT = Inches(0.75)
TABLE_WIDTH_DXA = 9956
CELL_WIDTH_DXA = 4978

PDF_IMAGE_X = 59.0
PDF_IMAGE_Y = 86.4
PDF_IMAGE_GAP = 10.6
PDF_IMAGE_WIDTH = 3027600 / 12700
PDF_IMAGE_HEIGHT = 1944000 / 12700


@dataclass(frozen=True)
class GenerateOptions:
    max_image_width: int = 1000
    colors: int = 128
    front_corner_radius_ratio: float = 0.052
    back_corner_radius_ratio: float = 0.052
    write_pdf: bool = True


def extract_page_images(pdf_path: Path, work_dir: Path) -> list[Path]:
    doc = fitz.open(pdf_path)
    extracted: list[Path] = []

    try:
        for page_index in range(len(doc)):
            page = doc[page_index]
            images = page.get_images(full=True)
            best: tuple[int, int] | None = None

            for info in images:
                xref = info[0]
                width = info[2]
                height = info[3]
                area = width * height
                if best is None or area > best[0]:
                    best = (area, xref)

            if best is not None:
                data = doc.extract_image(best[1])
                ext = data.get("ext", "png")
                out_path = work_dir / f"page-{page_index + 1:02d}-image.{ext}"
                out_path.write_bytes(data["image"])
                extracted.append(out_path)
            else:
                pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                out_path = work_dir / f"page-{page_index + 1:02d}-render.png"
                pix.save(out_path)
                extracted.append(out_path)
    finally:
        doc.close()

    if len(extracted) < 2:
        raise ValueError("Expected at least two page images in the PDF.")

    return extracted[:2]


def make_transparent_png(
    src: Path,
    dst: Path,
    max_width: int,
    colors: int,
    corner_radius_ratio: float,
) -> None:
    image = Image.open(src).convert("RGBA")
    if image.width > max_width:
        new_height = round(image.height * max_width / image.width)
        image = image.resize((max_width, new_height), Image.Resampling.LANCZOS)

    width, height = image.size
    radius = round(min(width, height) * corner_radius_ratio)
    scale = 4
    mask_large = Image.new("L", (width * scale, height * scale), 0)
    draw = ImageDraw.Draw(mask_large)
    draw.rounded_rectangle(
        (0, 0, width * scale - 1, height * scale - 1),
        radius=radius * scale,
        fill=255,
    )
    mask = mask_large.resize((width, height), Image.Resampling.LANCZOS)
    image.putalpha(mask)

    quantized = image.quantize(
        colors=colors,
        method=Image.Quantize.FASTOCTREE,
        dither=Image.Dither.FLOYDSTEINBERG,
    )
    quantized.save(dst, format="PNG", optimize=True, compress_level=9)


def set_cell_width(cell, width_dxa: int) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(width_dxa))
    tc_w.set(qn("w:type"), "dxa")


def set_table_geometry(table) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False

    tbl = table._tbl
    tbl_pr = tbl.tblPr

    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(TABLE_WIDTH_DXA))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_layout = tbl_pr.find(qn("w:tblLayout"))
    if tbl_layout is None:
        tbl_layout = OxmlElement("w:tblLayout")
        tbl_pr.append(tbl_layout)
    tbl_layout.set(qn("w:type"), "fixed")

    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = borders.find(qn(f"w:{edge}"))
        if element is None:
            element = OxmlElement(f"w:{edge}")
            borders.append(element)
        element.set(qn("w:val"), "nil")

    grid = tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for _ in range(2):
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(CELL_WIDTH_DXA))
        grid.append(col)

    for cell in table.rows[0].cells:
        set_cell_width(cell, CELL_WIDTH_DXA)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def add_centered_image(cell, image_path: Path) -> None:
    paragraph = cell.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    run.add_picture(str(image_path), width=IMAGE_BOX_WIDTH, height=IMAGE_BOX_HEIGHT)


def build_docx(front_png: Path, back_png: Path, output_path: Path) -> None:
    doc = Document()
    section = doc.sections[0]
    section.page_width = PAGE_WIDTH
    section.page_height = PAGE_HEIGHT
    section.top_margin = MARGIN_TOP
    section.bottom_margin = MARGIN_BOTTOM
    section.left_margin = MARGIN_LEFT
    section.right_margin = MARGIN_RIGHT

    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(11)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.line_spacing = 1.15
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(0)

    table = doc.add_table(rows=1, cols=2)
    set_table_geometry(table)
    add_centered_image(table.cell(0, 0), front_png)
    add_centered_image(table.cell(0, 1), back_png)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)


def build_pdf(front_png: Path, back_png: Path, docx_path: Path) -> Path:
    pdf_path = docx_path.with_suffix(".pdf")
    pdf = fitz.open()
    page = pdf.new_page(width=PAGE_WIDTH.pt, height=PAGE_HEIGHT.pt)
    left_rect = fitz.Rect(
        PDF_IMAGE_X,
        PDF_IMAGE_Y,
        PDF_IMAGE_X + PDF_IMAGE_WIDTH,
        PDF_IMAGE_Y + PDF_IMAGE_HEIGHT,
    )
    right_x = PDF_IMAGE_X + PDF_IMAGE_WIDTH + PDF_IMAGE_GAP
    right_rect = fitz.Rect(
        right_x,
        PDF_IMAGE_Y,
        right_x + PDF_IMAGE_WIDTH,
        PDF_IMAGE_Y + PDF_IMAGE_HEIGHT,
    )
    page.insert_image(left_rect, filename=str(front_png), keep_proportion=False)
    page.insert_image(right_rect, filename=str(back_png), keep_proportion=False)
    pdf.save(pdf_path, garbage=4, deflate=True)
    pdf.close()
    return pdf_path


def generate(
    pdf_path: Path,
    output_path: Path,
    options: GenerateOptions | None = None,
) -> tuple[Path, Path | None]:
    options = options or GenerateOptions()
    pdf_path = pdf_path.expanduser().resolve()
    output_path = output_path.expanduser().resolve()

    if not pdf_path.exists():
        raise FileNotFoundError(pdf_path)
    if output_path.suffix.lower() != ".docx":
        output_path = output_path.with_suffix(".docx")
    if options.max_image_width <= 0:
        raise ValueError("max_image_width must be positive.")
    if not 2 <= options.colors <= 256:
        raise ValueError("colors must be between 2 and 256.")

    with tempfile.TemporaryDirectory(prefix="carnet-print-", dir="/tmp") as tmp:
        work_dir = Path(tmp)
        extracted = extract_page_images(pdf_path, work_dir)
        front_png = work_dir / "front-transparent.png"
        back_png = work_dir / "back-transparent.png"
        make_transparent_png(
            extracted[0],
            front_png,
            options.max_image_width,
            options.colors,
            options.front_corner_radius_ratio,
        )
        make_transparent_png(
            extracted[1],
            back_png,
            options.max_image_width,
            options.colors,
            options.back_corner_radius_ratio,
        )
        build_docx(front_png, back_png, output_path)
        pdf_output = build_pdf(front_png, back_png, output_path) if options.write_pdf else None

    return output_path, pdf_output
