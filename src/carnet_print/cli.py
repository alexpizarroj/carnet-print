from __future__ import annotations

import argparse
from pathlib import Path

from .core import GenerateOptions, generate


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="carnet-print",
        description="Build print-friendly DOCX/PDF sheets from scanned Bolivian carnet PDFs.",
    )
    parser.add_argument("pdf", type=Path, help="Input PDF containing front/back scans")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=Path("carnet.docx"),
        help="Output DOCX path. A sibling PDF is written unless --no-pdf is used.",
    )
    parser.add_argument(
        "--max-image-width",
        type=int,
        default=1000,
        help="Max pixel width for each embedded image before compression",
    )
    parser.add_argument(
        "--colors",
        type=int,
        default=128,
        help="Palette size for compressed transparent PNGs",
    )
    parser.add_argument(
        "--corner-radius-ratio",
        type=float,
        default=None,
        help="Use one rounded-corner mask radius for both images",
    )
    parser.add_argument(
        "--front-corner-radius-ratio",
        type=float,
        default=0.052,
        help="Front image corner radius as a fraction of the shorter image side",
    )
    parser.add_argument(
        "--back-corner-radius-ratio",
        type=float,
        default=0.052,
        help="Back image corner radius as a fraction of the shorter image side",
    )
    parser.add_argument(
        "--no-pdf",
        action="store_true",
        help="Only write the DOCX; skip the sibling PDF export",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    front_radius = (
        args.corner_radius_ratio
        if args.corner_radius_ratio is not None
        else args.front_corner_radius_ratio
    )
    back_radius = (
        args.corner_radius_ratio
        if args.corner_radius_ratio is not None
        else args.back_corner_radius_ratio
    )
    options = GenerateOptions(
        max_image_width=args.max_image_width,
        colors=args.colors,
        front_corner_radius_ratio=front_radius,
        back_corner_radius_ratio=back_radius,
        write_pdf=not args.no_pdf,
    )
    docx_path, pdf_path = generate(args.pdf, args.output, options)
    print(f"Wrote {docx_path}")
    print(f"Size: {docx_path.stat().st_size / 1024:.1f} KB")
    if pdf_path is not None:
        print(f"Wrote {pdf_path}")
        print(f"PDF size: {pdf_path.stat().st_size / 1024:.1f} KB")
