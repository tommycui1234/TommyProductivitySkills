#!/usr/bin/env python3
"""
Render PDF pages (from PPTX via LibreOffice) to high-res PNG slides.
Usage: python3 render_slides.py /tmp/input.pdf /tmp/slides_out/ [scale]
Default scale=3 (≈300dpi for a 1280x720 slide → 3840x2160)
"""
import sys
import os
import fitz

def render_pdf_slides(pdf_path, out_dir, scale=3.0):
    os.makedirs(out_dir, exist_ok=True)
    doc = fitz.open(pdf_path)
    count = len(doc)

    for page_num in range(count):
        page = doc[page_num]
        mat = fitz.Matrix(scale, scale)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        out_path = os.path.join(out_dir, f"slide_{page_num+1:02d}.png")
        pix.save(out_path)
        print(f"  [{page_num+1}/{count}] {pix.width}×{pix.height} → {out_path}")

    doc.close()
    print(f"\nDone: {count} slides rendered to {out_dir}")

if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python3 render_slides.py <pdf_path> <out_dir> [scale]")
        sys.exit(1)

    pdf_path = sys.argv[1]
    out_dir = sys.argv[2]
    scale = float(sys.argv[3]) if len(sys.argv) > 3 else 3.0

    print(f"Rendering PDF: {pdf_path}")
    print(f"Output dir: {out_dir}")
    print(f"Scale: {scale}x")
    render_pdf_slides(pdf_path, out_dir, scale)
