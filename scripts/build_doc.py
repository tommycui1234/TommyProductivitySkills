#!/usr/bin/env python3
"""
Build Word document from rendered slide images + extracted notes.
Format spec:
  - Each slide = one page break section
  - Heading: 【投影片 N】
  - Centered slide image (fit to page width, max ~6 inches)
  - Notes: FangSong 16pt, 1.5x line spacing (360 twips), first line indent 2 chars

Usage:
  python3 build_doc.py --slides /tmp/slides_out/ --notes /tmp/notes.json --output /tmp/output.docx
  python3 build_doc.py --slides /tmp/slides_out/ --notes /tmp/notes.json --output /tmp/output.docx --slide-width 6.0
"""
import sys
import os
import json
import argparse

from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


def set_para_style_1_5_and_indent(para):
    """Set 1.5x line spacing + first-line indent 2 chars for FangSong notes."""
    pPr = para._p.get_or_add_pPr()

    # 1.5x line spacing: base 240 * 1.5 = 360 twips
    spacing = OxmlElement('w:spacing')
    spacing.set(qn('w:line'), '360')
    spacing.set(qn('w:lineRule'), 'auto')
    pPr.append(spacing)

    # First line indent: 2 characters = w:firstLineChars="200"
    ind = OxmlElement('w:ind')
    ind.set(qn('w:firstLineChars'), '200')
    pPr.append(ind)


def add_notes_paragraphs(doc, notes_text):
    """Add all note paragraphs with FangSong 16pt, 1.5x spacing, indent."""
    if not notes_text:
        para = doc.add_paragraph()
        para.paragraph_format.space_before = Pt(4)
        para.paragraph_format.space_after = Pt(12)
        run = para.add_run("（无备注）")
        run.italic = True
        run.font.size = Pt(14)
        run.font.color.rgb = RGBColor(0xAA, 0xAA, 0xAA)
        return

    paras = notes_text.split('\n')
    for pi, para_text in enumerate(paras):
        para = doc.add_paragraph()
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)
        set_para_style_1_5_and_indent(para)

        run = para.add_run(para_text)
        run.font.name = 'FangSong'
        run._r.rPr.rFonts.set(qn('w:eastAsia'), 'FangSong')
        run.font.size = Pt(16)
        run.font.color.rgb = RGBColor(0x00, 0x00, 0x00)

    # Add space after last paragraph
    doc.paragraphs[-1].paragraph_format.space_after = Pt(12)


def build_doc(slides_dir, notes_json_path, output_path, slide_width_inches=6.0):
    with open(notes_json_path, encoding='utf-8') as f:
        notes_data = json.load(f)

    doc = Document()

    # Set margins (A4: 21cm - 4cm margins = 17cm usable ≈ 6.7 inches)
    section = doc.sections[0]
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)

    # Count slides
    slide_files = sorted([
        f for f in os.listdir(slides_dir)
        if f.startswith('slide_') and (f.endswith('.png') or f.endswith('.jpg'))
    ])

    print(f"Building Word doc with {len(slide_files)} slides...")

    for idx, slide_file in enumerate(slide_files, 1):
        slide_num = idx  # slide_N.png → N
        img_path = os.path.join(slides_dir, slide_file)
        notes = notes_data.get(str(slide_num), "")

        # Slide heading
        heading = doc.add_paragraph()
        heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
        heading.paragraph_format.space_before = Pt(0)
        heading.paragraph_format.space_after = Pt(4)
        run = heading.add_run(f"【投影片 {slide_num}】")
        run.bold = True
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(0x50, 0x50, 0x50)

        # Slide image (centered)
        img_para = doc.add_paragraph()
        img_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        img_para.paragraph_format.space_before = Pt(4)
        img_para.paragraph_format.space_after = Pt(6)
        run = img_para.add_run()
        run.add_picture(img_path, width=Inches(slide_width_inches))

        # Notes
        add_notes_paragraphs(doc, notes)

        # Page break (except last)
        if slide_num < len(slide_files):
            doc.add_page_break()

        print(f"  Slide {slide_num}/{len(slide_files)} done")

    doc.save(output_path)
    print(f"\nSaved: {output_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description='Build Word doc from slide images + notes')
    parser.add_argument('--slides', required=True, help='Directory containing slide_01.png, ...')
    parser.add_argument('--notes', required=True, help='JSON file with notes data')
    parser.add_argument('--output', required=True, help='Output .docx path')
    parser.add_argument('--slide-width', type=float, default=6.0, help='Slide image width in inches (default: 6.0)')

    args = parser.parse_args()
    build_doc(args.slides, args.notes, args.output, args.slide_width)
