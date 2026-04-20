#!/usr/bin/env python3
"""
Extract speaker notes from a PPTX file, preserving paragraph structure.
CRITICAL: Must split by <a:p> (paragraph) BEFORE joining <a:t> text nodes.
DO NOT flatten all <a:t> into one string — paragraph structure will be lost.

Usage: python3 extract_notes.py /tmp/input.pptx /tmp/notes.json
Output: JSON {"1": "paragraph1\nparagraph2", "2": "...", ...}
"""
import sys
import os
import json
import zipfile
import re

def extract_notes(pptx_path, notes_json_path):
    z = zipfile.ZipFile(pptx_path)

    # Find all slide files to determine count
    slides = sorted([
        n for n in z.namelist()
        if re.match(r'ppt/slides/slide\d+\.xml$', n)
    ])
    slide_count = len(slides)
    print(f"Found {slide_count} slides")

    notes_data = {}

    for i in range(1, slide_count + 1):
        notes_xml_path = f'ppt/notesSlides/notesSlide{i}.xml'

        try:
            notes_xml = z.read(notes_xml_path).decode('utf-8')
        except KeyError:
            notes_data[str(i)] = ""
            continue

        # Split into paragraphs (<a:p>)
        paras = re.findall(r'<a:p[^>]*>(.*?)</a:p>', notes_xml, re.DOTALL)

        para_texts = []
        for para in paras:
            # Join all text nodes within the paragraph
            node_texts = re.findall(r'<a:t>([^<]*)</a:t>', para)
            joined = ''.join(node_texts).strip()
            # Skip page number indicators (single/short digits)
            if joined and not (len(joined) <= 2 and re.match(r'^\d+$', joined)):
                para_texts.append(joined)

        notes_data[str(i)] = '\n'.join(para_texts)

        if para_texts:
            print(f"  Slide {i}: {len(para_texts)} paragraph(s)")
        else:
            print(f"  Slide {i}: (no notes)")

    with open(notes_json_path, 'w', encoding='utf-8') as f:
        json.dump(notes_data, f, ensure_ascii=False, indent=2)

    print(f"\nNotes saved to: {notes_json_path}")

if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python3 extract_notes.py <pptx_path> <notes_json_path>")
        sys.exit(1)

    pptx_path = sys.argv[1]
    notes_json_path = sys.argv[2]
    extract_notes(pptx_path, notes_json_path)
