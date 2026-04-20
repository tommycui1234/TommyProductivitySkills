#!/usr/bin/env python3
"""
Extract embedded PPT slides from a Word DOCX file.
The DOCX contains OLE-embedded PowerPoint slides in word/embeddings/.
Usage: python3 extract_embedded_slides.py /tmp/input.docx /tmp/slides_out/
Output: slide_1.jpg, slide_2.jpg, ... (extracted from each sldx)
"""
import sys
import os
import zipfile

# Map DOCX relationship ID -> embedded sldx filename
# Relationship IDs are in document.xml.rels
# But we can just enumerate all Microsoft_PowerPoint_Slide*.sldx files

def extract_embedded_slides(docx_path, out_dir):
    os.makedirs(out_dir, exist_ok=True)
    z = zipfile.ZipFile(docx_path)

    # Find all embedded sldx files
    embeds = sorted([
        n for n in z.namelist()
        if n.startswith('word/embeddings/Microsoft_PowerPoint_Slide') and n.endswith('.sldx')
    ])

    if not embeds:
        print("No embedded PPT slides found in DOCX.")
        sys.exit(1)

    # Each sldx contains the slide as ppt/media/image1.jpeg
    for idx, embed_path in enumerate(embeds, 1):
        try:
            sldx_z = zipfile.ZipFile(z.read(embed_path))
            media_files = [n for n in sldx_z.namelist() if n.startswith('ppt/media/')]
            if media_files:
                # Use first image as the slide
                img_path = media_files[0]
                img_data = sldx_z.read(img_path)
                out_path = os.path.join(out_dir, f"slide_{idx:02d}.jpg")
                with open(out_path, 'wb') as f:
                    f.write(img_data)
                print(f"  [{idx}/{len(embeds)}] {embed_path} → {out_path}")
            else:
                print(f"  [{idx}/{len(embeds)}] {embed_path}: no media found")
        except Exception as e:
            print(f"  [{idx}/{len(embeds)}] {embed_path}: error - {e}")

    print(f"\nDone: {len(embeds)} embedded slides extracted to {out_dir}")

if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python3 extract_embedded_slides.py <docx_path> <out_dir>")
        sys.exit(1)

    docx_path = sys.argv[1]
    out_dir = sys.argv[2]
    print(f"Extracting embedded slides from: {docx_path}")
    print(f"Output dir: {out_dir}")
    extract_embedded_slides(docx_path, out_dir)
