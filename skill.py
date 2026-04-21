"""
docx_reader skill CLI
Usage: python skill.py <docx_path> [--out-dir <dir>]

Extracts:
  - Full text (paragraphs + table cells, in document order)
  - All embedded images saved to <out-dir>/<basename>_images/

Outputs a JSON object to stdout:
{
  "text": "...",
  "images": [
    {"index": 1, "path": "...", "filename": "word/media/image1.png"}
  ],
  "error": null
}
"""
import argparse
import base64
import io
import json
import os
import sys
import zipfile
from pathlib import Path


def extract_text(docx_path: str) -> str:
    """
    Extract text from paragraphs and tables in document order.
    Works with both .docx and macro-enabled .docm files by bypassing
    python-docx's strict content-type check.
    """
    try:
        from docx.oxml.ns import qn
        from lxml import etree
    except ImportError:
        return "[python-docx/lxml not installed]"

    try:
        # Read document.xml directly from the zip to avoid content-type rejection
        with zipfile.ZipFile(docx_path, 'r') as zf:
            xml_data = zf.read('word/document.xml')
    except Exception as e:
        return f"[failed to read document.xml: {e}]"

    try:
        root = etree.fromstring(xml_data)
    except Exception as e:
        return f"[failed to parse XML: {e}]"

    # The body element
    body_tag = qn('w:body')
    body = root.find('.//' + body_tag)
    if body is None:
        # Fallback: root might be the document element
        body = root

    lines = []
    for child in body:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag

        if tag == 'p':
            text = ''.join(r.text for r in child.iter(qn('w:t')) if r.text)
            if text.strip():
                lines.append(text)

        elif tag == 'tbl':
            for row in child.iter(qn('w:tr')):
                cells = []
                for cell in row.iter(qn('w:tc')):
                    cell_text = ''.join(
                        r.text for r in cell.iter(qn('w:t')) if r.text
                    )
                    cells.append(cell_text.strip())
                if any(c for c in cells):
                    lines.append(' | '.join(cells))

    return '\n'.join(lines)


def extract_images(docx_path: str, out_dir: str):
    """Extract all images from docx (it's a zip) and save to out_dir."""
    results = []
    try:
        with zipfile.ZipFile(docx_path, 'r') as zf:
            media_files = [f for f in zf.namelist()
                           if f.startswith('word/media/') and not f.endswith('/')]
            for idx, fname in enumerate(sorted(media_files), start=1):
                ext = Path(fname).suffix.lower()
                # Skip non-image files (e.g. .emf, .wmf — convert to png via PIL)
                img_data = zf.read(fname)
                out_ext = ext if ext in ('.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp') else '.png'
                out_name = f"image{idx:03d}{out_ext}"
                out_path = os.path.join(out_dir, out_name)

                if out_ext == ext:
                    # Direct copy
                    with open(out_path, 'wb') as f:
                        f.write(img_data)
                else:
                    # Convert via PIL (handles .emf .wmf etc as best-effort)
                    try:
                        from PIL import Image
                        img = Image.open(io.BytesIO(img_data))
                        img.save(out_path, 'PNG')
                    except Exception:
                        # Fallback: save raw bytes with original extension
                        out_path = os.path.join(out_dir, f"image{idx:03d}{ext}")
                        with open(out_path, 'wb') as f:
                            f.write(img_data)

                results.append({
                    "index": idx,
                    "path": out_path,
                    "filename": fname,
                })
    except Exception as e:
        return results, str(e)
    return results, None


def _fix_path_encoding(path: str) -> str:
    """
    On Windows with a legacy GBK console, sys.argv strings may arrive as
    GBK bytes mis-decoded as latin-1.  Try to round-trip back to the real
    Unicode path.  If the path already works (os.path.exists), return it
    unchanged.
    """
    if os.path.exists(path):
        return path
    # Try latin-1 -> gbk -> unicode
    try:
        fixed = path.encode('latin-1').decode('gbk')
        if os.path.exists(fixed):
            return fixed
    except (UnicodeEncodeError, UnicodeDecodeError):
        pass
    # Try mbcs (Windows system encoding)
    try:
        fixed = path.encode('mbcs').decode('mbcs')
        if os.path.exists(fixed):
            return fixed
    except (UnicodeEncodeError, UnicodeDecodeError):
        pass
    return path  # give up, return original


def main():
    parser = argparse.ArgumentParser(description='Extract text and images from a .docx file')
    parser.add_argument('docx_path', nargs='?', default=None, help='Path to the .docx file (ASCII or short path)')
    parser.add_argument('--path-hex', help='Path as hex-encoded UTF-8 bytes (for non-ASCII paths on Windows)')
    parser.add_argument('--out-dir', help='Directory to save extracted images')
    args = parser.parse_args()

    # Resolve path: --path-hex takes priority (hex-encoded bytes, decoded with system encoding)
    if args.path_hex:
        raw = bytes.fromhex(args.path_hex)
        # Try UTF-8 first, then GBK (Windows CJK), then mbcs
        for enc in ('utf-8', 'gbk', 'mbcs', 'latin-1'):
            try:
                candidate = raw.decode(enc)
                if os.path.exists(candidate):
                    docx_path = candidate
                    break
            except (UnicodeDecodeError, LookupError):
                pass
        else:
            docx_path = raw.decode('utf-8', errors='replace')
    elif args.docx_path:
        docx_path = _fix_path_encoding(args.docx_path)
    else:
        print(json.dumps({"error": "No docx path provided. Use positional arg or --path-hex", "text": "", "images": []}))
        sys.exit(1)

    if not os.path.exists(docx_path):
        print(json.dumps({"error": f"File not found: {docx_path}", "text": "", "images": []}))
        sys.exit(1)

    # Determine output directory — use a temp dir under %TEMP% to avoid
    # non-ASCII path issues on Windows GBK systems.
    if args.out_dir:
        out_dir = args.out_dir
    else:
        import tempfile
        tmp_base = tempfile.gettempdir()
        # Use a simple ASCII slug derived from the stem
        stem_ascii = ''.join(c if c.isascii() and c.isalnum() else '_'
                             for c in Path(docx_path).stem)[:40] or 'docx'
        out_dir = os.path.join(tmp_base, f"docx_images_{stem_ascii}")

    os.makedirs(out_dir, exist_ok=True)

    # Extract
    text = extract_text(docx_path)
    images, img_err = extract_images(docx_path, out_dir)

    result = {
        "text": text,
        "images": images,
        "image_count": len(images),
        "out_dir": out_dir,
        "error": img_err,
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
