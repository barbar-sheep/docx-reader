---
name: docx-reader
description: Use this skill when the user wants to read, analyze, or extract content from a Word document (.docx file), especially when the document contains images, diagrams, tables, or protocol specifications. Trigger phrases include "read this docx", "read the Word document", "analyze the Word file", "extract content from docx", "open this .docx".
---

# docx-reader Skill

This skill reads `.docx` Word documents and gives you full access to their text **and** images. It supports macro-enabled documents (`.docm` packaged as `.docx`) and non-ASCII (CJK) file paths on Windows.

## Script location

```
D:\project\docx_reader\skill.py
```

## How to read a .docx file

**Step 1 — Run the extractor**

For ASCII paths:
```bash
python D:\project\docx_reader\skill.py "<absolute_path>"
```

For non-ASCII (Chinese) paths on Windows — encode the path as hex first:
```python
# In a helper script or one-liner:
import os, subprocess
docx_path = r"F:\UWB\<filename>.docx"   # replace with actual path
path_hex = docx_path.encode('gbk').hex()
subprocess.run(['python', r'D:\project\docx_reader\skill.py', '--path-hex', path_hex])
```

Or use the provided helper:
```bash
python D:\project\docx_reader\_test_run.py
```

The script outputs JSON to stdout:
```json
{
  "text": "...full document text paragraphs and tables...",
  "images": [
    {"index": 1, "path": "C:\\Temp\\docx_images_xxx\\image001.png", "filename": "word/media/image1.png"}
  ],
  "image_count": 78,
  "out_dir": "C:\\Temp\\docx_images_xxx",
  "error": null
}
```

**Step 2 — Read the text**

The `text` field contains all paragraphs and table rows in document order. Tables are formatted as `cell1 | cell2 | cell3`. Report the full content to the user.

**Step 3 — Read each image with the Read tool**

For every entry in `images`, use the Read tool on the `path` value. Claude Code can view PNG/JPG images directly. Describe what each image contains:
- Protocol frame diagrams: list every field, its bit width, and meaning.
- Tables/charts: describe all values and structure.
- Flow charts: describe nodes and connections.

**Step 4 — Synthesize**

Combine text and image descriptions. Cross-reference text mentions of figures ("见图5", "表40", "如图所示") with the corresponding extracted image.

## Notes

- Images are saved to a temp directory with an ASCII name to avoid encoding issues.
- `.emf`/`.wmf` files are converted to PNG via PIL; complex vector drawings may render partially.
- If `error` is non-null, report it and proceed with whatever was extracted.
- The script bypasses python-docx's content-type check, so it works on both `.docx` and macro-enabled files.
