# Resume DOCX Parser/Renderer (MVP)

This repo now contains a parser-renderer loop for your master resume DOCX:

- `DOCX -> master_resume.json` (content + formatting)
- `master_resume.json -> DOCX`
- structural diff check between original and rendered DOCX

## File

- `rms_docx_tool.py`

## Commands

### 1) Extract JSON from master DOCX

```bash
python3 rms_docx_tool.py extract \
  "/Users/virajbansal/Downloads/Viraj Bansal Technical Resume.docx" \
  out/master_resume.json
```

### 2) Render DOCX from JSON

```bash
python3 rms_docx_tool.py render \
  out/master_resume.json \
  out/rendered_resume.docx
```

### 3) Compare original vs rendered

```bash
python3 rms_docx_tool.py compare \
  "/Users/virajbansal/Downloads/Viraj Bansal Technical Resume.docx" \
  out/rendered_resume.docx \
  --output-report out/diff_report.json
```

### 4) One-command roundtrip

```bash
python3 rms_docx_tool.py roundtrip \
  "/Users/virajbansal/Downloads/Viraj Bansal Technical Resume.docx" \
  out
```

Outputs:

- `out/master_resume.json`
- `out/rendered_resume.docx`
- `out/diff_report.json`

## Notes

- The extracted JSON keeps paragraph order authoritative (`content` list order).
- Formatting is captured as reusable paragraph/run style buckets plus numbering XML.
- Semantic labels are inferred with regex/heuristics (`section_title`, `item_title_row`, `content_bullet`, etc.).
- Current compare is structural/style-aware (paragraph text/order, numbering, run styles).
