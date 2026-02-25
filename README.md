# Resume DOCX Parser + Content-Only LLM Pipeline

This repo contains two local tools:

- `rms_docx_tool.py`: DOCX parser/renderer/diff for format-fidelity roundtrips
- `rms_llm_pipeline.py`: strict content-only tailoring pipeline (LLM layer) with formatting lock

## 1) Parser/Renderer Tool

### Extract JSON from DOCX

```bash
python3 rms_docx_tool.py extract \
  "/Users/virajbansal/Downloads/Viraj Bansal Resume.docx" \
  out/master_resume.json
```

### Render DOCX from JSON

```bash
python3 rms_docx_tool.py render \
  out/master_resume.json \
  out/rendered_resume.docx
```

### Compare original vs rendered

```bash
python3 rms_docx_tool.py compare \
  "/Users/virajbansal/Downloads/Viraj Bansal Resume.docx" \
  out/rendered_resume.docx \
  --output-report out/diff_report.json
```

### One-command roundtrip

```bash
python3 rms_docx_tool.py roundtrip \
  "/Users/virajbansal/Downloads/Viraj Bansal Resume.docx" \
  out
```

## 2) Content-Only LLM Pipeline

The LLM output is schema-constrained and can only edit:

- section ordering (`section_order`)
- raw paragraph text (`paragraph_updates[].new_text`)
- keyword emphasis annotations (`paragraph_updates[].keywords[]`)

It cannot edit formatting rules.

### Prepare artifacts

```bash
python3 rms_llm_pipeline.py prepare \
  "/Users/virajbansal/Downloads/Viraj Bansal Resume.docx" \
  pipeline_demo/prepared
```

Outputs include:

- `master_resume.json`
- `master_content_catalog.json`
- `llm_output_schema.json`
- `test_user_prompts.json`

### Generate one tailored resume

```bash
python3 rms_llm_pipeline.py generate \
  pipeline_demo/prepared/master_resume.json \
  "Tailor for data engineer roles focused on Snowflake and ETL." \
  pipeline_demo/runs/single \
  --mode mock
```

### Run full multi-prompt test suite

```bash
python3 rms_llm_pipeline.py test \
  "/Users/virajbansal/Downloads/Viraj Bansal Resume.docx" \
  pipeline_demo \
  --mode mock
```

This runs built-in test prompts and writes:

- `pipeline_demo/runs/<prompt_id>/tailored_resume.docx`
- `pipeline_demo/runs/<prompt_id>/validation_report.json`
- `pipeline_demo/test_summary.json`

## Notes

- The current LLM mode is deterministic `mock` for local reproducible tests.
- Formatting fidelity is enforced by preserving paragraph/run style IDs and numbering metadata.
- Underlined consulting project-title prefixes are extracted as structured keyword spans (`role=project_title_prefix`).
