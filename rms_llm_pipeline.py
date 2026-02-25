#!/usr/bin/env python3
"""Content-only LLM pipeline for resume tailoring with strict formatting lock.

Pipeline stages:
1) prepare: DOCX -> master JSON + content catalog + strict output schema + test prompts
2) generate: content catalog + prompt -> structured content patch -> tailored DOCX
3) test: run multiple prompts and validate formatting safety

Default LLM mode is `mock` (deterministic, no network required).
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from rms_docx_tool import DocxResumeTool, normalize_text
import xml.etree.ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}
ET.register_namespace("w", W_NS)


def w_tag(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def section_key_from_title(title: str) -> str:
    t = normalize_text(title).lower()
    t = re.sub(r"[^a-z0-9]+", "_", t).strip("_")
    return t or "section"


def load_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def save_json(path: Path, data: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, indent=2), encoding="utf-8")


def split_sections(content: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    section_indices = [i for i, p in enumerate(content) if p.get("semantic_type") == "section_title"]
    if not section_indices:
        return content[:], [], []

    prelude = content[: section_indices[0]]
    sections: list[dict[str, Any]] = []

    for idx, start in enumerate(section_indices):
        end = section_indices[idx + 1] if idx + 1 < len(section_indices) else len(content)
        block = content[start:end]
        title = normalize_text(block[0].get("text", ""))
        key = section_key_from_title(title)
        sections.append({
            "key": key,
            "title": title,
            "paragraphs": block,
        })

    trailing: list[dict[str, Any]] = []
    return prelude, sections, trailing


def build_catalog(master: dict[str, Any]) -> dict[str, Any]:
    prelude, sections, _ = split_sections(master["content"])

    catalog_sections = []
    for sec in sections:
        para_summaries = []
        for p in sec["paragraphs"]:
            para_summaries.append(
                {
                    "para_id": p["id"],
                    "semantic_type": p.get("semantic_type"),
                    "text": p.get("text", ""),
                    "keywords": p.get("keywords", []),
                }
            )
        catalog_sections.append(
            {
                "section_key": sec["key"],
                "section_title": sec["title"],
                "paragraphs": para_summaries,
            }
        )

    return {
        "schemaVersion": "1.0",
        "source": master.get("source", {}),
        "allowed_style_types": sorted((master.get("formatting", {}).get("keyword_style_types") or {}).keys()),
        "prelude_para_ids": [p["id"] for p in prelude],
        "sections": catalog_sections,
    }


def llm_output_schema(section_keys: list[str], style_types: list[str]) -> dict[str, Any]:
    return {
        "type": "object",
        "additionalProperties": False,
        "required": ["section_order", "paragraph_updates"],
        "properties": {
            "section_order": {
                "type": "array",
                "items": {"type": "string", "enum": section_keys},
                "minItems": len(section_keys),
                "maxItems": len(section_keys),
                "uniqueItems": True,
            },
            "paragraph_updates": {
                "type": "array",
                "items": {
                    "type": "object",
                    "additionalProperties": False,
                    "required": ["para_id", "new_text", "keywords"],
                    "properties": {
                        "para_id": {"type": "string"},
                        "new_text": {"type": "string"},
                        "keywords": {
                            "type": "array",
                            "items": {
                                "type": "object",
                                "additionalProperties": False,
                                "required": ["text", "style_type", "role"],
                                "properties": {
                                    "text": {"type": "string"},
                                    "style_type": {"type": "string", "enum": style_types},
                                    "role": {"type": "string"},
                                },
                            },
                        },
                    },
                },
            },
            "notes": {"type": "string"},
        },
    }


def validate_llm_output(payload: dict[str, Any], schema: dict[str, Any], catalog: dict[str, Any]) -> list[str]:
    errors: list[str] = []
    try:
        import jsonschema  # type: ignore

        jsonschema.validate(instance=payload, schema=schema)
    except Exception as exc:  # noqa: BLE001
        errors.append(f"jsonschema validation error: {exc}")

    known_para_ids = {
        p["para_id"]
        for sec in catalog["sections"]
        for p in sec["paragraphs"]
    }

    for upd in payload.get("paragraph_updates", []):
        pid = upd.get("para_id")
        if pid not in known_para_ids:
            errors.append(f"unknown para_id in update: {pid}")
        if "\n\n\n" in upd.get("new_text", ""):
            errors.append(f"suspicious new_text spacing for {pid}")

    return errors


@dataclass
class LLMRequest:
    catalog: dict[str, Any]
    prompt: str
    schema: dict[str, Any]


class MockLLMEngine:
    """Deterministic content-only generator for local validation."""

    def generate(self, request: LLMRequest) -> dict[str, Any]:
        prompt = request.prompt.lower()
        section_keys = [s["section_key"] for s in request.catalog["sections"]]

        # Section ordering heuristics.
        if any(k in prompt for k in ["research", "quant", "phd", "theory"]):
            target_order = [k for k in ["projects", "education", "experience", "skills"] if k in section_keys]
        elif any(k in prompt for k in ["consult", "client", "stakeholder"]):
            target_order = [k for k in ["experience", "skills", "projects", "education"] if k in section_keys]
        else:
            target_order = [k for k in ["experience", "projects", "skills", "education"] if k in section_keys]

        # Ensure all sections included once.
        rest = [k for k in section_keys if k not in target_order]
        section_order = target_order + rest

        keyword_targets = []
        if "data engineer" in prompt:
            keyword_targets = ["Python", "SQL", "ETL", "Snowflake", "Azure Data Factory", "dbt"]
        elif "consult" in prompt:
            keyword_targets = ["stakeholder", "client", "Power BI", "Snowflake", "delivery"]
        elif "ml" in prompt or "machine learning" in prompt:
            keyword_targets = ["PyTorch", "CUDA", "inference", "simulation", "learning"]

        updates: list[dict[str, Any]] = []
        max_updates = 10

        for sec in request.catalog["sections"]:
            for para in sec["paragraphs"]:
                if len(updates) >= max_updates:
                    break
                if para["semantic_type"] not in {"content_bullet", "skills_bullet"}:
                    continue
                text = para["text"]
                if not text.strip():
                    continue
                # Create concise rewrite by trimming trailing clauses, preserve factual core.
                rewritten = re.sub(r"\s+", " ", text).strip()
                rewritten = rewritten.replace("emphasizing", "with focus on")
                rewritten = rewritten.replace("enabling users to", "to")

                kws: list[dict[str, str]] = []

                # Preserve consulting underlined project prefixes if present.
                for k in para.get("keywords", []):
                    if k.get("role") == "project_title_prefix":
                        kws.append(
                            {
                                "text": k["text"],
                                "style_type": k.get("style_type", "b0_i0_u1"),
                                "role": "project_title_prefix",
                            }
                        )

                # Add bold highlights for prompt-relevant terms found in rewritten text.
                for target in keyword_targets:
                    if target.lower() in rewritten.lower():
                        kws.append({"text": target, "style_type": "b1_i0_u0", "role": "highlight_keyword"})

                # Avoid empty/no-op edits.
                if rewritten != text or kws:
                    updates.append(
                        {
                            "para_id": para["para_id"],
                            "new_text": rewritten,
                            "keywords": kws,
                        }
                    )
            if len(updates) >= max_updates:
                break

        return {
            "section_order": section_order,
            "paragraph_updates": updates,
            "notes": "mock_llm_generated",
        }


def style_type_from_flags(b: bool, i: bool, u: bool) -> str:
    return f"b{1 if b else 0}_i{1 if i else 0}_u{1 if u else 0}"


def parse_half_pt(size_str: Any) -> int:
    try:
        return int(size_str)
    except Exception:  # noqa: BLE001
        return 0


def pick_paragraph_run_styles(paragraph: dict[str, Any], run_styles: dict[str, Any]) -> tuple[str | None, dict[str, str]]:
    in_para_ids = [r.get("run_style") for r in paragraph.get("runs", []) if r.get("run_style") in run_styles]
    unique_ids = list(dict.fromkeys(in_para_ids))

    def style_type(rid: str) -> str:
        meta = run_styles.get(rid, {})
        return style_type_from_flags(bool(meta.get("bold")), bool(meta.get("italic")), bool(meta.get("underline")))

    base_style = None
    for rid in unique_ids:
        if style_type(rid) == "b0_i0_u0":
            base_style = rid
            break
    if base_style is None and unique_ids:
        base_style = unique_ids[0]

    target_size = 0
    if base_style:
        target_size = parse_half_pt(run_styles.get(base_style, {}).get("size"))
    if target_size == 0 and unique_ids:
        target_size = parse_half_pt(run_styles.get(unique_ids[0], {}).get("size"))

    style_type_to_run: dict[str, str] = {}
    by_type: dict[str, list[str]] = {}
    for rid in unique_ids:
        by_type.setdefault(style_type(rid), []).append(rid)
    for st, ids in by_type.items():
        if target_size <= 0 or len(ids) == 1:
            style_type_to_run[st] = ids[0]
        else:
            style_type_to_run[st] = min(ids, key=lambda x: abs(parse_half_pt(run_styles.get(x, {}).get("size")) - target_size))

    return base_style, style_type_to_run


def pick_global_fallback_styles(run_styles: dict[str, Any]) -> tuple[str | None, dict[str, str]]:
    base_style = None
    style_type_to_run: dict[str, str] = {}
    for rid, meta in run_styles.items():
        st = style_type_from_flags(bool(meta.get("bold")), bool(meta.get("italic")), bool(meta.get("underline")))
        style_type_to_run.setdefault(st, rid)
        if st == "b0_i0_u0" and base_style is None:
            base_style = rid
    if base_style is None and run_styles:
        base_style = next(iter(run_styles.keys()))
    return base_style, style_type_to_run


def find_non_overlapping_spans(text: str, keyword_entries: list[dict[str, str]]) -> list[dict[str, Any]]:
    spans: list[dict[str, Any]] = []
    occupied = [False] * len(text)

    # Longer keywords first to reduce overlap collisions.
    ordered = sorted(keyword_entries, key=lambda x: len(x.get("text", "")), reverse=True)
    low = text.lower()

    for kw in ordered:
        needle = kw.get("text", "")
        if not needle:
            continue
        needle_low = needle.lower()
        start = 0
        while True:
            idx = low.find(needle_low, start)
            if idx == -1:
                break
            end = idx + len(needle)
            if end <= len(text) and not any(occupied[idx:end]):
                for i in range(idx, end):
                    occupied[i] = True
                spans.append({
                    "start": idx,
                    "end": end,
                    "style_type": kw.get("style_type", "b1_i0_u0"),
                    "role": kw.get("role", "highlight_keyword"),
                })
                break
            start = idx + 1

    spans.sort(key=lambda x: x["start"])
    return spans


def text_to_tokens(segment: str) -> list[dict[str, str]]:
    if segment == "":
        return []
    tokens: list[dict[str, str]] = []
    buff = ""
    for ch in segment:
        if ch == "\t":
            if buff:
                tokens.append({"kind": "text", "text": buff})
                buff = ""
            tokens.append({"kind": "tab"})
        elif ch == "\n":
            if buff:
                tokens.append({"kind": "text", "text": buff})
                buff = ""
            tokens.append({"kind": "br"})
        else:
            buff += ch
    if buff:
        tokens.append({"kind": "text", "text": buff})
    return tokens


def rebuild_runs(new_text: str, keywords: list[dict[str, str]], base_run_style: str, style_type_to_run: dict[str, str]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    spans = find_non_overlapping_spans(new_text, keywords)
    runs: list[dict[str, Any]] = []
    formatted_spans: list[dict[str, Any]] = []

    cursor = 0
    for sp in spans:
        s, e = sp["start"], sp["end"]
        if s > cursor:
            seg = new_text[cursor:s]
            runs.append(
                {
                    "text": seg,
                    "tokens": text_to_tokens(seg),
                    "run_style": base_run_style,
                    "is_bold": False,
                    "is_italic": False,
                    "is_underline": False,
                }
            )

        seg = new_text[s:e]
        st = sp["style_type"]
        run_style = style_type_to_run.get(st, base_run_style)
        is_b = st.startswith("b1")
        is_i = "_i1_" in st
        is_u = st.endswith("_u1")
        runs.append(
            {
                "text": seg,
                "tokens": text_to_tokens(seg),
                "run_style": run_style,
                "is_bold": is_b,
                "is_italic": is_i,
                "is_underline": is_u,
            }
        )
        formatted_spans.append(
            {
                "text": seg,
                "normalized_text": normalize_text(seg),
                "run_style": run_style,
                "style_type": st,
                "role": sp["role"],
                "start": s,
                "end": e,
            }
        )
        cursor = e

    if cursor < len(new_text):
        seg = new_text[cursor:]
        runs.append(
            {
                "text": seg,
                "tokens": text_to_tokens(seg),
                "run_style": base_run_style,
                "is_bold": False,
                "is_italic": False,
                "is_underline": False,
            }
        )

    if not runs:
        runs = [
            {
                "text": new_text,
                "tokens": text_to_tokens(new_text),
                "run_style": base_run_style,
                "is_bold": False,
                "is_italic": False,
                "is_underline": False,
            }
        ]

    return runs, formatted_spans


def apply_llm_output(master: dict[str, Any], llm_output: dict[str, Any]) -> dict[str, Any]:
    out = copy.deepcopy(master)

    # Apply paragraph text updates.
    para_by_id = {p["id"]: p for p in out["content"]}
    run_styles = out.get("formatting", {}).get("run_styles", {})
    global_base_style, global_style_map = pick_global_fallback_styles(run_styles)
    if global_base_style is None:
        raise ValueError("No run style found in master formatting")

    for upd in llm_output.get("paragraph_updates", []):
        pid = upd["para_id"]
        p = para_by_id.get(pid)
        if not p:
            continue
        new_text = upd.get("new_text", p.get("text", ""))
        if "\n" not in p.get("text", ""):
            new_text = new_text.replace("\r", " ").replace("\n", " ")
        # Preserve tabs because they drive right-aligned location/date layout rows.
        new_text = re.sub(r" {2,}", " ", new_text).strip()
        keywords = upd.get("keywords", [])

        local_base, local_map = pick_paragraph_run_styles(p, run_styles)
        base_run_style = local_base or global_base_style
        style_type_to_run = dict(global_style_map)
        style_type_to_run.update(local_map)

        runs, formatted_spans = rebuild_runs(new_text, keywords, base_run_style, style_type_to_run)
        p["text"] = new_text
        p["runs"] = runs
        p["formatted_spans"] = formatted_spans
        if p.get("semantic_type") == "content_bullet":
            p["keywords"] = [
                {
                    "text": s["text"],
                    "style_type": s["style_type"],
                    "role": s["role"],
                    "start": s["start"],
                    "end": s["end"],
                }
                for s in formatted_spans
            ]

    # Apply section reorder while preserving prelude and section block internals.
    prelude, sections, trailing = split_sections(out["content"])
    section_map = {s["key"]: s for s in sections}
    requested_order = llm_output.get("section_order", [s["key"] for s in sections])
    ordered_sections = [section_map[k] for k in requested_order if k in section_map]

    merged = prelude + [p for sec in ordered_sections for p in sec["paragraphs"]] + trailing
    out["content"] = prune_layout_spacers(merged)
    out["post_render"] = {
        "pagination_guards": {
            "enabled": True,
            "keep_next_semantic_types": ["section_title", "item_title_row", "item_subtitle_row"],
            "keep_lines_semantic_types": ["content_bullet", "skills_bullet"],
        }
    }
    return out


def is_layout_only_empty_paragraph(p: dict[str, Any]) -> bool:
    text = p.get("text", "")
    if text not in {"", " ", "\t", "\n"}:
        return False
    runs = p.get("runs", [])
    if not runs:
        return True
    # If a run has meaningful text, keep it.
    for r in runs:
        if normalize_text(r.get("text", "")):
            return False
        for tok in r.get("tokens", []):
            kind = tok.get("kind")
            if kind in {"tab"}:
                continue
            if kind == "text" and normalize_text(tok.get("text", "")):
                return False
            # Preserve explicit page breaks if present.
            if kind == "br" and tok.get("type") == "page":
                return False
    return True


def prune_layout_spacers(content: list[dict[str, Any]]) -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []
    for p in content:
        if is_layout_only_empty_paragraph(p):
            continue
        out.append(p)
    return out


def validate_rendered_against_json(tool: DocxResumeTool, tailored_json: dict[str, Any], rendered_docx: Path) -> dict[str, Any]:
    rendered = tool.extract(rendered_docx)

    style_mismatches = []
    t_content = tailored_json["content"]
    r_content = rendered["content"]

    if len(t_content) != len(r_content):
        style_mismatches.append(
            {
                "type": "paragraph_count_mismatch",
                "expected": len(t_content),
                "actual": len(r_content),
            }
        )

    for i, (tp, rp) in enumerate(zip(t_content, r_content), start=1):
        if tp.get("num_id") != rp.get("num_id") or tp.get("ilvl") != rp.get("ilvl"):
            style_mismatches.append(
                {
                    "type": "numbering_mismatch",
                    "index": i,
                    "expected": {"num_id": tp.get("num_id"), "ilvl": tp.get("ilvl")},
                    "actual": {"num_id": rp.get("num_id"), "ilvl": rp.get("ilvl")},
                }
            )
        tr = tp.get("runs", [])
        rr = rp.get("runs", [])
        if len(tr) != len(rr):
            style_mismatches.append(
                {
                    "type": "run_count_mismatch",
                    "index": i,
                    "expected": len(tr),
                    "actual": len(rr),
                }
            )
        else:
            for j, (a, b) in enumerate(zip(tr, rr), start=1):
                if a.get("run_style") != b.get("run_style"):
                    style_mismatches.append(
                        {
                            "type": "run_style_mismatch",
                            "index": i,
                            "run": j,
                            "expected": a.get("run_style"),
                            "actual": b.get("run_style"),
                        }
                    )

    return {
        "ok": len(style_mismatches) == 0,
        "mismatch_count": len(style_mismatches),
        "mismatches": style_mismatches,
    }


def ensure_ppr(p: ET.Element) -> ET.Element:
    ppr = p.find("w:pPr", NS)
    if ppr is None:
        ppr = ET.Element(w_tag("pPr"))
        p.insert(0, ppr)
    return ppr


def ensure_empty_tag(parent: ET.Element, local: str) -> None:
    if parent.find(f"w:{local}", NS) is None:
        parent.append(ET.Element(w_tag(local)))


def apply_pagination_guards(rendered_docx: Path, content: list[dict[str, Any]], cfg: dict[str, Any] | None) -> None:
    if not cfg or not cfg.get("enabled"):
        return

    keep_next_types = set(cfg.get("keep_next_semantic_types", []))
    keep_lines_types = set(cfg.get("keep_lines_semantic_types", []))

    with zipfile.ZipFile(rendered_docx, "r") as zf:
        parts = {n: zf.read(n) for n in zf.namelist()}

    doc_xml = parts.get("word/document.xml")
    if not doc_xml:
        return

    root = ET.fromstring(doc_xml)
    body = root.find("w:body", NS)
    if body is None:
        return
    paras = body.findall("w:p", NS)
    n = min(len(paras), len(content))

    for i in range(n):
        sem = content[i].get("semantic_type")
        ppr = ensure_ppr(paras[i])
        if sem in keep_next_types:
            ensure_empty_tag(ppr, "keepNext")
        if sem in keep_lines_types:
            ensure_empty_tag(ppr, "keepLines")

    parts["word/document.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(rendered_docx, "w", compression=zipfile.ZIP_DEFLATED) as out_zip:
        for name, data in parts.items():
            out_zip.writestr(name, data)


def default_test_prompts() -> list[dict[str, str]]:
    return [
        {
            "id": "data_engineer_focus",
            "prompt": "Tailor this resume for a Data Engineer role focused on ETL, SQL, Snowflake, dbt, and Azure Data Factory. Prioritize production data pipelines and measurable impact.",
        },
        {
            "id": "consulting_analytics_focus",
            "prompt": "Tailor this resume for analytics consulting roles. Emphasize client-facing projects, stakeholder communication, and delivery outcomes while preserving technical credibility.",
        },
        {
            "id": "ml_research_focus",
            "prompt": "Tailor this resume for machine learning research engineering internships. Highlight CUDA, PyTorch, simulations, and mathematically rigorous project work.",
        },
    ]


def cmd_prepare(args: argparse.Namespace) -> int:
    tool = DocxResumeTool()
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    master = tool.extract(Path(args.input_docx))
    catalog = build_catalog(master)
    schema = llm_output_schema(
        section_keys=[s["section_key"] for s in catalog["sections"]],
        style_types=sorted(catalog.get("allowed_style_types", [])) or ["b1_i0_u0", "b0_i0_u1", "b0_i1_u0"],
    )
    prompts = default_test_prompts()

    save_json(out_dir / "master_resume.json", master)
    save_json(out_dir / "master_content_catalog.json", catalog)
    save_json(out_dir / "llm_output_schema.json", schema)
    save_json(out_dir / "test_user_prompts.json", {"prompts": prompts})

    print(f"Prepared artifacts in {out_dir}")
    return 0


def run_single_generate(master_json_path: Path, prompt: str, out_dir: Path, mode: str) -> dict[str, Any]:
    tool = DocxResumeTool()

    master = load_json(master_json_path)
    catalog = build_catalog(master)
    schema = llm_output_schema(
        section_keys=[s["section_key"] for s in catalog["sections"]],
        style_types=sorted(catalog.get("allowed_style_types", [])) or ["b1_i0_u0", "b0_i0_u1", "b0_i1_u0"],
    )

    if mode != "mock":
        raise ValueError("Only mock mode is currently implemented in this local pipeline")

    engine = MockLLMEngine()
    llm_input = {
        "catalog": catalog,
        "prompt": prompt,
        "schema": schema,
    }
    llm_output = engine.generate(LLMRequest(catalog=catalog, prompt=prompt, schema=schema))

    validation_errors = validate_llm_output(llm_output, schema, catalog)
    if validation_errors:
        raise ValueError("LLM output failed strict validation: " + " | ".join(validation_errors))

    tailored = apply_llm_output(master, llm_output)

    out_dir.mkdir(parents=True, exist_ok=True)
    save_json(out_dir / "llm_input_package.json", llm_input)
    save_json(out_dir / "llm_output.json", llm_output)
    save_json(out_dir / "tailored_master_resume.json", tailored)

    rendered_docx = out_dir / "tailored_resume.docx"
    tool.render(out_dir / "tailored_master_resume.json", rendered_docx)
    apply_pagination_guards(
        rendered_docx=rendered_docx,
        content=tailored.get("content", []),
        cfg=((tailored.get("post_render") or {}).get("pagination_guards") or {}),
    )

    report = validate_rendered_against_json(tool, tailored, rendered_docx)
    save_json(out_dir / "validation_report.json", report)

    return {
        "ok": report["ok"],
        "validation_mismatch_count": report["mismatch_count"],
        "rendered_docx": str(rendered_docx),
        "artifacts_dir": str(out_dir),
        "prompt": prompt,
    }


def cmd_generate(args: argparse.Namespace) -> int:
    res = run_single_generate(
        master_json_path=Path(args.master_json),
        prompt=args.prompt,
        out_dir=Path(args.out_dir),
        mode=args.mode,
    )
    print(json.dumps(res, indent=2))
    return 0 if res["ok"] else 2


def cmd_test(args: argparse.Namespace) -> int:
    base_dir = Path(args.out_dir)
    prep_dir = base_dir / "prepared"
    prep_args = argparse.Namespace(input_docx=args.input_docx, out_dir=str(prep_dir))
    cmd_prepare(prep_args)

    prompts = load_json(prep_dir / "test_user_prompts.json").get("prompts", [])
    master_json_path = prep_dir / "master_resume.json"

    all_results = []
    failures = 0

    for p in prompts:
        pid = p["id"]
        out_dir = base_dir / "runs" / pid
        res = run_single_generate(master_json_path, p["prompt"], out_dir, mode=args.mode)
        res["id"] = pid
        all_results.append(res)
        if not res["ok"]:
            failures += 1

    summary = {
        "ok": failures == 0,
        "total": len(all_results),
        "failures": failures,
        "results": all_results,
    }
    save_json(base_dir / "test_summary.json", summary)
    print(json.dumps(summary, indent=2))
    return 0 if failures == 0 else 2


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Content-only LLM tailoring pipeline")
    sub = p.add_subparsers(dest="cmd", required=True)

    p_prepare = sub.add_parser("prepare", help="Create master artifacts from DOCX")
    p_prepare.add_argument("input_docx", help="Master DOCX path")
    p_prepare.add_argument("out_dir", help="Output directory")

    p_gen = sub.add_parser("generate", help="Run one prompt through strict pipeline")
    p_gen.add_argument("master_json", help="Prepared master_resume.json path")
    p_gen.add_argument("prompt", help="User prompt/job description")
    p_gen.add_argument("out_dir", help="Output directory for this run")
    p_gen.add_argument("--mode", default="mock", choices=["mock"], help="LLM mode")

    p_test = sub.add_parser("test", help="Run built-in test prompts end-to-end")
    p_test.add_argument("input_docx", help="Master DOCX path")
    p_test.add_argument("out_dir", help="Base output directory")
    p_test.add_argument("--mode", default="mock", choices=["mock"], help="LLM mode")

    return p


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()

    if args.cmd == "prepare":
        return cmd_prepare(args)
    if args.cmd == "generate":
        return cmd_generate(args)
    if args.cmd == "test":
        return cmd_test(args)

    parser.print_help()
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
