#!/usr/bin/env python3
"""DOCX parser/renderer/diff tool for resume round-trip fidelity checks.

Commands:
  extract  : DOCX -> master_resume.json
  render   : master_resume.json -> DOCX
  compare  : original DOCX vs rendered DOCX structural diff report
  roundtrip: extract + render + compare in one command
"""

from __future__ import annotations

import argparse
import copy
import hashlib
import json
import re
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any
import xml.etree.ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}
ET.register_namespace("w", W_NS)


def w_tag(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def sha1(s: str) -> str:
    return hashlib.sha1(s.encode("utf-8")).hexdigest()[:12]


def canonical_xml(elem: ET.Element | None) -> str:
    if elem is None:
        return ""
    return ET.tostring(elem, encoding="unicode")


def normalize_text(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def detect_semantic_type(paragraph: dict[str, Any]) -> str:
    text = normalize_text(paragraph.get("text", ""))
    if not text:
        return "empty"

    # Section headings are usually all caps and not numbered.
    if paragraph.get("num_id") is None and re.fullmatch(r"[A-Z][A-Z\s&/]+", text):
        return "section_title"

    num_id = paragraph.get("num_id")
    if num_id == "1":
        return "skills_bullet"
    if num_id in {"2", "3"}:
        return "content_bullet"

    # Heuristic for title rows (org/project) vs subtitle rows (role/date)
    run_kinds = paragraph.get("runs", [])
    has_bold = any(r.get("run_style", "").endswith("_b") or r.get("is_bold") for r in run_kinds)
    has_italic = any(r.get("run_style", "").endswith("_i") or r.get("is_italic") for r in run_kinds)

    if has_bold and not paragraph.get("num_id"):
        return "item_title_row"
    if has_italic and not paragraph.get("num_id"):
        return "item_subtitle_row"

    return "body_line"


@dataclass
class ResumeDoc:
    package_parts: dict[str, bytes]
    document_tree: ET.ElementTree
    body_paragraphs: list[ET.Element]
    sect_pr: ET.Element | None


class DocxResumeTool:
    def load_docx(self, docx_path: Path) -> ResumeDoc:
        with zipfile.ZipFile(docx_path, "r") as zf:
            parts = {name: zf.read(name) for name in zf.namelist()}

        if "word/document.xml" not in parts:
            raise ValueError("DOCX missing word/document.xml")

        root = ET.fromstring(parts["word/document.xml"])
        tree = ET.ElementTree(root)

        body = root.find("w:body", NS)
        if body is None:
            raise ValueError("document.xml missing body")

        paragraphs = [p for p in body.findall("w:p", NS)]
        sect_pr = body.find("w:sectPr", NS)
        return ResumeDoc(parts, tree, paragraphs, sect_pr)

    def extract(self, docx_path: Path) -> dict[str, Any]:
        doc = self.load_docx(docx_path)

        style_run_map: dict[str, str] = {}
        style_p_map: dict[str, str] = {}
        run_styles: dict[str, Any] = {}
        paragraph_styles: dict[str, Any] = {}

        paragraphs_json: list[dict[str, Any]] = []

        for idx, p in enumerate(doc.body_paragraphs):
            text = self._paragraph_text_with_tokens(p)

            ppr = p.find("w:pPr", NS)
            ppr_xml = canonical_xml(ppr)
            p_style_id = style_p_map.get(ppr_xml)
            if not p_style_id:
                p_style_id = f"p_{sha1(ppr_xml or f'none_{idx}') }"
                style_p_map[ppr_xml] = p_style_id
                paragraph_styles[p_style_id] = {
                    "xml": ppr_xml,
                    "num": self._extract_num_props(ppr),
                    "spacing": self._extract_spacing(ppr),
                    "indent": self._extract_indent(ppr),
                }

            runs_json: list[dict[str, Any]] = []
            for run_idx, r in enumerate(p.findall("w:r", NS)):
                run_tokens = self._extract_run_tokens(r)
                run_text = self._tokens_to_text(run_tokens)
                if run_text == "" and not run_tokens:
                    continue
                rpr = r.find("w:rPr", NS)
                rpr_xml = canonical_xml(rpr)
                r_style_id = style_run_map.get(rpr_xml)
                if not r_style_id:
                    flags = self._extract_run_flags(rpr)
                    suffix = ""
                    if flags["bold"]:
                        suffix += "_b"
                    if flags["italic"]:
                        suffix += "_i"
                    if flags["underline"]:
                        suffix += "_u"
                    r_style_id = f"r_{sha1(rpr_xml or f'none_{idx}_{run_idx}')}{suffix}"
                    style_run_map[rpr_xml] = r_style_id
                    run_styles[r_style_id] = {
                        "xml": rpr_xml,
                        **flags,
                    }

                runs_json.append(
                    {
                        "text": run_text,
                        "tokens": run_tokens,
                        "run_style": r_style_id,
                        "is_bold": run_styles[r_style_id]["bold"],
                        "is_italic": run_styles[r_style_id]["italic"],
                        "is_underline": run_styles[r_style_id]["underline"],
                    }
                )

            paragraph_data = {
                "id": f"para_{idx+1}",
                "text": text,
                "paragraph_style": p_style_id,
                "num_id": paragraph_styles[p_style_id]["num"].get("numId"),
                "ilvl": paragraph_styles[p_style_id]["num"].get("ilvl"),
                "runs": runs_json,
            }
            paragraph_data["semantic_type"] = detect_semantic_type(paragraph_data)
            formatted_spans = self._extract_formatted_spans(paragraph_data)
            paragraph_data["formatted_spans"] = formatted_spans
            if paragraph_data["semantic_type"] == "content_bullet":
                paragraph_data["keywords"] = [
                    {
                        "text": span["text"],
                        "style_type": span["style_type"],
                        "role": span["role"],
                        "start": span["start"],
                        "end": span["end"],
                    }
                    for span in formatted_spans
                ]
            paragraphs_json.append(paragraph_data)

        numbering_xml = doc.package_parts.get("word/numbering.xml", b"").decode("utf-8", errors="ignore")
        keyword_style_types = self._build_keyword_style_types(run_styles)

        payload = {
            "schemaVersion": "1.0",
            "source": {
                "docxPath": str(docx_path),
                "filename": docx_path.name,
            },
            "formatting": {
                "paragraph_styles": paragraph_styles,
                "run_styles": run_styles,
                "keyword_style_types": keyword_style_types,
                "numbering_xml": numbering_xml,
            },
            "content": paragraphs_json,
        }
        return payload

    def render(self, json_path: Path, output_docx: Path) -> None:
        data = json.loads(json_path.read_text(encoding="utf-8"))
        src_path = Path(data["source"]["docxPath"])
        if not src_path.exists():
            raise FileNotFoundError(f"Source DOCX not found: {src_path}")

        original = self.load_docx(src_path)
        root = original.document_tree.getroot()
        body = root.find("w:body", NS)
        if body is None:
            raise ValueError("document body missing")

        # Rebuild full body paragraphs from JSON in-order.
        for child in list(body):
            body.remove(child)

        p_styles = data["formatting"]["paragraph_styles"]
        r_styles = data["formatting"]["run_styles"]

        for para in data["content"]:
            p = ET.Element(w_tag("p"))

            p_style_key = para["paragraph_style"]
            ppr_xml = p_styles[p_style_key]["xml"]
            if ppr_xml:
                ppr = ET.fromstring(ppr_xml)
                p.append(copy.deepcopy(ppr))

            for run in para["runs"]:
                r = ET.Element(w_tag("r"))
                r_style_key = run["run_style"]
                rpr_xml = r_styles[r_style_key]["xml"]
                if rpr_xml:
                    rpr = ET.fromstring(rpr_xml)
                    r.append(copy.deepcopy(rpr))

                tokens = run.get("tokens")
                if not tokens:
                    tokens = [{"kind": "text", "text": run.get("text", "")}]

                for token in tokens:
                    kind = token.get("kind")
                    if kind == "text":
                        t = ET.Element(w_tag("t"))
                        val = token.get("text", "")
                        if val.startswith(" ") or val.endswith(" "):
                            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                        t.text = val
                        r.append(t)
                    elif kind == "tab":
                        r.append(ET.Element(w_tag("tab")))
                    elif kind == "br":
                        br = ET.Element(w_tag("br"))
                        br_type = token.get("type")
                        if br_type:
                            br.set(w_tag("type"), br_type)
                        r.append(br)
                    elif kind == "cr":
                        r.append(ET.Element(w_tag("cr")))
                p.append(r)

            body.append(p)

        # Preserve section properties from original document.
        if original.sect_pr is not None:
            body.append(copy.deepcopy(original.sect_pr))

        xml_bytes = ET.tostring(root, encoding="utf-8", xml_declaration=True)

        output_docx.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(output_docx, "w", compression=zipfile.ZIP_DEFLATED) as out_zip:
            for name, content in original.package_parts.items():
                if name == "word/document.xml":
                    out_zip.writestr(name, xml_bytes)
                else:
                    out_zip.writestr(name, content)

    def compare(self, original_docx: Path, rendered_docx: Path) -> dict[str, Any]:
        orig = self.extract(original_docx)
        rend = self.extract(rendered_docx)

        diffs: list[dict[str, Any]] = []

        o_content = orig["content"]
        r_content = rend["content"]

        if len(o_content) != len(r_content):
            diffs.append(
                {
                    "type": "paragraph_count_mismatch",
                    "original": len(o_content),
                    "rendered": len(r_content),
                }
            )

        for i, (op, rp) in enumerate(zip(o_content, r_content), start=1):
            if op["text"] != rp["text"]:
                diffs.append({"type": "text_mismatch", "index": i, "original": op["text"], "rendered": rp["text"]})

            if op["num_id"] != rp["num_id"] or op["ilvl"] != rp["ilvl"]:
                diffs.append(
                    {
                        "type": "numbering_mismatch",
                        "index": i,
                        "original": {"num_id": op["num_id"], "ilvl": op["ilvl"]},
                        "rendered": {"num_id": rp["num_id"], "ilvl": rp["ilvl"]},
                    }
                )

            if len(op["runs"]) != len(rp["runs"]):
                diffs.append(
                    {
                        "type": "run_count_mismatch",
                        "index": i,
                        "original": len(op["runs"]),
                        "rendered": len(rp["runs"]),
                    }
                )
                continue

            for run_idx, (orun, rrun) in enumerate(zip(op["runs"], rp["runs"]), start=1):
                if orun["text"] != rrun["text"]:
                    diffs.append(
                        {
                            "type": "run_text_mismatch",
                            "index": i,
                            "run": run_idx,
                            "original": orun["text"],
                            "rendered": rrun["text"],
                        }
                    )
                if (orun["is_bold"], orun["is_italic"], orun["is_underline"]) != (
                    rrun["is_bold"],
                    rrun["is_italic"],
                    rrun["is_underline"],
                ):
                    diffs.append(
                        {
                            "type": "run_format_mismatch",
                            "index": i,
                            "run": run_idx,
                            "original": {
                                "bold": orun["is_bold"],
                                "italic": orun["is_italic"],
                                "underline": orun["is_underline"],
                            },
                            "rendered": {
                                "bold": rrun["is_bold"],
                                "italic": rrun["is_italic"],
                                "underline": rrun["is_underline"],
                            },
                        }
                    )

        return {
            "ok": len(diffs) == 0,
            "diff_count": len(diffs),
            "diffs": diffs,
        }

    @staticmethod
    def _extract_run_flags(rpr: ET.Element | None) -> dict[str, Any]:
        out = {"bold": False, "italic": False, "underline": False, "font": None, "size": None, "color": None}
        if rpr is None:
            return out

        out["bold"] = rpr.find("w:b", NS) is not None
        out["italic"] = rpr.find("w:i", NS) is not None

        u = rpr.find("w:u", NS)
        if u is not None and u.attrib.get(w_tag("val"), "single") != "none":
            out["underline"] = True

        rfonts = rpr.find("w:rFonts", NS)
        if rfonts is not None:
            out["font"] = rfonts.attrib.get(w_tag("ascii")) or rfonts.attrib.get(w_tag("hAnsi"))

        sz = rpr.find("w:sz", NS)
        if sz is not None:
            out["size"] = sz.attrib.get(w_tag("val"))

        color = rpr.find("w:color", NS)
        if color is not None:
            out["color"] = color.attrib.get(w_tag("val"))

        return out

    @staticmethod
    def _extract_num_props(ppr: ET.Element | None) -> dict[str, Any]:
        out = {"numId": None, "ilvl": None}
        if ppr is None:
            return out
        numpr = ppr.find("w:numPr", NS)
        if numpr is None:
            return out

        num_id = numpr.find("w:numId", NS)
        ilvl = numpr.find("w:ilvl", NS)
        if num_id is not None:
            out["numId"] = num_id.attrib.get(w_tag("val"))
        if ilvl is not None:
            out["ilvl"] = ilvl.attrib.get(w_tag("val"))
        return out

    @staticmethod
    def _extract_spacing(ppr: ET.Element | None) -> dict[str, Any]:
        if ppr is None:
            return {}
        spacing = ppr.find("w:spacing", NS)
        if spacing is None:
            return {}
        return {k.split("}")[-1]: v for k, v in spacing.attrib.items()}

    @staticmethod
    def _extract_indent(ppr: ET.Element | None) -> dict[str, Any]:
        if ppr is None:
            return {}
        ind = ppr.find("w:ind", NS)
        if ind is None:
            return {}
        return {k.split("}")[-1]: v for k, v in ind.attrib.items()}

    @staticmethod
    def _extract_run_tokens(run: ET.Element) -> list[dict[str, Any]]:
        tokens: list[dict[str, Any]] = []
        for child in list(run):
            local = child.tag.split("}")[-1]
            if local == "t":
                tokens.append({"kind": "text", "text": child.text or ""})
            elif local == "tab":
                tokens.append({"kind": "tab"})
            elif local == "br":
                br_type = child.attrib.get(w_tag("type"))
                tok = {"kind": "br"}
                if br_type:
                    tok["type"] = br_type
                tokens.append(tok)
            elif local == "cr":
                tokens.append({"kind": "cr"})
        return tokens

    @staticmethod
    def _tokens_to_text(tokens: list[dict[str, Any]]) -> str:
        out: list[str] = []
        for tok in tokens:
            kind = tok.get("kind")
            if kind == "text":
                out.append(tok.get("text", ""))
            elif kind == "tab":
                out.append("\t")
            elif kind in {"br", "cr"}:
                out.append("\n")
        return "".join(out)

    def _paragraph_text_with_tokens(self, paragraph: ET.Element) -> str:
        parts: list[str] = []
        for run in paragraph.findall("w:r", NS):
            parts.append(self._tokens_to_text(self._extract_run_tokens(run)))
        return "".join(parts)

    def _extract_formatted_spans(self, paragraph_data: dict[str, Any]) -> list[dict[str, Any]]:
        spans: list[dict[str, Any]] = []
        cursor = 0
        para_text = paragraph_data.get("text", "")
        semantic_type = paragraph_data.get("semantic_type")

        for run in paragraph_data.get("runs", []):
            run_text = run.get("text", "")
            run_len = len(run_text)
            start = cursor
            end = cursor + run_len
            cursor = end

            if run_len == 0:
                continue
            if not (run.get("is_bold") or run.get("is_italic") or run.get("is_underline")):
                continue

            text_norm = normalize_text(run_text)
            if not text_norm:
                continue

            style_type = self._style_type_name(run.get("is_bold", False), run.get("is_italic", False), run.get("is_underline", False))
            role = self._infer_keyword_role(text_norm, style_type, semantic_type, para_text, start)
            spans.append(
                {
                    "text": run_text,
                    "normalized_text": text_norm,
                    "run_style": run.get("run_style"),
                    "style_type": style_type,
                    "role": role,
                    "start": start,
                    "end": end,
                }
            )
        return spans

    @staticmethod
    def _style_type_name(is_bold: bool, is_italic: bool, is_underline: bool) -> str:
        return f"b{1 if is_bold else 0}_i{1 if is_italic else 0}_u{1 if is_underline else 0}"

    def _build_keyword_style_types(self, run_styles: dict[str, Any]) -> dict[str, Any]:
        out: dict[str, Any] = {}
        for _, meta in run_styles.items():
            b = bool(meta.get("bold"))
            i = bool(meta.get("italic"))
            u = bool(meta.get("underline"))
            if not (b or i or u):
                continue
            key = self._style_type_name(b, i, u)
            if key not in out:
                out[key] = {"bold": b, "italic": i, "underline": u}
        return out

    @staticmethod
    def _infer_keyword_role(text: str, style_type: str, semantic_type: str, paragraph_text: str, start: int) -> str:
        if semantic_type == "content_bullet":
            # Consulting pattern: underlined lead phrase + colon.
            if style_type in {"b0_i0_u1", "b1_i0_u1"} and start <= 2:
                if ":" in paragraph_text[: min(len(paragraph_text), start + len(text) + 5)]:
                    return "project_title_prefix"
            if style_type in {"b1_i0_u0", "b1_i0_u1"}:
                return "highlight_keyword"
            if style_type in {"b0_i1_u0", "b0_i1_u1"}:
                return "context_emphasis"
        return "emphasis"


def cmd_extract(tool: DocxResumeTool, args: argparse.Namespace) -> int:
    data = tool.extract(Path(args.input))
    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(data, indent=2), encoding="utf-8")
    print(f"Wrote master JSON: {out}")
    print(f"Paragraphs: {len(data['content'])}")
    return 0


def cmd_render(tool: DocxResumeTool, args: argparse.Namespace) -> int:
    tool.render(Path(args.input_json), Path(args.output_docx))
    print(f"Wrote rendered DOCX: {args.output_docx}")
    return 0


def cmd_compare(tool: DocxResumeTool, args: argparse.Namespace) -> int:
    report = tool.compare(Path(args.original), Path(args.rendered))
    out = Path(args.output_report) if args.output_report else None
    if out:
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps(report, indent=2), encoding="utf-8")
        print(f"Wrote diff report: {out}")
    print(json.dumps({"ok": report["ok"], "diff_count": report["diff_count"]}, indent=2))
    return 0 if report["ok"] else 2


def cmd_roundtrip(tool: DocxResumeTool, args: argparse.Namespace) -> int:
    input_docx = Path(args.input)
    out_dir = Path(args.output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    json_path = out_dir / "master_resume.json"
    rendered_path = out_dir / "rendered_resume.docx"
    report_path = out_dir / "diff_report.json"

    data = tool.extract(input_docx)
    json_path.write_text(json.dumps(data, indent=2), encoding="utf-8")
    tool.render(json_path, rendered_path)
    report = tool.compare(input_docx, rendered_path)
    report_path.write_text(json.dumps(report, indent=2), encoding="utf-8")

    print(f"JSON: {json_path}")
    print(f"Rendered DOCX: {rendered_path}")
    print(f"Diff report: {report_path}")
    print(json.dumps({"ok": report["ok"], "diff_count": report["diff_count"]}, indent=2))
    return 0 if report["ok"] else 2


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="DOCX resume parser/renderer/diff tool")
    sub = p.add_subparsers(dest="cmd", required=True)

    p_extract = sub.add_parser("extract", help="Extract master JSON from DOCX")
    p_extract.add_argument("input", help="Input DOCX path")
    p_extract.add_argument("output", help="Output JSON path")

    p_render = sub.add_parser("render", help="Render DOCX from extracted JSON")
    p_render.add_argument("input_json", help="Input JSON path")
    p_render.add_argument("output_docx", help="Output DOCX path")

    p_compare = sub.add_parser("compare", help="Compare original and rendered DOCX")
    p_compare.add_argument("original", help="Original DOCX path")
    p_compare.add_argument("rendered", help="Rendered DOCX path")
    p_compare.add_argument("--output-report", help="Optional report JSON path")

    p_rt = sub.add_parser("roundtrip", help="Extract, render, compare in one pass")
    p_rt.add_argument("input", help="Input DOCX path")
    p_rt.add_argument("output_dir", help="Output directory")

    return p


def main(argv: list[str]) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    tool = DocxResumeTool()

    if args.cmd == "extract":
        return cmd_extract(tool, args)
    if args.cmd == "render":
        return cmd_render(tool, args)
    if args.cmd == "compare":
        return cmd_compare(tool, args)
    if args.cmd == "roundtrip":
        return cmd_roundtrip(tool, args)

    parser.print_help()
    return 1


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
