"""
Servidor MCP universal e enxuto para manipulação profissional de Word (.docx) e PDF (.pdf).

Compatível com:
- Google Antigravity
- Claude Code (Anthropic)
- OpenAI Codex CLI
- OpenCode (todos os provedores: OpenAI, Anthropic, Gemini, OpenRouter, Ollama/vLLM)
- Cursor / Windsurf / VS Code

Características de compatibilidade universal:
- Schemas JSON 100% planos (sem `anyOf`/`null` unions), aceitos por validadores estritos (OpenAI/Codex/Gemini).
- Retorno padronizado em `TextContent` (`str` JSON/Markdown) compatível com MCP 2024-11-05, 2025-03-26, 2025-06-18 e 2026+.
- Força UTF-8 nos streams do Windows e isola stdout de mensagens espúrias de bibliotecas externas.
- Suporta transportes `stdio` (padrão), `streamable-http` e `sse`, além do subcomando `install`.
"""

from __future__ import annotations

import argparse
import contextlib
import json
import re
import shutil
import sys
import tempfile
from pathlib import Path
from typing import Any, Literal

# Garante UTF-8 no Windows mesmo quando o cliente MCP não injeta PYTHONIOENCODING=utf-8
for _stream in (sys.stdin, sys.stdout, sys.stderr):
    with contextlib.suppress(Exception):
        _stream.reconfigure(encoding="utf-8")  # type: ignore[attr-defined]

import mistune
import pymupdf as fitz
from mcp.server.mcpserver import MCPServer
from mistune.plugins.footnotes import footnotes as md_footnotes
from mistune.plugins.formatting import strikethrough as md_strikethrough
from mistune.plugins.table import table as md_table
from mistune.plugins.task_lists import task_lists as md_task_lists
from pydantic import Field

with contextlib.redirect_stdout(sys.stderr):
    import pymupdf4llm

from conversion_engine import SUPPORTED_FORMATS, convert_document_format
from docx_mcp.document import DocxDocument
from docx_mcp.document.base import W14, W
from docx_mcp.document.markdown_export import _para_to_md, _table_to_md
from docx_mcp.markdown import MarkdownConverter
from guidelines_engine import (
    DEFAULT_ADVISORY,
    DEFAULT_CONFIG_PATH,
    analyze_document_guidelines,
    customize_guideline_entry,
    load_guidelines_config,
    reset_default_guidelines,
)
from latex_engine import (
    audit_latex,
    compile_latex_to_pdf,
    edit_latex_document,
    inspect_latex,
)

mcp = MCPServer(
    "docs-pdf-editor",
    title="Universal DOCX, PDF & LaTeX Editor MCP",
    version="2.3.0",
    instructions=(
        "Universal MCP server (17 consolidated tools) for reading, creating, reviewing, auditing, "
        "converting, and editing Word (.docx), PDF (.pdf), and LaTeX (.tex/.bib) documents, "
        "plus bidirectional format conversion (.docx, .tex, .pdf, .md, .html, .odt, .rtf, .epub, .rst, .txt) "
        "and a Document-Specific Guidelines & Frequency Checker Engine (`doc_guidelines_lint`). "
        "BEFORE deep prose edits, call `doc_guidelines_lint(path=..., action='analyze')` and remind "
        "the user that shipped rules in `guidelines_config.yaml` are customizable defaults."
    ),
)

# Padrões rápidos offline para PII (Brasil + Internacional), sem dependências pesadas de NER
PII_PATTERNS: dict[str, str] = {
    "cpf": r"\b\d{3}\.?\d{3}\.?\d{3}-?\d{2}\b",
    "cnpj": r"\b\d{2}\.?\d{3}\.?\d{3}/?\d{4}-?\d{2}\b",
    "email": r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b",
    "phone": r"(?:\+?\d{1,3}[\s-]?)?(?:\(?\d{2,3}\)?[\s-]?)?\d{4,5}[-\s]?\d{4}\b",
    "credit_card": r"\b(?:\d[ -]*?){13,16}\b",
    "ip": r"\b(?:\d{1,3}\.){3}\d{1,3}\b",
}


# ============================================================================
# Helpers Internos
# ============================================================================


def _json_out(data: Any) -> str:
    return json.dumps(data, ensure_ascii=False, indent=2)


def _resolve_path(path_str: str, must_exist: bool = True, expected_ext: str = "") -> Path:
    p = Path(path_str).expanduser().resolve()
    if expected_ext and p.suffix.lower() != expected_ext.lower():
        raise ValueError(f"Invalid extension for '{p.name}'. Expected '{expected_ext}'.")
    if must_exist and not p.exists():
        raise FileNotFoundError(f"File not found: {p}")
    return p


def _resolve_out(src: Path, output_path: str, ext: str) -> Path:
    if not output_path:
        return src
    out = Path(output_path).expanduser().resolve()
    if out.suffix.lower() != ext.lower():
        raise ValueError(f"Output path '{out.name}' must end with '{ext}'.")
    out.parent.mkdir(parents=True, exist_ok=True)
    return out


@contextlib.contextmanager
def _docx_session(path: str):
    src = _resolve_path(path, must_exist=True, expected_ext=".docx")
    doc = DocxDocument(str(src))
    doc.open()
    try:
        yield doc, src
    finally:
        doc.close()


def _resolve_para_id(doc: DocxDocument, para_id: str) -> str:
    """Aceita paraId hexadecimal ('00000001'), índice ('0', 'P0', '#0') ou 'first'/'last'."""
    raw = para_id.strip()
    root = doc._require("word/document.xml")
    body = root.find(f"{W}body")
    body_paras = list((body if body is not None else root).findall(f"{W}p"))

    if not raw or raw.lower() == "last":
        if not body_paras:
            raise ValueError("Document has no body paragraphs.")
        return body_paras[-1].get(f"{W14}paraId", "")
    if raw.lower() == "first":
        if not body_paras:
            raise ValueError("Document has no body paragraphs.")
        return body_paras[0].get(f"{W14}paraId", "")

    if doc._find_para(root, raw) is not None:
        return raw
    if doc._find_para(root, raw.upper()) is not None:
        return raw.upper()

    cleaned = raw.lstrip("pP#[").rstrip("]")
    if cleaned.isdigit():
        idx = int(cleaned)
        if 0 <= idx < len(body_paras):
            return body_paras[idx].get(f"{W14}paraId", "")

    raise ValueError(
        f"Paragraph '{para_id}' not found. Call docx_read_inspect(mode='annotated' or 'search') "
        "to inspect valid para_id values."
    )


def _save_pdf_safely(pdf_doc: fitz.Document, target_path: Path) -> None:
    target_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(
        delete=False, suffix=".pdf", dir=str(target_path.parent)
    ) as tmp:
        tmp_path = Path(tmp.name)
    try:
        pdf_doc.save(str(tmp_path), garbage=3, deflate=True)
        pdf_doc.close()
        shutil.move(str(tmp_path), str(target_path))
    finally:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)


# ============================================================================
# FERRAMENTAS CONSOLIDADAS — WORD (.docx) [7 Ferramentas]
# ============================================================================


@mcp.tool()
def docx_read_inspect(
    path: str,
    mode: Literal["overview", "annotated", "markdown", "search", "paragraph", "elements"] = "overview",
    query: str = "",
    regex: bool = False,
    para_id: str = "",
    element_type: Literal[
        "tables",
        "comments",
        "footnotes",
        "endnotes",
        "headers_footers",
        "images",
        "styles",
        "bookmarks",
        "content_controls",
        "tracked_changes",
        "equations",
        "hyperlinks",
        "template_fields",
    ] = "tables",
    max_chars: int = 60000,
) -> str:
    """
    Inspect and read .docx documents in multiple modes:
    - 'overview': metadata, statistics, heading tree (with para_id), and counts.
    - 'annotated': Markdown view WITH `[para_id]` on every paragraph and `[Table N]` on tables (use before editing!).
    - 'markdown': clean Markdown export.
    - 'search': search `query` (plain text or `regex=True`) across body, footnotes, and comments returning `paraId`.
    - 'paragraph': inspect full text, style, paragraph format, and runs of a specific `para_id`.
    - 'elements': list detailed `element_type` (tables, comments, footnotes, tracked_changes, equations, etc.).
    """
    with _docx_session(path) as (doc, _):
        if mode == "overview":
            return _json_out(
                {
                    "info": doc.get_info(),
                    "properties": doc.get_properties(),
                    "statistics": doc.get_statistics(),
                    "headings": doc.get_headings(),
                    "tables_count": len(doc.get_tables()),
                    "tracked_changes_count": len(doc.get_tracked_changes()),
                }
            )

        if mode == "markdown":
            tmp_md = doc.workdir / "_export.md"
            doc.export_markdown(str(tmp_md))
            txt = tmp_md.read_text(encoding="utf-8")
            return txt[:max_chars] + ("\n...[Truncated]" if len(txt) > max_chars else "")

        if mode == "annotated":
            root = doc._require("word/document.xml")
            body = root.find(f"{W}body")
            lines: list[str] = []
            tbl_idx = 0
            for child in (body if body is not None else root):
                if child.tag == f"{W}p":
                    pid = child.get(f"{W14}paraId", "")
                    md_line = _para_to_md(child).strip()
                    if not md_line:
                        md_line = doc._text(child).strip()
                    if md_line:
                        lines.append(f"[{pid}] {md_line}")
                elif child.tag == f"{W}tbl":
                    lines.append(f"\n### [Table {tbl_idx}]\n{_table_to_md(child)}\n")
                    tbl_idx += 1
            out = "\n".join(lines)
            return out[:max_chars] + ("\n...[Truncated]" if len(out) > max_chars else "")

        if mode == "search":
            if not query:
                raise ValueError("Provide `query` for mode='search'.")
            return _json_out({"query": query, "results": doc.search_text(query, regex=regex)})

        if mode == "paragraph":
            pid = _resolve_para_id(doc, para_id)
            return _json_out(
                {
                    "paragraph": doc.get_paragraph(pid),
                    "format": doc.get_paragraph_format(pid),
                    "runs": doc.get_runs(pid),
                }
            )

        if mode == "elements":
            dispatch = {
                "tables": doc.get_tables,
                "comments": doc.list_comment_threads,
                "footnotes": doc.get_footnotes,
                "endnotes": doc.get_endnotes,
                "headers_footers": doc.get_headers_footers,
                "images": doc.get_images,
                "styles": doc.get_styles,
                "bookmarks": doc.list_bookmarks,
                "content_controls": doc.get_content_controls,
                "tracked_changes": doc.get_tracked_changes,
                "equations": doc.get_equations,
                "hyperlinks": doc.list_hyperlinks,
                "template_fields": doc.list_template_fields,
            }
            if element_type not in dispatch:
                raise ValueError(f"Invalid element_type: {element_type}")
            return _json_out({"element_type": element_type, "items": dispatch[element_type]()})

        raise ValueError(f"Invalid mode: {mode}")


@mcp.tool()
def docx_create_convert(
    path: str,
    mode: Literal["from_markdown", "blank", "to_markdown", "to_pdf"] = "from_markdown",
    markdown: str = "",
    md_path: str = "",
    template_path: str = "",
    output_path: str = "",
    overwrite: bool = True,
) -> str:
    """
    Create rich .docx documents or convert between formats:
    - 'from_markdown': create `.docx` at `path` from `markdown` (full GFM: headings, tables, nested lists,
      code blocks, blockquotes, footnotes `[^1]`, smart typography) or `md_path`, with optional `template_path` (.dotx/.docx).
    - 'blank': create empty `.docx` (or from `template_path`) at `path`.
    - 'to_markdown': export `.docx` at `path` to a `.md` file (`output_path`).
    - 'to_pdf': convert `.docx` at `path` to PDF via LibreOffice headless (`output_path`).
    """
    if mode in ("from_markdown", "blank"):
        target = _resolve_path(path, must_exist=False, expected_ext=".docx")
        if target.exists() and not overwrite:
            raise FileExistsError(f"File already exists: {target}")
        target.parent.mkdir(parents=True, exist_ok=True)
        tpl = str(_resolve_path(template_path, must_exist=True)) if template_path else None

        doc = DocxDocument.create(str(target), template_path=tpl)
        try:
            if mode == "from_markdown":
                base_dir = target.parent
                if md_path:
                    md_file = _resolve_path(md_path, must_exist=True)
                    md_content = md_file.read_text(encoding="utf-8")
                    base_dir = md_file.parent
                else:
                    md_content = markdown
                MarkdownConverter.convert(doc, md_content, base_dir=base_dir)
                doc._ensure_deterministic_para_ids()
            saved = doc.save(str(target), backup=False)
            return _json_out({"status": "created", "mode": mode, **saved})
        finally:
            doc.close()

    with _docx_session(path) as (doc, src):
        if mode == "to_markdown":
            out_md = Path(output_path).expanduser().resolve() if output_path else src.with_suffix(".md")
            out_md.parent.mkdir(parents=True, exist_ok=True)
            return _json_out(doc.export_markdown(str(out_md)))

        if mode == "to_pdf":
            out_pdf = Path(output_path).expanduser().resolve() if output_path else src.with_suffix(".pdf")
            out_pdf.parent.mkdir(parents=True, exist_ok=True)
            return _json_out(
                convert_document_format(str(src), str(out_pdf), target_format="pdf", overwrite=overwrite)
            )

        raise ValueError(f"Invalid mode: {mode}")


@mcp.tool()
def docx_edit_content(
    path: str,
    action: Literal[
        "replace_all",
        "replace_in_paragraph",
        "insert_text",
        "delete_text",
        "insert_paragraph",
        "update_paragraph",
        "delete_paragraph",
        "format_text",
        "append_markdown",
    ],
    para_id: str = "",
    find: str = "",
    replace: str = "",
    replacements: dict[str, str] = Field(default_factory=dict),
    text: str = "",
    position: Literal["end", "start"] = "end",
    style: str = "",
    formatting: dict[str, Any] = Field(default_factory=dict),
    tracked: bool = False,
    author: str = "AI-Agent",
    ignore_case: bool = False,
    output_path: str = "",
    backup: bool = False,
) -> str:
    """
    Unified text, paragraph, and formatting editor for .docx (direct or native Word Track Changes):
    - 'replace_all': apply `replacements` ({old: new}) or `find`->`replace` across the whole document
      (body, tables, headers/footers) with `tracked=True` (Word revisions) or `tracked=False` (clean write).
    - 'replace_in_paragraph': replace `find` -> `replace` in `para_id` (`tracked` supported).
    - 'insert_text': insert `text` at `position` ('start'|'end') of `para_id` (`tracked` supported).
    - 'delete_text': delete `find` (or `text`) from `para_id` (`tracked` supported).
    - 'insert_paragraph': insert new paragraph with `text` and `style` after `para_id` (or at end).
    - 'update_paragraph': replace entire text/style of `para_id` (`tracked` supported).
    - 'delete_paragraph': remove paragraph `para_id`.
    - 'format_text': apply `formatting` ({bold, italic, underline, color}) to `find` in `para_id` (`tracked` supported).
    - 'append_markdown': convert `text` (GFM Markdown) and append elements to the end of the document.
    """
    with _docx_session(path) as (doc, src):
        dst = _resolve_out(src, output_path, ".docx")
        op_result: Any = {}

        if action == "replace_all":
            pairs = dict(replacements)
            if find:
                pairs[find] = replace
            if not pairs:
                raise ValueError("Provide `replacements` or `find`/`replace` for action='replace_all'.")

            counts: dict[str, int] = {k: 0 for k in pairs}
            for old_val, new_val in pairs.items():
                hits = doc.search_text(old_val, regex=False)
                for h in hits:
                    if h["source"] == "document" and h["paraId"]:
                        full_p = doc.get_paragraph(h["paraId"])["text"]
                        pos = full_p.lower().find(old_val.lower()) if ignore_case else full_p.find(old_val)
                        ctx_before = full_p[max(0, pos - 25) : pos] if pos > 0 else ""
                        ctx_after = (
                            full_p[pos + len(old_val) : pos + len(old_val) + 25]
                            if pos >= 0
                            else ""
                        )
                        with contextlib.suppress(Exception):
                            doc.replace_text(
                                h["paraId"],
                                find=old_val,
                                replace=new_val,
                                author=author,
                                context_before=ctx_before,
                                context_after=ctx_after,
                                ignore_case=ignore_case,
                                tracked=tracked,
                            )
                            counts[old_val] += 1
                for loc in ("header", "footer"):
                    with contextlib.suppress(Exception):
                        hf = doc.edit_header_footer(
                            loc, old_val, new_val, author=author, tracked=tracked
                        )
                        counts[old_val] += int(hf.get("changes", 0))
            op_result = {"replacements": counts, "total_paragraphs_updated": sum(counts.values())}

        elif action == "replace_in_paragraph":
            pid = _resolve_para_id(doc, para_id)
            op_result = doc.replace_text(
                pid,
                find=find,
                replace=replace,
                author=author,
                ignore_case=ignore_case,
                tracked=tracked,
            )

        elif action == "insert_text":
            pid = _resolve_para_id(doc, para_id)
            op_result = doc.insert_text(
                pid,
                text,
                position=position,
                author=author,
                ignore_case=ignore_case,
                tracked=tracked,
            )

        elif action == "delete_text":
            pid = _resolve_para_id(doc, para_id)
            op_result = doc.delete_text(
                pid,
                find or text,
                author=author,
                ignore_case=ignore_case,
                tracked=tracked,
            )

        elif action == "insert_paragraph":
            pid = _resolve_para_id(doc, para_id or "last")
            op_result = doc.insert_paragraph(pid, text, style=style or None)

        elif action == "update_paragraph":
            pid = _resolve_para_id(doc, para_id)
            op_result = doc.update_paragraph(
                pid, text=text or None, style=style or None, tracked=tracked, author=author
            )

        elif action == "delete_paragraph":
            pid = _resolve_para_id(doc, para_id)
            op_result = doc.delete_paragraph(pid)

        elif action == "format_text":
            pid = _resolve_para_id(doc, para_id)
            op_result = doc.set_formatting(
                pid,
                find or text,
                bold=bool(formatting.get("bold", False)),
                italic=bool(formatting.get("italic", False)),
                underline=formatting.get("underline"),
                color=formatting.get("color"),
                author=author,
                tracked=tracked,
            )

        elif action == "append_markdown":
            with tempfile.TemporaryDirectory() as tmpdir:
                part_path = Path(tmpdir) / "_append.docx"
                part_doc = DocxDocument.create(str(part_path))
                try:
                    MarkdownConverter.convert(part_doc, text, base_dir=src.parent)
                    part_doc.save(str(part_path), backup=False)
                finally:
                    part_doc.close()
                op_result = doc.merge_documents(str(part_path))

        else:
            raise ValueError(f"Invalid action: {action}")

        saved = doc.save(str(dst), backup=backup)
        return _json_out({"action": action, "tracked": tracked, "result": op_result, "save": saved})


@mcp.tool()
def docx_review_redline(
    path: str,
    action: Literal[
        "add_comment",
        "reply_comment",
        "resolve_comment",
        "delete_comment",
        "list_changes",
        "accept_changes",
        "reject_changes",
        "change_summary",
        "compare_docs",
        "clause_diff",
        "merge_reviews",
    ],
    para_id: str = "",
    comment_id: int = -1,
    text: str = "",
    author: str = "AI-Agent",
    filter_author: str = "",
    other_path: str = "",
    reviewer_paths: list[str] = Field(default_factory=list),
    output_path: str = "",
    backup: bool = False,
) -> str:
    """
    Editorial/legal review, margin comments, Track Changes management, and document diffing:
    - 'add_comment' / 'reply_comment' / 'resolve_comment' / 'delete_comment': Word comments & threads (`comment_id >= 0`).
    - 'list_changes': list pending tracked changes (<w:ins>/<w:del>) and comment threads.
    - 'accept_changes' / 'reject_changes': accept or reject revisions (optionally filtered by `filter_author`).
    - 'change_summary': generate numbered human-readable summary of all tracked insertions, deletions, and replacements.
    - 'compare_docs': diff `path` (base) vs `other_path` (revised), producing a redlined `.docx` + `.txt` change log.
    - 'clause_diff': clause-by-clause contract comparison against `other_path`.
    - 'merge_reviews': combine multiple reviewed copies (`reviewer_paths`) into one document.
    """
    if action == "compare_docs":
        base_p = _resolve_path(path, must_exist=True, expected_ext=".docx")
        rev_p = _resolve_path(other_path, must_exist=True, expected_ext=".docx")
        docx_out = str(_resolve_out(base_p, output_path, ".docx")) if output_path else ""
        return _json_out(DocxDocument.diff_to_text(str(base_p), str(rev_p), docx_output=docx_out))

    with _docx_session(path) as (doc, src):
        if action == "list_changes":
            return _json_out(
                {"changes": doc.get_tracked_changes(), "comments": doc.list_comment_threads()}
            )

        if action == "change_summary":
            target_txt = output_path or str(doc.workdir / "_changes.txt")
            res = doc.generate_change_summary(output_path=target_txt)
            summary_txt = Path(res["path"]).read_text(encoding="utf-8")
            out_dict: dict[str, Any] = {
                "change_count": res["change_count"],
                "summary_text": summary_txt,
            }
            if output_path:
                out_dict["output_path"] = res["path"]
            return _json_out(out_dict)

        if action == "clause_diff":
            rev_p = _resolve_path(other_path, must_exist=True, expected_ext=".docx")
            return _json_out(doc.compare_contracts(str(rev_p), output_path=output_path))

        dst = _resolve_out(src, output_path, ".docx")

        if action == "add_comment":
            pid = _resolve_para_id(doc, para_id)
            res = doc.add_comment(pid, text, author=author)
        elif action == "reply_comment":
            if comment_id < 0:
                raise ValueError("Provide `comment_id >= 0` for action='reply_comment'.")
            res = doc.reply_to_comment(comment_id, text, author=author)
        elif action == "resolve_comment":
            if comment_id < 0:
                raise ValueError("Provide `comment_id >= 0` for action='resolve_comment'.")
            res = doc.resolve_comment(comment_id)
        elif action == "delete_comment":
            if comment_id < 0:
                raise ValueError("Provide `comment_id >= 0` for action='delete_comment'.")
            res = doc.delete_comment(comment_id)
        elif action == "accept_changes":
            res = (
                doc.accept_changes(author=filter_author)
                if filter_author
                else doc.accept_all_changes()
            )
        elif action == "reject_changes":
            res = (
                doc.reject_changes(author=filter_author)
                if filter_author
                else doc.reject_all_changes()
            )
        elif action == "merge_reviews":
            if not reviewer_paths:
                raise ValueError("Provide `reviewer_paths` for action='merge_reviews'.")
            resolved_revs = [
                str(_resolve_path(p, must_exist=True, expected_ext=".docx"))
                for p in reviewer_paths
            ]
            res = doc.merge_review_rounds(resolved_revs)
        else:
            raise ValueError(f"Invalid action: {action}")

        saved = doc.save(str(dst), backup=backup)
        return _json_out({"action": action, "result": res, "save": saved})


@mcp.tool()
def docx_tables_forms(
    path: str,
    action: Literal[
        "add_table",
        "csv_to_table",
        "table_to_csv",
        "set_cell",
        "add_row",
        "delete_row",
        "add_column",
        "delete_column",
        "merge_cells",
        "sort_table",
        "style_table",
        "fill_template",
        "set_content_control",
        "insert_textbox",
    ],
    table_index: int = 0,
    para_id: str = "",
    row: int = 0,
    col: int = 0,
    end_row: int = 0,
    end_col: int = 0,
    value: str = "",
    rows_data: list[list[str]] = Field(default_factory=list),
    template_data: dict[str, Any] = Field(default_factory=dict),
    tag: str = "",
    tracked: bool = False,
    author: str = "AI-Agent",
    output_path: str = "",
    backup: bool = False,
) -> str:
    """
    Tables, `{{placeholder}}` templates, Content Controls (<w:sdt>), and floating textboxes:
    - 'add_table': insert table after `para_id` (or at end) populated with `rows_data`.
    - 'csv_to_table' / 'table_to_csv': convert between CSV (`value`) and Word table.
    - 'set_cell' / 'add_row' / 'delete_row' / 'add_column' / 'delete_column' / 'merge_cells' / 'sort_table' / 'style_table'.
    - 'fill_template': populate `{{key}}` placeholders from `template_data` (even when split across XML runs).
    - 'set_content_control': set `value` on an `<w:sdt>` form control by `tag`.
    - 'insert_textbox': insert floating textbox containing `value` after `para_id`.
    """
    with _docx_session(path) as (doc, src):
        if action == "table_to_csv":
            return _json_out(doc.table_to_csv(table_index))

        dst = _resolve_out(src, output_path, ".docx")

        if action == "add_table":
            pid = _resolve_para_id(doc, para_id or "last")
            matrix = rows_data or [[""]]
            n_rows = len(matrix)
            n_cols = max(len(r) for r in matrix)
            res = doc.add_table(pid, n_rows, n_cols, author=author)
            t_idx = len(doc.get_tables()) - 1
            for r_i, r_vals in enumerate(matrix):
                for c_i, cell_val in enumerate(r_vals):
                    if cell_val:
                        doc.modify_cell(t_idx, r_i, c_i, str(cell_val), author=author, tracked=False)

        elif action == "csv_to_table":
            pid = _resolve_para_id(doc, para_id or "last")
            res = doc.csv_to_table(pid, value, header_row=True)

        elif action == "set_cell":
            res = doc.modify_cell(table_index, row, col, value, author=author, tracked=tracked)

        elif action == "add_row":
            cells = rows_data[0] if rows_data else ([value] if value else None)
            res = doc.add_table_row(
                table_index, row_idx=row if row > 0 else None, cells=cells, author=author
            )

        elif action == "delete_row":
            res = doc.delete_table_row(table_index, row, author=author, tracked=tracked)

        elif action == "add_column":
            res = doc.add_column_to_table(table_index, header_text=value)

        elif action == "delete_column":
            res = doc.delete_column_from_table(table_index, col)

        elif action == "merge_cells":
            res = doc.merge_cells(table_index, row, col, end_row, end_col)

        elif action == "sort_table":
            res = doc.sort_table(table_index, col, ascending=(value.lower() != "desc"))

        elif action == "style_table":
            res = doc.set_table_style(table_index, value or "TableGrid")

        elif action == "fill_template":
            if not template_data:
                raise ValueError("Provide `template_data` (e.g. {'CLIENT': 'Acme'}) for fill_template.")
            res = doc.fill_template(template_data)

        elif action == "set_content_control":
            res = doc.set_content_control_value(tag, value)

        elif action == "insert_textbox":
            pid = _resolve_para_id(doc, para_id or "last")
            res = doc.insert_text_box(pid, value)

        else:
            raise ValueError(f"Invalid action: {action}")

        saved = doc.save(str(dst), backup=backup)
        return _json_out({"action": action, "result": res, "save": saved})


@mcp.tool()
def docx_structure_elements(
    path: str,
    action: Literal[
        "add_footnote",
        "add_endnote",
        "add_toc",
        "update_toc",
        "add_equation",
        "add_hyperlink",
        "add_bookmark",
        "add_cross_ref",
        "insert_image",
        "insert_chart",
        "edit_header_footer",
        "page_setup",
        "add_break",
        "merge_docs",
        "split_doc",
    ],
    para_id: str = "",
    target_para_id: str = "",
    text: str = "",
    value: str = "",
    options: dict[str, Any] = Field(default_factory=dict),
    tracked: bool = False,
    author: str = "AI-Agent",
    output_path: str = "",
    backup: bool = False,
) -> str:
    """
    Academic & structural elements, equations, images, charts, headers/footers, page setup, and merge/split:
    - 'add_footnote' / 'add_endnote': attach note to `para_id` with `text` (optional URL in `value`).
    - 'add_toc' / 'update_toc': insert or refresh Table of Contents (`text` = title).
    - 'add_equation': convert LaTeX in `value` (e.g. `\\frac{a}{b}`) into native Word OMML math in `para_id`.
    - 'add_hyperlink' / 'add_bookmark' / 'add_cross_ref': links (`value`=URL), anchors, and cross-references.
    - 'insert_image': insert image (`value` = image path) after `para_id` (`options={'width_cm': 12, 'height_cm': 8}`).
    - 'insert_chart': insert chart (`options={'kind': 'bar'|'line'|'pie', 'title': ..., 'series': [...], 'categories': [...]}`).
    - 'edit_header_footer': replace `text` with `value` in `options={'location': 'header'|'footer'}`.
    - 'page_setup': set margins/orientation/size via `options={'orientation': 'landscape'|'portrait', 'width_mm': 215.9, ...}`.
    - 'add_break': insert break after `para_id` (`options={'break_type': 'page'|'nextPage'|'continuous'}`).
    - 'merge_docs': append `.docx` files listed in `options={'merge_paths': [...]}` (or `value`).
    - 'split_doc': split `.docx` by heading level (`options={'output_dir': ..., 'at_heading_level': 1}`).
    """
    opts = options
    with _docx_session(path) as (doc, src):
        if action == "split_doc":
            out_dir = opts.get("output_dir") or output_path or str(src.parent / f"{src.stem}_parts")
            lvl = int(opts.get("at_heading_level", 1))
            return _json_out(doc.split_document(output_dir=str(out_dir), at_heading_level=lvl))

        dst = _resolve_out(src, output_path, ".docx")

        if action == "add_footnote":
            pid = _resolve_para_id(doc, para_id)
            res = doc.add_footnote(pid, text, url=value)

        elif action == "add_endnote":
            pid = _resolve_para_id(doc, para_id)
            res = doc.add_endnote(pid, text)

        elif action == "add_toc":
            res = doc.generate_toc(
                max_level=int(opts.get("max_level", 3)),
                title=text or "Table of Contents",
            )

        elif action == "update_toc":
            res = doc.update_toc()

        elif action == "add_equation":
            pid = _resolve_para_id(doc, para_id or "last")
            res = doc.add_equation(pid, value or text)

        elif action == "add_hyperlink":
            pid = _resolve_para_id(doc, para_id)
            res = doc.add_hyperlink(pid, text, value)

        elif action == "add_bookmark":
            pid = _resolve_para_id(doc, para_id)
            res = doc.add_bookmark(pid, value or text)

        elif action == "add_cross_ref":
            src_pid = _resolve_para_id(doc, para_id)
            tgt_pid = _resolve_para_id(doc, target_para_id)
            res = doc.add_cross_reference(src_pid, tgt_pid, text)

        elif action == "insert_image":
            pid = _resolve_para_id(doc, para_id or "last")
            img_p = _resolve_path(value, must_exist=True)
            w_cm = float(opts.get("width_cm", 12.0))
            h_cm = float(opts.get("height_cm", 8.0))
            res = doc.insert_image(
                pid,
                str(img_p),
                width_emu=int(w_cm * 360000),
                height_emu=int(h_cm * 360000),
            )

        elif action == "insert_chart":
            pid = _resolve_para_id(doc, para_id or "last")
            kind = str(opts.get("kind", "bar")).lower()
            c_title = str(opts.get("title", text or "Chart"))
            series = opts.get("series", [])
            categories = opts.get("categories", [])
            if kind == "pie":
                res = doc.insert_pie_chart(pid, c_title, series, categories)
            elif kind == "line":
                res = doc.insert_line_chart(pid, c_title, series, categories)
            else:
                res = doc.insert_bar_chart(pid, c_title, series, categories)

        elif action == "edit_header_footer":
            loc = str(opts.get("location", "header"))
            res = doc.edit_header_footer(loc, text, value, author=author, tracked=tracked)

        elif action == "page_setup":
            res = {}
            if "orientation" in opts:
                res["orientation"] = doc.set_page_orientation(str(opts["orientation"]))
            if any(k in opts for k in ("top_mm", "bottom_mm", "left_mm", "right_mm")):
                res["margins"] = doc.set_page_margins(
                    top_mm=opts.get("top_mm"),
                    bottom_mm=opts.get("bottom_mm"),
                    left_mm=opts.get("left_mm"),
                    right_mm=opts.get("right_mm"),
                )
            if "width_mm" in opts and "height_mm" in opts:
                res["size"] = doc.set_page_size(float(opts["width_mm"]), float(opts["height_mm"]))

        elif action == "add_break":
            pid = _resolve_para_id(doc, para_id or "last")
            b_type = str(opts.get("break_type", "page"))
            res = doc.add_page_break(pid) if b_type == "page" else doc.add_section_break(pid, b_type)

        elif action == "merge_docs":
            paths_to_merge = opts.get("merge_paths") or ([value] if value else [])
            if not paths_to_merge:
                raise ValueError("Provide `options={'merge_paths': [...]}` or `value` for merge_docs.")
            merged = []
            for mp in paths_to_merge:
                p_resolved = _resolve_path(mp, must_exist=True, expected_ext=".docx")
                merged.append(doc.merge_documents(str(p_resolved)))
            res = {"merged": merged}

        else:
            raise ValueError(f"Invalid action: {action}")

        saved = doc.save(str(dst), backup=backup)
        return _json_out({"action": action, "result": res, "save": saved})


@mcp.tool()
def docx_audit_security(
    path: str,
    action: Literal[
        "audit",
        "redact",
        "add_watermark",
        "remove_watermark",
        "sanitize_metadata",
        "set_properties",
        "protect",
        "bates_number",
    ] = "audit",
    text_or_pattern: str = "",
    use_regex: bool = False,
    pii_types: list[str] = Field(default_factory=list),
    options: dict[str, Any] = Field(default_factory=dict),
    output_path: str = "",
    backup: bool = False,
) -> str:
    """
    OOXML structural & accessibility audit, permanent XML redaction, watermarks, metadata scrubbing, and protection:
    - 'audit': validate OOXML integrity (paraIds, footnotes, bookmarks, relationships, images, headings) + accessibility.
    - 'redact': permanently delete text from XML replacing spans with solid-black DrawingML rectangles by text/regex
      (`text_or_pattern`, `use_regex=True`) or `pii_types` (['cpf','cnpj','email','phone','credit_card','ip']).
    - 'add_watermark' / 'remove_watermark': add (`text_or_pattern`) or strip VML watermarks in headers.
    - 'sanitize_metadata': strip hidden metadata, revision authors, and private properties.
    - 'set_properties': update `options={'title': ..., 'creator': ..., 'subject': ..., 'description': ...}`.
    - 'protect': enforce SHA-512 protection (`options={'mode': 'trackedChanges'|'readOnly'|'comments'|'none', 'password': ...}`).
    - 'bates_number': stamp legal Bates numbering (`text_or_pattern` = prefix, e.g. 'DOC-').
    """
    opts = options
    with _docx_session(path) as (doc, src):
        if action == "audit":
            return _json_out(
                {
                    "structural_audit": doc.audit(),
                    "accessibility": doc.check_accessibility(),
                    "endnotes_validation": doc.validate_endnotes(),
                }
            )

        dst = _resolve_out(src, output_path, ".docx")

        if action == "sanitize_metadata":
            return _json_out(
                doc.sanitize_metadata(
                    str(dst),
                    level=int(opts.get("level", 2)),
                    redact_authors_as=str(opts.get("redact_authors_as", "REDACTED")),
                )
            )

        if action == "redact":
            total_redacted = 0
            logs = []
            if text_or_pattern:
                r = (
                    doc.redact_text(pattern=text_or_pattern, reason=str(opts.get("reason", "")))
                    if use_regex
                    else doc.redact_text(exact_text=text_or_pattern, reason=str(opts.get("reason", "")))
                )
                total_redacted += r.get("redacted_count", 0)
                logs.extend(r.get("log", []))
            for p_type in pii_types:
                pat = PII_PATTERNS.get(p_type.lower())
                if not pat:
                    raise ValueError(f"Unknown pii_type: {p_type}. Valid: {list(PII_PATTERNS)}")
                r = doc.redact_text(pattern=pat, reason=f"PII:{p_type}")
                total_redacted += r.get("redacted_count", 0)
                logs.extend(r.get("log", []))
            res = {"redacted_count": total_redacted, "log": logs}

        elif action == "add_watermark":
            res = doc.insert_watermark(
                text_or_pattern or "CONFIDENTIAL",
                diagonal=bool(opts.get("diagonal", True)),
            )

        elif action == "remove_watermark":
            res = doc.remove_watermark()

        elif action == "set_properties":
            res = doc.set_properties(
                title=opts.get("title"),
                creator=opts.get("creator"),
                subject=opts.get("subject"),
                description=opts.get("description"),
            )

        elif action == "protect":
            mode = str(opts.get("mode", text_or_pattern or "trackedChanges"))
            res = doc.set_document_protection(mode, password=opts.get("password"))

        elif action == "bates_number":
            res = doc.bates_number(
                prefix=text_or_pattern or "DOC-",
                start=int(opts.get("start", 1)),
                digits=int(opts.get("digits", 6)),
            )

        else:
            raise ValueError(f"Invalid action: {action}")

        saved = doc.save(str(dst), backup=backup)
        return _json_out({"action": action, "result": res, "save": saved})


# ============================================================================
# FERRAMENTAS CONSOLIDADAS — PDF (.pdf) [6 Ferramentas]
# ============================================================================


@mcp.tool()
def pdf_read_inspect(
    path: str,
    mode: Literal["inspect", "markdown", "text", "search"] = "inspect",
    query: str = "",
    start_page: int = 1,
    end_page: int = 0,
    max_chars: int = 60000,
) -> str:
    """
    Inspect and extract content from PDF files (`end_page=0` reads until the last page):
    - 'inspect': metadata, page dimensions, image counts, and interactive AcroForm fields.
    - 'markdown': structured layout extraction (headings, tables, lists) in Markdown via pymupdf4llm.
    - 'text': plain text extraction for pages `start_page`..`end_page` (1-indexed).
    - 'search': locate occurrences of `query` returning page numbers and exact `bbox` coordinates.
    """
    file_path = _resolve_path(path, must_exist=True, expected_ext=".pdf")

    if mode == "markdown":
        with fitz.open(str(file_path)) as doc:
            total = doc.page_count
        s_idx = max(1, start_page) - 1
        e_idx = min(total, end_page if end_page > 0 else total)
        pages_zero = list(range(s_idx, e_idx))
        with contextlib.redirect_stdout(sys.stderr):
            md_text = pymupdf4llm.to_markdown(str(file_path), pages=pages_zero)
        return md_text[:max_chars] + ("\n...[Truncated]" if len(md_text) > max_chars else "")

    with fitz.open(str(file_path)) as doc:
        if mode == "inspect":
            pages_info = []
            fields = []
            for idx, page in enumerate(doc):
                for w in page.widgets() or []:
                    fields.append(
                        {
                            "page": idx + 1,
                            "field_name": w.field_name,
                            "field_type": w.field_type_string,
                            "field_value": w.field_value,
                        }
                    )
                pages_info.append(
                    {
                        "page": idx + 1,
                        "width_pt": round(page.rect.width, 2),
                        "height_pt": round(page.rect.height, 2),
                        "rotation": page.rotation,
                        "images_count": len(page.get_images()),
                        "text_chars": len(page.get_text("text").strip()),
                    }
                )
            return _json_out(
                {
                    "path": str(file_path),
                    "page_count": doc.page_count,
                    "is_encrypted": doc.is_encrypted,
                    "metadata": doc.metadata,
                    "pages": pages_info,
                    "form_fields": fields,
                }
            )

        if mode == "text":
            total = doc.page_count
            s_idx = max(1, start_page) - 1
            e_idx = min(total, end_page if end_page > 0 else total)
            chunks = [
                f"--- [Page {i + 1}/{total}] ---\n{doc[i].get_text('text').strip()}"
                for i in range(s_idx, e_idx)
            ]
            out = "\n\n".join(chunks)
            return out[:max_chars] + ("\n...[Truncated]" if len(out) > max_chars else "")

        if mode == "search":
            if not query:
                raise ValueError("Provide `query` for mode='search'.")
            matches = []
            for idx, page in enumerate(doc):
                for r in page.search_for(query):
                    matches.append(
                        {
                            "page": idx + 1,
                            "bbox": [round(r.x0, 2), round(r.y0, 2), round(r.x1, 2), round(r.y1, 2)],
                        }
                    )
            return _json_out({"query": query, "total_matches": len(matches), "matches": matches})

        raise ValueError(f"Invalid mode: {mode}")


@mcp.tool()
def pdf_create(
    path: str,
    markdown_content: str = "",
    html_content: str = "",
    page_size: str = "A4",
    margin_pt: float = 54.0,
    overwrite: bool = True,
) -> str:
    """
    Create a new automatically paginated PDF from Markdown (`markdown_content`) or HTML/CSS (`html_content`).
    """
    target = _resolve_path(path, must_exist=False, expected_ext=".pdf")
    if target.exists() and not overwrite:
        raise FileExistsError(f"File already exists: {target}")

    if markdown_content and not html_content:
        md_parser = mistune.create_markdown(
            plugins=[md_table, md_strikethrough, md_footnotes, md_task_lists]
        )
        body_html = md_parser(markdown_content)
        html_content = (
            "<html><head><style>"
            "body { font-family: sans-serif; font-size: 11pt; line-height: 1.45; }"
            "table { border-collapse: collapse; width: 100%; margin: 10pt 0; }"
            "th, td { border: 0.5pt solid #666; padding: 5pt; text-align: left; }"
            "pre, code { font-family: monospace; background-color: #f4f4f4; }"
            "</style></head><body>"
            f"{body_html}</body></html>"
        )

    if not html_content:
        raise ValueError("Provide `markdown_content` or `html_content`.")

    mediabox = fitz.paper_rect(page_size)
    where = mediabox + (margin_pt, margin_pt, -margin_pt, -margin_pt)
    story = fitz.Story(html=html_content)
    target.parent.mkdir(parents=True, exist_ok=True)

    writer = fitz.DocumentWriter(str(target))
    more = True
    pages_written = 0
    while more:
        device = writer.begin_page(mediabox)
        more, _ = story.place(where)
        story.draw(device)
        writer.end_page()
        pages_written += 1
    writer.close()

    return _json_out({"status": "created", "path": str(target), "pages": pages_written})


@mcp.tool()
def pdf_redact_replace(
    path: str,
    search_text: str = "",
    regex_pattern: str = "",
    replacement_text: str = "",
    pii_types: list[str] = Field(default_factory=list),
    pages: list[int] = Field(default_factory=list),
    fontsize: float = 11.0,
    fill_color_rgb: list[float] = Field(default_factory=list),
    text_color_rgb: list[float] = Field(default_factory=list),
    output_path: str = "",
) -> str:
    """
    Replace text or permanently redact sensitive text from the internal PDF text layer:
    - Match by `search_text`, `regex_pattern`, or `pii_types` (['cpf','cnpj','email','phone','credit_card','ip']).
    - Clean text replacement on white background: `fill_color_rgb=[1,1,1]` (default) and `replacement_text='New'`.
    - Confidential black-bar redaction: `fill_color_rgb=[0,0,0]` and `replacement_text=''`.
    """
    src = _resolve_path(path, must_exist=True, expected_ext=".pdf")
    dst = _resolve_out(src, output_path, ".pdf")
    fill = tuple(fill_color_rgb) if len(fill_color_rgb) == 3 else (1.0, 1.0, 1.0)
    t_color = tuple(text_color_rgb) if len(text_color_rgb) == 3 else (0.0, 0.0, 0.0)

    patterns: list[re.Pattern] = []
    if regex_pattern:
        patterns.append(re.compile(regex_pattern))
    for pt in pii_types:
        if pt.lower() not in PII_PATTERNS:
            raise ValueError(f"Invalid pii_type: {pt}. Valid: {list(PII_PATTERNS)}")
        patterns.append(re.compile(PII_PATTERNS[pt.lower()]))

    doc = fitz.open(str(src))
    target_pages = {p - 1 for p in pages} if pages else set(range(doc.page_count))
    modified = 0

    for idx in sorted(target_pages):
        if not (0 <= idx < doc.page_count):
            continue
        page = doc[idx]
        rects: list[fitz.Rect] = []
        if search_text:
            rects.extend(page.search_for(search_text))
        if patterns:
            page_txt = page.get_text("text")
            matched_strings = {m.group(0) for pat in patterns for m in pat.finditer(page_txt)}
            for s in matched_strings:
                rects.extend(page.search_for(s))

        if not rects:
            continue
        for r in rects:
            page.add_redact_annot(
                r,
                text=replacement_text,
                fontname="helv",
                fontsize=fontsize,
                fill=fill,
                text_color=t_color,
            )
            modified += 1
        page.apply_redactions()

    _save_pdf_safely(doc, dst)
    return _json_out({"status": "updated", "matches_modified": modified, "output_path": str(dst)})


@mcp.tool()
def pdf_annotate_stamp(
    path: str,
    action: Literal["highlight", "underline", "strikeout", "stamp_text", "watermark"] = "highlight",
    text: str = "",
    comment: str = "",
    x: float = 72.0,
    y: float = 72.0,
    fontsize: float = 12.0,
    rotate: int = 0,
    color_rgb: list[float] = Field(default_factory=list),
    pages: list[int] = Field(default_factory=list),
    output_path: str = "",
) -> str:
    """
    Annotate text spans or stamp text/watermarks onto PDF pages:
    - 'highlight' | 'underline' | 'strikeout': mark occurrences of `text` (with optional `comment`).
    - 'stamp_text' | 'watermark': write `text` at `(x, y)` points (A4 = 595x842 pt).
    """
    src = _resolve_path(path, must_exist=True, expected_ext=".pdf")
    dst = _resolve_out(src, output_path, ".pdf")
    doc = fitz.open(str(src))
    target_pages = [p - 1 for p in pages] if pages else list(range(doc.page_count))
    count = 0

    if action in ("stamp_text", "watermark"):
        default_color = (0.75, 0.75, 0.75) if action == "watermark" else (0.0, 0.0, 0.0)
        color = tuple(color_rgb) if len(color_rgb) == 3 else default_color
        fsize = fontsize if action == "stamp_text" else max(fontsize, 36.0)
        pos_x = x if action == "stamp_text" else 140.0
        pos_y = y if action == "stamp_text" else 420.0

        for idx in target_pages:
            if 0 <= idx < doc.page_count:
                doc[idx].insert_text(
                    fitz.Point(pos_x, pos_y),
                    text,
                    fontsize=fsize,
                    fontname="helv",
                    color=color,
                    rotate=rotate,
                    overlay=True,
                )
                count += 1
    else:
        for idx in target_pages:
            if not (0 <= idx < doc.page_count):
                continue
            page = doc[idx]
            for r in page.search_for(text):
                if action == "highlight":
                    annot = page.add_highlight_annot(r)
                elif action == "underline":
                    annot = page.add_underline_annot(r)
                elif action == "strikeout":
                    annot = page.add_strikeout_annot(r)
                else:
                    doc.close()
                    raise ValueError(f"Invalid action: {action}")
                if comment:
                    annot.set_info(content=comment, title="AI-Agent")
                    annot.update()
                count += 1

    _save_pdf_safely(doc, dst)
    return _json_out(
        {"status": "updated", "action": action, "items_applied": count, "output_path": str(dst)}
    )


@mcp.tool()
def pdf_pages(
    path: str,
    action: Literal["extract", "delete", "rotate", "merge", "split"],
    pages: list[int] = Field(default_factory=list),
    rotate_degrees: int = 90,
    merge_paths: list[str] = Field(default_factory=list),
    output_path: str = "",
) -> str:
    """
    Page-level PDF operations (`pages` is 1-indexed):
    - 'extract': keep/reorder only `pages`.
    - 'delete': delete `pages`.
    - 'rotate': rotate `pages` (or all pages if empty) by `rotate_degrees` (90, 180, 270).
    - 'merge': append PDFs in `merge_paths` to `path`.
    - 'split': export individual page PDFs into directory `output_path`.
    """
    src = _resolve_path(path, must_exist=True, expected_ext=".pdf")
    doc = fitz.open(str(src))

    if action == "split":
        out_dir = (
            Path(output_path).expanduser().resolve()
            if output_path
            else src.parent / f"{src.stem}_pages"
        )
        out_dir.mkdir(parents=True, exist_ok=True)
        targets = [p - 1 for p in pages] if pages else list(range(doc.page_count))
        created_files = []
        for idx in targets:
            if 0 <= idx < doc.page_count:
                single = fitz.open()
                single.insert_pdf(doc, from_page=idx, to_page=idx)
                f_out = out_dir / f"{src.stem}_p{idx + 1}.pdf"
                single.save(str(f_out), garbage=3, deflate=True)
                single.close()
                created_files.append(str(f_out))
        doc.close()
        return _json_out({"status": "split", "files": created_files})

    dst = _resolve_out(src, output_path, ".pdf")

    if action == "extract":
        if not pages:
            doc.close()
            raise ValueError("Provide `pages` (1-indexed) for extract.")
        doc.select([p - 1 for p in pages if 1 <= p <= doc.page_count])
    elif action == "delete":
        if not pages:
            doc.close()
            raise ValueError("Provide `pages` (1-indexed) for delete.")
        for p in sorted({p - 1 for p in pages if 1 <= p <= doc.page_count}, reverse=True):
            doc.delete_page(p)
    elif action == "rotate":
        targets = [p - 1 for p in pages] if pages else list(range(doc.page_count))
        for p in targets:
            if 0 <= p < doc.page_count:
                doc[p].set_rotation((doc[p].rotation + rotate_degrees) % 360)
    elif action == "merge":
        if not merge_paths:
            doc.close()
            raise ValueError("Provide `merge_paths` for merge.")
        for extra in merge_paths:
            extra_p = _resolve_path(extra, must_exist=True, expected_ext=".pdf")
            with fitz.open(str(extra_p)) as other:
                doc.insert_pdf(other)
    else:
        doc.close()
        raise ValueError(f"Invalid action: {action}")

    final_pages = doc.page_count
    _save_pdf_safely(doc, dst)
    return _json_out(
        {
            "status": "updated",
            "action": action,
            "final_page_count": final_pages,
            "output_path": str(dst),
        }
    )


@mcp.tool()
def pdf_forms(
    path: str,
    action: Literal["list", "fill"] = "list",
    fields: dict[str, Any] = Field(default_factory=dict),
    output_path: str = "",
) -> str:
    """
    List (`action='list'`) or fill (`action='fill'`) interactive AcroForm / widget fields in PDFs.
    """
    src = _resolve_path(path, must_exist=True, expected_ext=".pdf")
    if action == "list":
        with fitz.open(str(src)) as doc:
            items = [
                {
                    "page": idx + 1,
                    "field_name": w.field_name,
                    "field_type": w.field_type_string,
                    "field_value": w.field_value,
                }
                for idx, page in enumerate(doc)
                for w in (page.widgets() or [])
            ]
        return _json_out({"path": str(src), "total_fields": len(items), "fields": items})

    if not fields:
        raise ValueError("Provide `fields` ({field_name: value}) for action='fill'.")

    dst = _resolve_out(src, output_path, ".pdf")
    doc = fitz.open(str(src))
    updated = []
    for page in doc:
        for w in page.widgets() or []:
            if w.field_name in fields:
                w.field_value = fields[w.field_name]
                w.update()
                updated.append(w.field_name)

    _save_pdf_safely(doc, dst)
    return _json_out(
        {
            "status": "updated",
            "updated_fields": updated,
            "missing_fields": [k for k in fields if k not in updated],
            "output_path": str(dst),
        }
    )


# ============================================================================
# CAMADA DE GUIDELINES & FREQUENCY CHECKER [1 Ferramenta Consolidada + Prompt]
# ============================================================================


@mcp.tool()
def doc_guidelines_lint(
    action: Literal[
        "analyze",
        "frequency_only",
        "get_config",
        "customize_rule",
        "reset_defaults",
    ] = "analyze",
    path: str = "",
    raw_text: str = "",
    doc_type: str = "auto",
    config_path: str = "",
    rule_key_path: str = "",
    rule_value_json: str = "",
    delete_rule: bool = False,
) -> str:
    """
    Document-Specific Guidelines Engine & Statistical Word/Phrase Frequency Checker.
    NOTE: Shipped rules in `guidelines_config.yaml` are DEFAULTS ONLY — users are strongly
    encouraged to edit, override, or delete rules to match their personal writing style.

    Actions:
    - 'analyze': Run BEFORE deep edits on `path` (.docx, .pdf, .md, .txt) or `raw_text`. Auto-detects
      `doc_type` ('technical_report', 'scientific_paper', 'book_chapter', 'user_manual', 'screenplay',
      or custom profile via `doc_type='auto'`), checks word/phrase frequencies (Regex + NLTK n-grams +
      optional Vale CLI), validates document-type consistency rules, and returns `llm_prompt_injection`.
    - 'frequency_only': Run statistical word/phrase frequency & repeated n-gram analysis only.
    - 'get_config': View active guidelines configuration (`guidelines_config.yaml` + project overrides).
    - 'customize_rule': Modify, add, or delete (`delete_rule=True`) any rule using dot-notation
      `rule_key_path` (e.g. 'global_frequency.watched_terms.we.max_per_1000_words') and JSON-encoded
      `rule_value_json` (e.g. '8.0', 'false', '["term1","term2"]').
    - 'reset_defaults': Restore `guidelines_config.yaml` to factory default settings.
    """
    if action == "get_config":
        doc_p = Path(path).expanduser().resolve() if path else None
        cfg, loaded_paths = load_guidelines_config(
            custom_config_path=config_path, document_path=doc_p
        )
        return _json_out(
            {
                "advisory_message": cfg.get("advisory_message", DEFAULT_ADVISORY),
                "default_config_file": str(DEFAULT_CONFIG_PATH),
                "active_config_paths": loaded_paths,
                "available_doc_types": list((cfg.get("document_types") or {}).keys()),
                "config": cfg,
            }
        )

    if action == "customize_rule":
        parsed_val: Any = None
        if not delete_rule:
            try:
                parsed_val = json.loads(rule_value_json) if rule_value_json else ""
            except json.JSONDecodeError:
                parsed_val = rule_value_json
        res = customize_guideline_entry(
            key_path=rule_key_path,
            new_value=parsed_val,
            delete=delete_rule,
            target_config_path=config_path,
        )
        return _json_out(res)

    if action == "reset_defaults":
        return _json_out(reset_default_guidelines())

    if not path and not raw_text:
        raise ValueError("Provide `path` (file) or `raw_text` for action='analyze' / 'frequency_only'.")

    report = analyze_document_guidelines(
        path=path,
        raw_text=raw_text,
        doc_type=doc_type,
        custom_config_path=config_path,
        frequency_only=(action == "frequency_only"),
    )
    return _json_out(report)


@mcp.prompt()
def prepare_edit_guidelines(path: str, doc_type: str = "auto") -> str:
    """
    Run frequency analysis and document-specific guideline checks on `path`, returning a
    ready-to-use prompt context block for the LLM prior to editing.
    """
    report = analyze_document_guidelines(path=path, doc_type=doc_type)
    return str(report["llm_prompt_injection"])


# ============================================================================
# FERRAMENTAS CONSOLIDADAS — LATEX (.tex / .bib) & CONVERSÃO DE FORMATOS [3 Ferramentas]
# ============================================================================


@mcp.tool()
def latex_read_inspect(
    path: str,
    mode: Literal["overview", "sections", "read_section", "prose", "search", "elements"] = "overview",
    query: str = "",
    regex: bool = False,
    section_selector: str = "",
    element_type: Literal["citations", "labels_refs", "tables", "figures", "equations"] = "citations",
    max_chars: int = 60000,
) -> str:
    """
    Inspect and read LaTeX (`.tex`) and BibTeX documents:
    - 'overview': documentclass (e.g. IEEEtran, article), loaded packages, stripped-LaTeX abstract word count,
      keywords, section tree with line ranges, equation/table/figure counts, and citation counts.
    - 'sections': list all `\\section` / `\\subsection` blocks with exact 1-based line intervals.
    - 'read_section': read exact LaTeX source of a section by title substring or 0-based index (`section_selector`).
    - 'prose': extract clean macro-free prose text.
    - 'search': search `query` (text or `regex=True`) returning line numbers and enclosing section titles.
    - 'elements': inspect `element_type` ('citations' [including missing/uncited .bib keys], 'labels_refs', 'tables', 'figures', 'equations').
    """
    res = inspect_latex(
        path=path,
        mode=mode,
        query=query,
        regex=regex,
        section_selector=section_selector,
        element_type=element_type,
        max_chars=max_chars,
    )
    return res if isinstance(res, str) else _json_out(res)


@mcp.tool()
def latex_edit_compile(
    path: str,
    action: Literal[
        "replace_text",
        "update_section",
        "insert_section",
        "delete_section",
        "add_package",
        "add_bib_entry",
        "audit",
        "compile_pdf",
    ],
    find: str = "",
    replace: str = "",
    use_regex: bool = False,
    section_selector: str = "",
    new_content: str = "",
    section_level: Literal["section", "subsection", "subsubsection"] = "section",
    package_name: str = "",
    package_options: str = "",
    bib_entry: str = "",
    bib_path: str = "",
    latex_engine: Literal["pdflatex", "xelatex", "lualatex", "tectonic"] = "pdflatex",
    run_bibtex: bool = True,
    clean_aux: bool = True,
    output_path: str = "",
) -> str:
    """
    Edit, audit, manage BibTeX entries, and compile LaTeX (`.tex`) manuscripts to PDF:
    - 'replace_text': replace `find` -> `replace` (`use_regex` supported), optionally scoped to `section_selector`.
    - 'update_section' | 'insert_section' | 'delete_section': surgically edit sections by title or index (`section_selector`, `new_content`).
    - 'add_package': safely insert `\\usepackage[package_options]{package_name}` in preamble if not already present.
    - 'add_bib_entry': append a BibTeX entry (`bib_entry`) to `bib_path` (or `<stem>.bib`) avoiding duplicate keys.
    - 'audit': validate unclosed `\\begin`/`\\end` environments, brace balance, undefined `\\cite` keys, broken `\\ref`/`\\label`, and IEEEtran checks.
    - 'compile_pdf': compile `.tex` -> `.pdf` using MiKTeX / TeX Live / Tectonic (`latex_engine`), running BibTeX automatically and parsing `.log` errors.
    """
    if action == "audit":
        return _json_out(audit_latex(path))

    if action == "compile_pdf":
        return _json_out(
            compile_latex_to_pdf(
                tex_path_str=path,
                output_pdf_str=output_path,
                engine=latex_engine,
                run_bibtex=run_bibtex,
                clean_aux=clean_aux,
            )
        )

    res = edit_latex_document(
        path=path,
        action=action,
        find=find,
        replace=replace,
        use_regex=use_regex,
        section_selector=section_selector,
        new_content=new_content,
        section_level=section_level,
        package_name=package_name,
        package_options=package_options,
        bib_entry=bib_entry,
        bib_path=bib_path,
        output_path=output_path,
    )
    return _json_out(res)


@mcp.tool()
def convert_document(
    source_path: str,
    output_path: str = "",
    target_format: Literal[
        "",
        "docx",
        "tex",
        "pdf",
        "md",
        "html",
        "odt",
        "rtf",
        "epub",
        "rst",
        "txt",
    ] = "",
    latex_template: Literal["auto", "ieeetran", "article", "report", "book", "beamer", "raw"] = "auto",
    latex_engine: Literal["pdflatex", "xelatex", "lualatex", "tectonic"] = "pdflatex",
    extract_media: bool = True,
    overwrite: bool = True,
) -> str:
    """
    Universal bidirectional document converter across `.docx`, `.tex` (LaTeX), `.pdf`, `.md`, `.html`, `.odt`, `.rtf`, `.epub`, `.rst`, and `.txt`:
    - DOCX -> LaTeX (`.tex`): extracts embedded figures and auto-adapts IEEE papers to `\\documentclass[conference]{IEEEtran}` (`latex_template='ieeetran'` or `'auto'`).
    - LaTeX (`.tex`) -> DOCX: converts LaTeX math (`$...$`, `\\frac`, `equation`) into native editable Word OMML equations.
    - LaTeX (`.tex`) -> PDF: compiles via MiKTeX / TeX Live (`pdflatex` / `xelatex` / `lualatex` + `bibtex`).
    - DOCX / MD / HTML / ODT / RTF -> PDF: converts via LibreOffice, Pandoc + XeLaTeX/PDFLaTeX, or PyMuPDF Story.
    - PDF -> DOCX / MD / TEX / HTML / TXT: extracts structured tables & headings via `pymupdf4llm` into target format.
    """
    res = convert_document_format(
        source_path_str=source_path,
        target_path_str=output_path,
        target_format=target_format,
        latex_template=latex_template,
        latex_engine=latex_engine,
        extract_media=extract_media,
        overwrite=overwrite,
    )
    res["supported_extensions"] = sorted(SUPPORTED_FORMATS.keys())
    return _json_out(res)


# ============================================================================
# CLI Universal (stdio | streamable-http | sse | install)
# ============================================================================


def cli_main() -> None:
    if len(sys.argv) > 1 and sys.argv[1] == "install":
        from install_agents import main as install_main

        install_main(sys.argv[2:])
        return

    parser = argparse.ArgumentParser(
        prog="docs-pdf-editor",
        description="Universal MCP Server for Word (.docx) and PDF (.pdf) manipulation.",
    )
    parser.add_argument(
        "--transport",
        choices=["stdio", "streamable-http", "sse"],
        default="stdio",
        help="MCP transport protocol (default: stdio).",
    )
    parser.add_argument("--host", default="127.0.0.1", help="Bind host for HTTP/SSE transport.")
    parser.add_argument("--port", type=int, default=8765, help="Bind port for HTTP/SSE transport.")
    args = parser.parse_args()

    if args.transport == "stdio":
        mcp.run(transport="stdio")
    else:
        mcp.run(transport=args.transport, host=args.host, port=args.port)


if __name__ == "__main__":
    cli_main()
