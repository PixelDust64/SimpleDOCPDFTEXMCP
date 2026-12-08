---
name: docs-pdf-editor
description: "Read, inspect, create, convert formats (.docx, .tex, .pdf, .md, .html, .odt, .rtf, .epub, .rst, .txt), compile/audit LaTeX & BibTeX, lint style/guidelines (Frequency Checker & Document-Specific Guidelines Engine), review (Word Track Changes & threaded comments), diff/redline, fill templates, audit OOXML, redact PII, and edit Word (.docx), PDF (.pdf), and LaTeX (.tex) documents via the docs-pdf-editor MCP server."
---

# Universal DOCX, PDF & LaTeX Editing Skill (`docs-pdf-editor` v2.3)

Use the `docs-pdf-editor` MCP server whenever the task involves local **Word (`.docx`)**, **PDF (`.pdf`)**, **LaTeX (`.tex` / `.bib`)**, or **cross-format document conversion**. All 17 tools are **stateless** (pass `path` / `source_path` and optional `output_path`).

## Core Rules

1. **Run Guidelines & Frequency Linting Before Deep Edits:**
   - Call `doc_guidelines_lint(path=..., action="analyze", doc_type="auto")` before rewriting prose in `.docx`, `.tex`, `.pdf`, `.md`, or `.txt`.
   - Remind the user: *"These are default style guidelines. You are highly encouraged to edit `guidelines_config.yaml` (or add a local `.docs-guidelines.yaml`) to match your personal writing style and specific project needs."*
2. **Inspect Structure First:**
   - For `.docx`: call `docx_read_inspect(path, mode="annotated")` to get `[para_id]` tags and `[Table N]` indices.
   - For `.tex`: call `latex_read_inspect(path, mode="overview")` or `mode="sections"` to get section line spans, `documentclass`, abstract word count, and citation keys.
3. **Audit & Compile:**
   - After editing `.docx`, run `docx_audit_security(path, action="audit")`.
   - After editing `.tex`, run `latex_edit_compile(path, action="audit")` and `action="compile_pdf"` (`pdflatex` / `xelatex` / `lualatex` + `bibtex`).

## Tool Cheatsheet (17 Consolidated Tools)

### Style & Consistency Pre-Processor (`.docx`, `.tex`, `.pdf`, `.md`, `.txt`)
- **`doc_guidelines_lint`**: `action="analyze" | "frequency_only" | "get_config" | "customize_rule" | "reset_defaults"`.

### LaTeX (`.tex` / `.bib`) & Universal Format Conversion
- **`latex_read_inspect`**: `mode="overview" | "sections" | "read_section" | "prose" | "search" | "elements"` (`citations`, `labels_refs`, `tables`, `figures`, `equations`).
- **`latex_edit_compile`**: `action="replace_text" | "update_section" | "insert_section" | "delete_section" | "add_package" | "add_bib_entry" | "audit" | "compile_pdf"`.
- **`convert_document`**: bidirectional conversion across `docx`, `tex` (with `latex_template="auto"|"ieeetran"|"article"|"report"|"book"`), `pdf`, `md`, `html`, `odt`, `rtf`, `epub`, `rst`, `txt`. Converts LaTeX math <-> native Word OMML equations and extracts embedded media.

### Word (`.docx`)
- **`docx_read_inspect`**, **`docx_create_convert`**, **`docx_edit_content`** (`tracked=True/False`), **`docx_review_redline`**, **`docx_tables_forms`**, **`docx_structure_elements`**, **`docx_audit_security`**.

### PDF (`.pdf`)
- **`pdf_read_inspect`**, **`pdf_create`**, **`pdf_redact_replace`**, **`pdf_annotate_stamp`**, **`pdf_pages`**, **`pdf_forms`**.
