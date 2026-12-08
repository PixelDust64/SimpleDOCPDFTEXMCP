# SimpleDOCPDFTEXMCP (`docs-pdf-editor` v2.3)

Universal, lean **Model Context Protocol (MCP)** server in Python for reading, creating, reviewing (*Word Track Changes* & threaded comments), auditing OOXML/LaTeX, permanently redacting PII, running **Document-Specific Style Guidelines & Word/Phrase Frequency Checks**, compiling **LaTeX + BibTeX**, and converting across **10 document formats** (`.docx`, `.tex`, `.pdf`, `.md`, `.html`, `.odt`, `.rtf`, `.epub`, `.rst`, `.txt`).

Compatible out of the box with:
- **Claude Code** (Anthropic)
- **OpenCode** (OpenAI, Anthropic, Gemini, OpenRouter, Ollama/vLLM providers)
- **OpenAI Codex CLI**
- **Google Antigravity**
- **Cursor / Windsurf / VS Code**

---

## Key Architecture Highlights

1. **17 Consolidated Stateless Tools (instead of 200+ bloated tools):** saves thousands of prompt context tokens while exposing full OOXML (`lxml`), PDF (`PyMuPDF` + `pymupdf4llm`), LaTeX/BibTeX (MiKTeX / TeX Live / Tectonic), and Pandoc (`pypandoc-binary`) capabilities.
2. **100% Flat Draft-7 JSON Schemas (Zero `anyOf` / `null` unions):** passes strict tool-schema validators across OpenAI Codex, Gemini, Anthropic Claude, and OpenCode.
3. **Customizable Document-Specific Guidelines Engine (`guidelines_config.yaml`):**
   - Runs statistical **Word/Phrase Frequency Checks** (`Regex` + `NLTK` n-grams + optional `Vale` CLI) before deep edits.
   - Auto-routes validation rules for **Technical Reports**, **Scientific Papers**, **Book Chapters / Fiction**, **User Manuals**, and **Screenplays**.
   - *Note:* Shipped rules in `guidelines_config.yaml` are defaults — users are encouraged to edit, override (`.docs-guidelines.yaml`), or delete rules to match their own writing style.

---

## Quick Start & Multi-Agent Installation

### Option A: Zero-Clone Run via `uvx`

**Claude Code:**
```bash
claude mcp add -s user docs-pdf-editor -- uvx --from git+https://github.com/PixelDust64/SimpleDOCPDFTEXMCP docs-pdf-editor
```

**OpenAI Codex CLI:**
```bash
codex mcp add docs-pdf-editor -- uvx --from git+https://github.com/PixelDust64/SimpleDOCPDFTEXMCP docs-pdf-editor
```

**OpenCode (`~/.config/opencode/opencode.json`):**
See [`configs/opencode.json`](configs/opencode.json).

**Antigravity (`~/.gemini/config/mcp_config.json`):**
See [`configs/antigravity.mcp_config.json`](configs/antigravity.mcp_config.json).

### Option B: Local Clone + Automatic Multi-Agent Installer (MCP + Companion `SKILL.md`)

Cloning locally also installs the companion **Agent Skill (`SKILL.md`)** automatically across **Claude Code**, **OpenCode**, **OpenAI Codex**, and **Antigravity**:

```bash
git clone https://github.com/PixelDust64/SimpleDOCPDFTEXMCP.git
cd SimpleDOCPDFTEXMCP
uv sync

# Register MCP server + SKILL.md globally across all supported agents
uv run docs-pdf-editor install --target all

# Or target a single platform / project folder
uv run docs-pdf-editor install --target claude
uv run docs-pdf-editor install --target opencode
uv run docs-pdf-editor install --target codex
uv run docs-pdf-editor install --target all --project /path/to/your/project
```

### Streamable HTTP / SSE Transport (Optional)
```bash
uv run docs-pdf-editor --transport streamable-http --host 127.0.0.1 --port 8765
```

---

## Tool Inventory (17 Consolidated Tools + 1 MCP Prompt)

### Style & Consistency Pre-Processor (`.docx`, `.tex`, `.pdf`, `.md`, `.txt`)
1. **`doc_guidelines_lint`** — `analyze`, `frequency_only`, `get_config`, `customize_rule`, `reset_defaults` (+ MCP Prompt `prepare_edit_guidelines`).

### LaTeX (`.tex` / `.bib`) & Universal Format Conversion
2. **`latex_read_inspect`** — `overview` (`documentclass`, packages, macro-free abstract word count, section tree, citations), `sections`, `read_section`, `prose`, `search`, `elements` (`citations`, `labels_refs`, `tables`, `figures`, `equations`).
3. **`latex_edit_compile`** — `replace_text` (global or section-scoped), `update_section`, `insert_section`, `delete_section`, `add_package`, `add_bib_entry`, `audit` (brace/env balance, undefined `\cite`, broken `\ref`, `IEEEtran` checks), `compile_pdf` (`pdflatex` / `xelatex` / `lualatex` / `tectonic` + `bibtex`).
4. **`convert_document`** — bidirectional conversion across `.docx`, `.tex` (with automatic `IEEEtran` adapter & media extraction), `.pdf`, `.md`, `.html`, `.odt`, `.rtf`, `.epub`, `.rst`, `.txt` (converting LaTeX math $\leftrightarrow$ native editable Word OMML equations).

### Word (`.docx` — Full OOXML Engine)
5. **`docx_read_inspect`** — `overview`, `annotated` (Markdown with `[para_id]`), `markdown`, `search`, `paragraph`, `elements`.
6. **`docx_create_convert`** — `from_markdown` (GFM + `.dotx` template + smart typography), `blank`, `to_markdown`, `to_pdf`.
7. **`docx_edit_content`** — `replace_all`, `replace_in_paragraph`, `insert_text`, `delete_text`, `insert_paragraph`, `update_paragraph`, `delete_paragraph`, `format_text`, `append_markdown` (all supporting native Word *Track Changes* via `tracked=True` or clean edits via `tracked=False`).
8. **`docx_review_redline`** — `add_comment`, `reply_comment`, `resolve_comment`, `delete_comment`, `list_changes`, `accept_changes`, `reject_changes`, `change_summary`, `compare_docs`, `clause_diff`, `merge_reviews`.
9. **`docx_tables_forms`** — tables, CSV $\leftrightarrow$ table, `fill_template` (`{{placeholder}}`), `set_content_control` (`<w:sdt>`), `insert_textbox`.
10. **`docx_structure_elements`** — footnotes/endnotes, TOC, LaTeX $\rightarrow$ OMML equations, hyperlinks, bookmarks, cross-refs, images, charts, headers/footers, page setup, breaks, merge/split.
11. **`docx_audit_security`** — structural OOXML & accessibility audit, permanent DrawingML black-box XML PII redaction (`redact`), VML watermarks, metadata scrubbing, SHA-512 protection, Bates numbering.

### PDF (`.pdf` — PyMuPDF Engine)
12. **`pdf_read_inspect`** — `inspect`, `markdown` (`pymupdf4llm`), `text`, `search` (`bbox` coordinates).
13. **`pdf_create`** — paginated PDF generation from Markdown or HTML/CSS.
14. **`pdf_redact_replace`** — clean text replacement or permanent black-bar redaction by text, regex, or `pii_types`.
15. **`pdf_annotate_stamp`** — `highlight`, `underline`, `strikeout`, `stamp_text`, `watermark`.
16. **`pdf_pages`** — `extract`, `delete`, `rotate`, `merge`, `split`.
17. **`pdf_forms`** — `list` and `fill` interactive AcroForm fields.

---

## License

MIT License — see [`LICENSE`](LICENSE) and [`LICENSE-docx-mcp`](LICENSE-docx-mcp).
