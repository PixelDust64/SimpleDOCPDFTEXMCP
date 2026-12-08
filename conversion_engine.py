"""
Universal Document Format Conversion Hub (`conversion_engine.py`).

Suporta conversões bidirecionais entre:
- `.docx` (Microsoft Word OOXML)
- `.tex`  (LaTeX standalone, incluindo template `ieeetran`, `article`, `report`, `book`)
- `.pdf`  (PDF via MiKTeX pdflatex/xelatex, LibreOffice, Pandoc+LaTeX ou PyMuPDF Story)
- `.md`   (GitHub-Flavored Markdown)
- `.html` (Semantic HTML5 via Mammoth / Pandoc)
- `.odt`, `.rtf`, `.epub`, `.rst`, `.txt` (via Pandoc embutido `pypandoc-binary`)
"""

from __future__ import annotations

import contextlib
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

import mammoth
import mistune
import pymupdf as fitz
import pypandoc
from mistune.plugins.footnotes import footnotes as md_footnotes
from mistune.plugins.formatting import strikethrough as md_strikethrough
from mistune.plugins.table import table as md_table
from mistune.plugins.task_lists import task_lists as md_task_lists

with contextlib.redirect_stdout(sys.stderr):
    import pymupdf4llm

from docx_mcp.document import DocxDocument
from docx_mcp.markdown import MarkdownConverter
from latex_engine import compile_latex_to_pdf

SUPPORTED_FORMATS: dict[str, str] = {
    ".docx": "docx",
    ".tex": "latex",
    ".latex": "latex",
    ".pdf": "pdf",
    ".md": "gfm",
    ".markdown": "gfm",
    ".html": "html",
    ".htm": "html",
    ".odt": "odt",
    ".rtf": "rtf",
    ".epub": "epub",
    ".rst": "rst",
    ".txt": "plain",
}


def _find_libreoffice() -> str | None:
    lo = shutil.which("libreoffice") or shutil.which("soffice")
    if lo:
        return lo
    for candidate in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ):
        if Path(candidate).exists():
            return candidate
    return None


def _html_or_md_to_pdf_story(
    target_pdf: Path,
    markdown_content: str = "",
    html_content: str = "",
    page_size: str = "Letter",
) -> int:
    if markdown_content and not html_content:
        md_parser = mistune.create_markdown(
            plugins=[md_table, md_strikethrough, md_footnotes, md_task_lists]
        )
        body_html = md_parser(markdown_content)
        html_content = (
            "<html><head><style>"
            "body { font-family: serif; font-size: 10.5pt; line-height: 1.4; }"
            "table { border-collapse: collapse; width: 100%; margin: 8pt 0; }"
            "th, td { border: 0.5pt solid #555; padding: 4pt; text-align: left; }"
            "pre, code { font-family: monospace; font-size: 9pt; background-color: #f5f5f5; }"
            "</style></head><body>"
            f"{body_html}</body></html>"
        )
    mediabox = fitz.paper_rect(page_size)
    margin_pt = 54.0
    where = mediabox + (margin_pt, margin_pt, -margin_pt, -margin_pt)
    story = fitz.Story(html=html_content)
    target_pdf.parent.mkdir(parents=True, exist_ok=True)
    writer = fitz.DocumentWriter(str(target_pdf))
    more = True
    pages = 0
    while more:
        dev = writer.begin_page(mediabox)
        more, _ = story.place(where)
        story.draw(dev)
        writer.end_page()
        pages += 1
    writer.close()
    return pages


def _adapt_latex_to_ieeetran(raw_body_tex: str, title_hint: str = "Manuscript Title") -> str:
    """
    Converte corpo LaTeX gerado pelo Pandoc em um manuscrito `\\documentclass[conference]{IEEEtran}`
    limpo, extraindo `Abstract—` e `Index Terms—` para `\\begin{abstract}` e `\\begin{IEEEkeywords}`.
    """
    body = raw_body_tex
    # Remove comandos específicos do template default do Pandoc que conflitam com IEEEtran
    body = re.sub(r"\\tightlist\b", "", body)
    body = re.sub(r"\\providecommand\{\\tightlist\}.*?\n", "", body)

    # Detecta Abstract—... e Index Terms—... no início do corpo (comum em artigos IEEE vindos de .docx)
    abstract_text = ""
    keywords_text = ""

    abs_m = re.search(
        r"(?:\\textbf\{\\emph\{|\\emph\{\\textbf\{|\\textbf\{)?Abstract\s*(?:---|--|—|-)\s*(.*?)(?:\}\}|\})?\s*\n\s*\n",
        body,
        flags=re.DOTALL,
    )
    if abs_m:
        abstract_text = re.sub(r"\\(?:textbf|emph|textit)\{([^{}]*)\}", r"\1", abs_m.group(1)).strip()
        abstract_text = abstract_text.rstrip("}")
        body = body[: abs_m.start()] + body[abs_m.end() :]

    kw_m = re.search(
        r"(?:\\textbf\{\\emph\{|\\emph\{\\textbf\{|\\textbf\{)?Index\s+Terms\s*(?:---|--|—|-)\s*(.*?)(?:\}\}|\})?\s*\n\s*\n",
        body,
        flags=re.DOTALL,
    )
    if kw_m:
        keywords_text = re.sub(r"\\(?:textbf|emph|textit)\{([^{}]*)\}", r"\1", kw_m.group(1)).strip()
        keywords_text = keywords_text.rstrip(".}")
        body = body[: kw_m.start()] + body[kw_m.end() :]

    # Converte cabeçalhos romanos "\section{I. INTRODUCTION}" -> "\section{INTRODUCTION}" (pois IEEEtran já numera I., II., A., B.)
    body = re.sub(
        r"\\section\{[IVXLCDM]+\.\s+([^}]+)\}",
        r"\\section{\1}",
        body,
    )
    body = re.sub(
        r"\\subsection\{(?:\\emph\{)?[A-Z]\.\s+([^}]+?)(?:\})?\}",
        r"\\subsection{\1}",
        body,
    )

    preamble = [
        r"\documentclass[conference]{IEEEtran}",
        r"\IEEEoverridecommandlockouts",
        r"\usepackage[utf8]{inputenc}",
        r"\usepackage[T1]{fontenc}",
        r"\usepackage{amsmath,amssymb,amsfonts}",
        r"\usepackage{graphicx}",
        r"\usepackage{booktabs}",
        r"\usepackage{array}",
        r"\usepackage{longtable}",
        r"\usepackage{calc}",
        r"\usepackage{multirow}",
        r"\usepackage{url}",
        r"\usepackage[hidelinks]{hyperref}",
        r"\providecommand{\tightlist}{\setlength{\itemsep}{0pt}\setlength{\parskip}{0pt}}",
        "",
        rf"\title{{{title_hint}}}",
        r"\author{\IEEEauthorblockN{Authors}\IEEEauthorblockA{Affiliation}}",
        "",
        r"\begin{document}",
        r"\maketitle",
        "",
    ]
    if abstract_text:
        preamble.extend([r"\begin{abstract}", abstract_text, r"\end{abstract}", ""])
    if keywords_text:
        preamble.extend([r"\begin{IEEEkeywords}", keywords_text, r"\end{IEEEkeywords}", ""])

    return "\n".join(preamble) + body.strip() + "\n\n\\end{document}\n"


def convert_document_format(
    source_path_str: str,
    target_path_str: str = "",
    target_format: str = "",
    latex_template: str = "auto",
    latex_engine: str = "pdflatex",
    extract_media: bool = True,
    overwrite: bool = True,
) -> dict[str, Any]:
    """
    Converte documentos entre `.docx`, `.tex`, `.pdf`, `.md`, `.html`, `.odt`, `.rtf`, `.epub`, `.rst` e `.txt`.
    """
    src = Path(source_path_str).expanduser().resolve()
    if not src.exists():
        raise FileNotFoundError(f"Source file not found: {src}")

    src_ext = src.suffix.lower()
    if src_ext not in SUPPORTED_FORMATS:
        raise ValueError(
            f"Unsupported source extension '{src_ext}'. Supported: {sorted(SUPPORTED_FORMATS)}"
        )

    # Determina extensão e caminho de destino
    if target_path_str:
        dst = Path(target_path_str).expanduser().resolve()
        dst_ext = dst.suffix.lower()
    elif target_format:
        norm_fmt = target_format.strip().lower()
        if not norm_fmt.startswith("."):
            norm_fmt = "." + norm_fmt
        if norm_fmt == ".latex":
            norm_fmt = ".tex"
        if norm_fmt == ".markdown":
            norm_fmt = ".md"
        dst_ext = norm_fmt
        dst = src.with_suffix(dst_ext)
    else:
        raise ValueError("Provide either `output_path` (with extension) or `target_format` (e.g. 'tex', 'pdf', 'docx', 'md').")

    if dst_ext not in SUPPORTED_FORMATS:
        raise ValueError(
            f"Unsupported target extension '{dst_ext}'. Supported: {sorted(SUPPORTED_FORMATS)}"
        )
    if dst.exists() and not overwrite and dst != src:
        raise FileExistsError(f"Target file already exists: {dst}")

    dst.parent.mkdir(parents=True, exist_ok=True)
    src_pandoc_fmt = SUPPORTED_FORMATS[src_ext]
    dst_pandoc_fmt = SUPPORTED_FORMATS[dst_ext]

    # ── Caso 1: Origem é LaTeX (.tex) -> PDF ──────────────────────────────────
    if src_ext in (".tex", ".latex") and dst_ext == ".pdf":
        comp = compile_latex_to_pdf(str(src), str(dst), engine=latex_engine)
        if comp["status"] != "compiled":
            raise RuntimeError(f"LaTeX->PDF compilation failed: {comp.get('errors') or comp.get('log_tail')}")
        return {
            "status": "converted",
            "pipeline": f"latex_engine ({comp['compiler']})",
            "source_path": str(src),
            "output_path": str(dst),
            "details": comp,
        }

    # ── Caso 2: Origem é PDF (.pdf) -> Qualquer outro formato ─────────────────
    if src_ext == ".pdf":
        if dst_ext == ".txt":
            with fitz.open(str(src)) as pdf:
                txt = "\n\n".join(page.get_text("text").strip() for page in pdf)
            dst.write_text(txt, encoding="utf-8")
            return {
                "status": "converted",
                "pipeline": "pymupdf_text",
                "source_path": str(src),
                "output_path": str(dst),
            }

        with contextlib.redirect_stdout(sys.stderr):
            md_extracted = pymupdf4llm.to_markdown(str(src))

        if dst_ext in (".md", ".markdown"):
            dst.write_text(md_extracted, encoding="utf-8")
            return {
                "status": "converted",
                "pipeline": "pymupdf4llm_markdown",
                "source_path": str(src),
                "output_path": str(dst),
            }

        if dst_ext == ".docx":
            doc = DocxDocument.create(str(dst))
            try:
                MarkdownConverter.convert(doc, md_extracted, base_dir=src.parent)
                doc._ensure_deterministic_para_ids()
                doc.save(str(dst), backup=False)
            finally:
                doc.close()
            return {
                "status": "converted",
                "pipeline": "pymupdf4llm -> OOXML MarkdownConverter",
                "source_path": str(src),
                "output_path": str(dst),
            }

        # PDF -> .tex / .html / .odt / .rtf / .epub / .rst via Markdown intermediário + Pandoc
        extra = ["--standalone"] if dst_ext in (".tex", ".latex", ".html", ".htm") else []
        pypandoc.convert_text(
            md_extracted,
            to=dst_pandoc_fmt,
            format="gfm",
            outputfile=str(dst),
            extra_args=extra,
        )
        return {
            "status": "converted",
            "pipeline": f"pymupdf4llm -> pandoc ({dst_pandoc_fmt})",
            "source_path": str(src),
            "output_path": str(dst),
        }

    # ── Caso 3: Qualquer formato -> LaTeX (.tex) ──────────────────────────────
    if dst_ext in (".tex", ".latex"):
        extra_args: list[str] = []
        media_dir = dst.parent / f"{dst.stem}_media"
        if extract_media and src_ext in (".docx", ".odt", ".epub"):
            extra_args.append(f"--extract-media={media_dir}")

        tpl = latex_template.strip().lower()
        use_ieee = tpl == "ieeetran"
        if tpl == "auto" and src_ext == ".docx":
            # Auto-detecta se o DOCX é um manuscrito estilo IEEE (contém Abstract e Index Terms)
            doc_probe = DocxDocument(str(src))
            doc_probe.open()
            try:
                sample_txt = doc_probe._text(doc_probe._require("word/document.xml"))[:4000]
                if "Index Terms" in sample_txt and "Abstract" in sample_txt:
                    use_ieee = True
            finally:
                doc_probe.close()

        if use_ieee:
            raw_body = pypandoc.convert_file(
                str(src),
                to="latex",
                format=src_pandoc_fmt,
                extra_args=extra_args,
            )
            ieee_tex = _adapt_latex_to_ieeetran(raw_body, title_hint=src.stem.replace("_", " "))
            dst.write_text(ieee_tex, encoding="utf-8")
            return {
                "status": "converted",
                "pipeline": "pandoc -> IEEEtran adapter",
                "latex_template": "ieeetran",
                "media_dir": str(media_dir) if media_dir.exists() else "",
                "source_path": str(src),
                "output_path": str(dst),
            }

        extra_args.append("--standalone")
        if tpl in ("article", "report", "book", "beamer"):
            extra_args.extend(["-V", f"documentclass={tpl}"])

        pypandoc.convert_file(
            str(src),
            to="latex",
            format=src_pandoc_fmt,
            outputfile=str(dst),
            extra_args=extra_args,
        )
        return {
            "status": "converted",
            "pipeline": "pandoc (standalone latex)",
            "latex_template": tpl,
            "media_dir": str(media_dir) if media_dir.exists() else "",
            "source_path": str(src),
            "output_path": str(dst),
        }

    # ── Caso 4: Qualquer formato (.docx, .md, .html, .odt, .rtf, .rst) -> PDF ─
    if dst_ext == ".pdf":
        # 4a. LibreOffice headless (melhor fidelidade de layout para .docx/.odt/.rtf se instalado)
        lo = _find_libreoffice()
        if lo and src_ext in (".docx", ".odt", ".rtf"):
            with tempfile.TemporaryDirectory() as tmp_out:
                proc = subprocess.run(
                    [lo, "--headless", "--convert-to", "pdf", "--outdir", tmp_out, str(src)],
                    capture_output=True,
                    text=True,
                    timeout=120,
                )
                gen = Path(tmp_out) / f"{src.stem}.pdf"
                if proc.returncode == 0 and gen.exists():
                    shutil.copy2(gen, dst)
                    return {
                        "status": "converted",
                        "pipeline": "libreoffice_headless",
                        "source_path": str(src),
                        "output_path": str(dst),
                    }

        # 4b. Pandoc -> LaTeX -> MiKTeX (xelatex / pdflatex) com fallback seguro para PyMuPDF Story
        with tempfile.TemporaryDirectory(prefix="conv_pdf_") as tmpdir:
            tmp_tex = Path(tmpdir) / f"{src.stem}.tex"
            try:
                pypandoc.convert_file(
                    str(src),
                    to="latex",
                    format=src_pandoc_fmt,
                    outputfile=str(tmp_tex),
                    extra_args=[
                        "--standalone",
                        f"--extract-media={tmpdir}",
                        "-V",
                        "geometry:margin=1in",
                    ],
                )
                # xelatex lida nativamente com caracteres Unicode (travessões, símbolos, acentos)
                preferred_eng = "xelatex" if latex_engine == "pdflatex" else latex_engine
                comp = compile_latex_to_pdf(str(tmp_tex), str(dst), engine=preferred_eng)
                if comp["status"] == "compiled" and dst.exists():
                    return {
                        "status": "converted",
                        "pipeline": f"pandoc -> {Path(comp['compiler']).stem}",
                        "source_path": str(src),
                        "output_path": str(dst),
                    }
            except Exception:
                pass

            # 4c. Fallback universal offline: HTML -> PyMuPDF Story
            if src_ext == ".docx":
                with open(src, "rb") as f_docx:
                    html_str = mammoth.convert_to_html(f_docx).value
            else:
                html_str = pypandoc.convert_file(str(src), to="html", format=src_pandoc_fmt)
            pages = _html_or_md_to_pdf_story(dst, html_content=html_str)
            return {
                "status": "converted",
                "pipeline": "pymupdf_story_fallback",
                "pages": pages,
                "source_path": str(src),
                "output_path": str(dst),
            }

    # ── Caso 5: Markdown -> DOCX (usa nosso motor OOXML nativo rico) ──────────
    if src_ext in (".md", ".markdown") and dst_ext == ".docx":
        doc = DocxDocument.create(str(dst))
        try:
            MarkdownConverter.convert(doc, src.read_text(encoding="utf-8"), base_dir=src.parent)
            doc._ensure_deterministic_para_ids()
            doc.save(str(dst), backup=False)
        finally:
            doc.close()
        return {
            "status": "converted",
            "pipeline": "OOXML MarkdownConverter",
            "source_path": str(src),
            "output_path": str(dst),
        }

    # ── Caso 6: DOCX -> HTML semântico limpo via Mammoth (ou Pandoc com MathJax) ─
    if src_ext == ".docx" and dst_ext in (".html", ".htm"):
        pypandoc.convert_file(
            str(src),
            to="html5",
            format="docx",
            outputfile=str(dst),
            extra_args=["--standalone", "--mathjax"],
        )
        return {
            "status": "converted",
            "pipeline": "pandoc (html5 + mathjax)",
            "source_path": str(src),
            "output_path": str(dst),
        }

    # ── Caso 7: Conversão Geral via Pandoc (ex.: .tex -> .docx com OMML math, .docx <-> .odt/.rtf/.epub/.rst/.md) ─
    extra_general: list[str] = []
    if dst_ext in (".html", ".htm", ".rst"):
        extra_general.append("--standalone")
    if extract_media and dst_ext in (".md", ".markdown", ".html", ".htm", ".rst"):
        media_out = dst.parent / f"{dst.stem}_media"
        extra_general.append(f"--extract-media={media_out}")

    pypandoc.convert_file(
        str(src),
        to=dst_pandoc_fmt,
        format=src_pandoc_fmt,
        outputfile=str(dst),
        extra_args=extra_general,
    )
    return {
        "status": "converted",
        "pipeline": f"pandoc ({src_pandoc_fmt} -> {dst_pandoc_fmt})",
        "source_path": str(src),
        "output_path": str(dst),
    }
