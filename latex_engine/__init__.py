"""
LaTeX & BibTeX Engine (`latex_engine`) for reading, structural inspection, surgical editing,
citation/reference auditing, and compilation to PDF (MiKTeX / TeX Live / Tectonic).
"""

from __future__ import annotations

import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any

# Regexes estruturais para LaTeX e BibTeX
_COMMENT_RE = re.compile(r"(?<!\\)%.*$", re.MULTILINE)
_DOCCLASS_RE = re.compile(r"\\documentclass(?:\[([^\]]*)\])?\{([^}]+)\}")
_USEPACKAGE_RE = re.compile(r"\\usepackage(?:\[([^\]]*)\])?\{([^}]+)\}")
_SECTION_RE = re.compile(
    r"^(?P<indent>\s*)\\(?P<level>part|chapter|section|subsection|subsubsection|paragraph)\*?"
    r"(?:\[[^\]]*\])?\{(?P<title>[^}]*)\}",
    re.MULTILINE,
)
_CITE_RE = re.compile(r"\\(?:cite|citep|citet|parencite|textcite|autocite|nocite)\*?(?:\[[^\]]*\])*\{([^}]+)\}")
_LABEL_RE = re.compile(r"\\label\{([^}]+)\}")
_REF_RE = re.compile(r"\\(?:ref|eqref|pageref|autoref|cref|Cref)\{([^}]+)\}")
_INPUT_RE = re.compile(r"\\(?:input|include)\{([^}]+)\}")
_BIBRESOURCE_RE = re.compile(r"\\(?:bibliography|addbibresource)\{([^}]+)\}")
_BIBITEM_RE = re.compile(r"\\bibitem(?:\[[^\]]*\])?\{([^}]+)\}")
_BIB_ENTRY_RE = re.compile(r"@\w+\s*\{\s*([^,\s]+)\s*,")
_BEGIN_ENV_RE = re.compile(r"\\begin\{([^}]+)\}")
_END_ENV_RE = re.compile(r"\\end\{([^}]+)\}")


def strip_latex_to_prose(tex: str) -> str:
    """
    Remove preâmbulo, comentários, ambientes matemáticos/tabelas/figuras e comandos de formatação,
    retornando apenas a prosa limpa (ideal para contagem exata de palavras do Abstract e Guidelines Linter).
    """
    no_comments = _COMMENT_RE.sub("", tex)
    m_begin = re.search(r"\\begin\{document\}", no_comments)
    m_end = re.search(r"\\end\{document\}", no_comments)
    body = no_comments[m_begin.end() : m_end.start() if m_end else len(no_comments)] if m_begin else no_comments

    # Remove ambientes não-prosa (equações, algoritmos, código, bibliografia bruta)
    body = re.sub(
        r"\\begin\{(?:equation|align|gather|multline|lstlisting|verbatim|tikzpicture|thebibliography)\*?\}.*?"
        r"\\end\{(?:equation|align|gather|multline|lstlisting|verbatim|tikzpicture|thebibliography)\*?\}",
        " ",
        body,
        flags=re.DOTALL,
    )
    # Remove math display e inline
    body = re.sub(r"\$\$.*?\$\$|\\\[.*?\\\]|\\\(.*?\\\)|\$[^$\n]+\$", " ", body, flags=re.DOTALL)
    # Substitui \cite{...} e \ref{...} por marcadores neutros
    body = _CITE_RE.sub("[1]", body)
    body = _REF_RE.sub("1", body)
    # Remove comandos sem texto útil
    body = re.sub(
        r"\\(?:label|bibliographystyle|bibliography|addbibresource|maketitle|tableofcontents|centering|hline|toprule|midrule|bottomrule|newpage|clearpage)(?:\[[^\]]*\])?(?:\{[^}]*\})?",
        " ",
        body,
    )
    # Desembrulha comandos de formatação (\textbf{texto} -> texto, \emph{texto} -> texto)
    for _ in range(3):
        body = re.sub(
            r"\\(?:textbf|textit|emph|texttt|textsc|underline|section|subsection|subsubsection|paragraph|caption|title)\*?(?:\[[^\]]*\])?\{([^{}]*)\}",
            r" \1 ",
            body,
        )
    # Remove ambientes restantes (\begin{...} / \end{...}) e macros residuais
    body = re.sub(r"\\(?:begin|end)\{[^}]+\}(?:\[[^\]]*\])?", " ", body)
    body = re.sub(r"\\[A-Za-z@]+(?:\*)?", " ", body)
    body = re.sub(r"[{}~]", " ", body)
    body = re.sub(r"[ \t]+", " ", body)
    return body.strip()


def _extract_env_blocks(tex_no_comments: str, env_name: str) -> list[dict[str, Any]]:
    pat = re.compile(
        rf"\\begin\{{{re.escape(env_name)}\*?\}}(.*?)\\end\{{{re.escape(env_name)}\*?\}}",
        re.DOTALL,
    )
    blocks: list[dict[str, Any]] = []
    for idx, m in enumerate(pat.finditer(tex_no_comments)):
        start_line = tex_no_comments.count("\n", 0, m.start()) + 1
        end_line = tex_no_comments.count("\n", 0, m.end()) + 1
        inner = m.group(1).strip()
        cap_m = re.search(r"\\caption(?:\[[^\]]*\])?\{([^}]*)\}", inner)
        lbl_m = _LABEL_RE.search(inner)
        blocks.append(
            {
                "index": idx,
                "start_line": start_line,
                "end_line": end_line,
                "caption": cap_m.group(1).strip() if cap_m else "",
                "label": lbl_m.group(1).strip() if lbl_m else "",
                "preview": inner[:180] + ("..." if len(inner) > 180 else ""),
            }
        )
    return blocks


def parse_sections(tex: str) -> list[dict[str, Any]]:
    """Retorna todas as seções/subseções com intervalo exato de linhas (1-indexed)."""
    lines = tex.splitlines()
    end_doc_line = len(lines)
    for i, ln in enumerate(lines, start=1):
        if r"\end{document}" in ln and not ln.lstrip().startswith("%"):
            end_doc_line = i - 1
            break

    matches = list(_SECTION_RE.finditer(tex))
    sections: list[dict[str, Any]] = []
    for idx, m in enumerate(matches):
        # Ignora se a linha estiver comentada
        line_start_pos = tex.rfind("\n", 0, m.start()) + 1
        if tex[line_start_pos : m.start()].lstrip().startswith("%"):
            continue
        s_line = tex.count("\n", 0, m.start()) + 1
        next_line = (
            tex.count("\n", 0, matches[idx + 1].start())
            if idx + 1 < len(matches)
            else end_doc_line
        )
        chunk = "\n".join(lines[s_line - 1 : next_line])
        lbl = _LABEL_RE.search(chunk[:300])
        sections.append(
            {
                "index": len(sections),
                "level": m.group("level"),
                "title": m.group("title").strip(),
                "label": lbl.group(1) if lbl else "",
                "start_line": s_line,
                "end_line": max(s_line, next_line),
            }
        )
    return sections


def parse_bib_keys(tex_path: Path, tex_no_comments: str) -> tuple[set[str], list[str]]:
    """Retorna todas as chaves definidas em `\\bibitem` ou arquivos `.bib` referenciados."""
    defined: set[str] = {m.group(1).strip() for m in _BIBITEM_RE.finditer(tex_no_comments)}
    bib_files_found: list[str] = []

    for m in _BIBRESOURCE_RE.finditer(tex_no_comments):
        for raw_bib in m.group(1).split(","):
            b_name = raw_bib.strip()
            if not b_name:
                continue
            b_path = (tex_path.parent / b_name).resolve()
            if not b_path.suffix:
                b_path = b_path.with_suffix(".bib")
            if b_path.exists():
                bib_files_found.append(str(b_path))
                bib_txt = b_path.read_text(encoding="utf-8", errors="replace")
                for bm in _BIB_ENTRY_RE.finditer(bib_txt):
                    defined.add(bm.group(1).strip())
    return defined, bib_files_found


# ============================================================================
# Inspeção e Leitura de LaTeX (.tex / .bib)
# ============================================================================


def inspect_latex(
    path: str,
    mode: str = "overview",
    query: str = "",
    regex: bool = False,
    section_selector: str = "",
    element_type: str = "citations",
    max_chars: int = 60000,
) -> Any:
    file_path = Path(path).expanduser().resolve()
    if not file_path.exists():
        raise FileNotFoundError(f"LaTeX file not found: {file_path}")

    tex = file_path.read_text(encoding="utf-8", errors="replace")
    clean = _COMMENT_RE.sub("", tex)
    sections = parse_sections(tex)

    if mode == "overview":
        dc_m = _DOCCLASS_RE.search(clean)
        packages = [
            {"package": pkg.strip(), "options": (m.group(1) or "").strip()}
            for m in _USEPACKAGE_RE.finditer(clean)
            for pkg in m.group(2).split(",")
        ]
        title_m = re.search(r"\\title(?:\[[^\]]*\])?\{(.*?)\}", clean, re.DOTALL)
        abs_m = re.search(r"\\begin\{abstract\}(.*?)\\end\{abstract\}", clean, re.DOTALL)
        abs_prose = strip_latex_to_prose(abs_m.group(1)) if abs_m else ""
        abs_words = len(abs_prose.split()) if abs_prose else 0

        kw_m = re.search(
            r"\\begin\{IEEEkeywords\}(.*?)\\end\{IEEEkeywords\}|\\keywords\{([^}]*)\}",
            clean,
            re.DOTALL,
        )
        kw_raw = (kw_m.group(1) or kw_m.group(2) or "").strip() if kw_m else ""
        kw_list = [k.strip() for k in kw_raw.split(",") if k.strip()] if kw_raw else []

        prose = strip_latex_to_prose(tex)
        defined_bibs, bib_files = parse_bib_keys(file_path, clean)
        cited_keys = {
            k.strip()
            for m in _CITE_RE.finditer(clean)
            for k in m.group(1).split(",")
            if k.strip()
        }

        return {
            "path": str(file_path),
            "line_count": len(tex.splitlines()),
            "documentclass": {
                "class": dc_m.group(2).strip() if dc_m else "",
                "options": (dc_m.group(1) or "").strip() if dc_m else "",
            },
            "title": re.sub(r"\s+", " ", title_m.group(1)).strip() if title_m else "",
            "abstract_word_count": abs_words,
            "keywords_count": len(kw_list),
            "keywords": kw_list,
            "prose_word_count_approx": len(prose.split()),
            "packages_count": len(packages),
            "packages": [p["package"] for p in packages],
            "sections": sections,
            "tables_count": len(_extract_env_blocks(clean, "table")),
            "figures_count": len(_extract_env_blocks(clean, "figure")),
            "equations_count": len(_extract_env_blocks(clean, "equation"))
            + len(_extract_env_blocks(clean, "align")),
            "citations_used_count": len(cited_keys),
            "bib_entries_defined_count": len(defined_bibs),
            "bib_files": bib_files,
            "includes": [m.group(1).strip() for m in _INPUT_RE.finditer(clean)],
        }

    if mode == "sections":
        return {"path": str(file_path), "sections": sections}

    if mode == "read_section":
        if not section_selector:
            raise ValueError("Provide `section_selector` (section title substring or 0-based index).")
        target = None
        if section_selector.isdigit():
            idx = int(section_selector)
            if 0 <= idx < len(sections):
                target = sections[idx]
        if target is None:
            sel_low = section_selector.lower()
            for sec in sections:
                if sel_low in sec["title"].lower():
                    target = sec
                    break
        if target is None:
            raise ValueError(f"Section '{section_selector}' not found. Available: {[s['title'] for s in sections]}")
        lines = tex.splitlines()
        content = "\n".join(lines[target["start_line"] - 1 : target["end_line"]])
        return {**target, "content": content[:max_chars]}

    if mode == "prose":
        prose = strip_latex_to_prose(tex)
        return prose[:max_chars] + ("\n...[Truncated]" if len(prose) > max_chars else "")

    if mode == "search":
        if not query:
            raise ValueError("Provide `query` for mode='search'.")
        pat = re.compile(query) if regex else re.compile(re.escape(query), re.IGNORECASE)
        hits = []
        for l_no, line in enumerate(tex.splitlines(), start=1):
            if pat.search(line):
                enclosing = ""
                for sec in sections:
                    if sec["start_line"] <= l_no <= sec["end_line"]:
                        enclosing = sec["title"]
                hits.append({"line": l_no, "section": enclosing, "text": line.strip()[:240]})
        return {"query": query, "total_matches": len(hits), "matches": hits[:100]}

    if mode == "elements":
        if element_type == "tables":
            return {"tables": _extract_env_blocks(clean, "table")}
        if element_type == "figures":
            return {"figures": _extract_env_blocks(clean, "figure")}
        if element_type == "equations":
            return {
                "equations": _extract_env_blocks(clean, "equation")
                + _extract_env_blocks(clean, "align")
            }
        if element_type == "citations":
            defined_bibs, bib_files = parse_bib_keys(file_path, clean)
            cited = [
                k.strip()
                for m in _CITE_RE.finditer(clean)
                for k in m.group(1).split(",")
                if k.strip()
            ]
            cited_set = set(cited)
            return {
                "bib_files": bib_files,
                "cited_unique": sorted(cited_set),
                "defined_unique": sorted(defined_bibs),
                "missing_definitions": sorted(cited_set - defined_bibs) if defined_bibs else [],
                "uncited_entries": sorted(defined_bibs - cited_set),
            }
        if element_type == "labels_refs":
            labels = [m.group(1).strip() for m in _LABEL_RE.finditer(clean)]
            refs = [m.group(1).strip() for m in _REF_RE.finditer(clean)]
            return {
                "labels": labels,
                "referenced": sorted(set(refs)),
                "unresolved_refs": sorted(set(refs) - set(labels)),
                "unreferenced_labels": sorted(set(labels) - set(refs)),
            }
        raise ValueError(f"Invalid element_type: {element_type}")

    raise ValueError(f"Invalid mode: {mode}")


# ============================================================================
# Auditoria Estrutural, Edição Cirúrgica e Compilação LaTeX -> PDF
# ============================================================================


def audit_latex(path: str) -> dict[str, Any]:
    file_path = Path(path).expanduser().resolve()
    tex = file_path.read_text(encoding="utf-8", errors="replace")
    clean = _COMMENT_RE.sub("", tex)

    issues: list[dict[str, Any]] = []

    # 1. Verificação de ambientes \begin{...} vs \end{...}
    stack: list[tuple[str, int]] = []
    env_token_re = re.compile(r"\\(begin|end)\{([^}]+)\}")
    for m in env_token_re.finditer(clean):
        kind, env_name = m.group(1), m.group(2)
        line_no = clean.count("\n", 0, m.start()) + 1
        if kind == "begin":
            stack.append((env_name, line_no))
        else:
            if not stack:
                issues.append(
                    {"type": "unmatched_end_env", "severity": "high", "line": line_no, "env": env_name}
                )
            else:
                top_env, top_line = stack.pop()
                if top_env != env_name:
                    issues.append(
                        {
                            "type": "mismatched_env",
                            "severity": "high",
                            "line": line_no,
                            "detail": f"Opened \\begin{{{top_env}}} at line {top_line}, closed \\end{{{env_name}}} at line {line_no}.",
                        }
                    )
    for open_env, open_ln in stack:
        issues.append(
            {"type": "unclosed_begin_env", "severity": "high", "line": open_ln, "env": open_env}
        )

    # 2. Equilíbrio de chaves { } ignorando \{ e \}
    unescaped_open = len(re.findall(r"(?<!\\)\{", clean))
    unescaped_close = len(re.findall(r"(?<!\\)\}", clean))
    if unescaped_open != unescaped_close:
        issues.append(
            {
                "type": "unbalanced_braces",
                "severity": "high",
                "open_braces": unescaped_open,
                "close_braces": unescaped_close,
            }
        )

    # 3. Citações e labels/refs quebrados
    defined_bibs, _ = parse_bib_keys(file_path, clean)
    cited_set = {
        k.strip() for m in _CITE_RE.finditer(clean) for k in m.group(1).split(",") if k.strip()
    }
    if defined_bibs:
        for missing_c in sorted(cited_set - defined_bibs):
            issues.append(
                {"type": "undefined_citation", "severity": "high", "key": missing_c}
            )
        for uncited in sorted(defined_bibs - cited_set):
            issues.append(
                {"type": "uncited_bib_entry", "severity": "low", "key": uncited}
            )

    labels = [m.group(1).strip() for m in _LABEL_RE.finditer(clean)]
    seen_lbl: set[str] = set()
    for lb in labels:
        if lb in seen_lbl:
            issues.append({"type": "duplicate_label", "severity": "high", "label": lb})
        seen_lbl.add(lb)

    refs = {m.group(1).strip() for m in _REF_RE.finditer(clean)}
    for bad_ref in sorted(refs - seen_lbl):
        issues.append({"type": "unresolved_ref", "severity": "high", "ref": bad_ref})

    # 4. Checagens específicas IEEEtran quando aplicável
    dc_m = _DOCCLASS_RE.search(clean)
    is_ieee = bool(dc_m and "ieeetran" in dc_m.group(2).lower())
    ieee_checks: dict[str, Any] = {"is_ieeetran": is_ieee}
    if is_ieee:
        abs_m = re.search(r"\\begin\{abstract\}(.*?)\\end\{abstract\}", clean, re.DOTALL)
        abs_words = len(strip_latex_to_prose(abs_m.group(1)).split()) if abs_m else 0
        ieee_checks["abstract_words"] = abs_words
        if abs_words > 250:
            issues.append(
                {
                    "type": "ieee_abstract_length",
                    "severity": "medium",
                    "words": abs_words,
                    "detail": "Abstract exceeds typical IEEE conference/journal limits (150–250 words).",
                }
            )

    return {
        "path": str(file_path),
        "valid": not any(i["severity"] == "high" for i in issues),
        "issue_count": len(issues),
        "issues": issues,
        "ieee_checks": ieee_checks,
    }


def _find_latex_compiler(preferred: str = "pdflatex") -> str:
    candidates = [preferred, "pdflatex", "xelatex", "lualatex", "tectonic"]
    seen: set[str] = set()
    for name in candidates:
        if not name or name in seen:
            continue
        seen.add(name)
        found = shutil.which(name)
        if found:
            return found
        for win_dir in (
            r"C:\Program Files\MiKTeX\miktex\bin\x64",
            r"C:\texlive\2026\bin\windows",
            r"C:\texlive\2025\bin\windows",
        ):
            exe = Path(win_dir) / f"{name}.exe"
            if exe.exists():
                return str(exe)
    raise RuntimeError(
        "No LaTeX compiler found (searched pdflatex, xelatex, lualatex, tectonic). "
        "Install MiKTeX or TeX Live."
    )


def compile_latex_to_pdf(
    tex_path_str: str,
    output_pdf_str: str = "",
    engine: str = "pdflatex",
    run_bibtex: bool = True,
    clean_aux: bool = True,
) -> dict[str, Any]:
    """Compila arquivo `.tex` para `.pdf` tratando BibTeX, referências cruzadas e extração de erros."""
    tex_path = Path(tex_path_str).expanduser().resolve()
    if not tex_path.exists():
        raise FileNotFoundError(f"LaTeX file not found: {tex_path}")

    compiler_bin = _find_latex_compiler(engine)
    compiler_name = Path(compiler_bin).stem.lower()
    tex_dir = tex_path.parent
    stem = tex_path.stem
    target_pdf = (
        Path(output_pdf_str).expanduser().resolve()
        if output_pdf_str
        else tex_dir / f"{stem}.pdf"
    )
    target_pdf.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="latex_build_") as build_dir_str:
        build_dir = Path(build_dir_str)

        if compiler_name == "tectonic":
            cmd = [compiler_bin, "--outdir", str(build_dir), str(tex_path)]
            proc = subprocess.run(cmd, cwd=str(tex_dir), capture_output=True, text=True, timeout=180)
            runs = [proc]
        else:
            base_cmd = [
                compiler_bin,
                "-interaction=nonstopmode",
                "-halt-on-error",
                "-file-line-error",
                f"-output-directory={build_dir}",
            ]
            # No MiKTeX Windows, permite auto-instalação silenciosa de pacotes CTAN ausentes
            if "miktex" in compiler_bin.lower():
                base_cmd.insert(1, "--enable-installer")

            r1 = subprocess.run(
                [*base_cmd, str(tex_path)],
                cwd=str(tex_dir),
                capture_output=True,
                text=True,
                errors="replace",
                timeout=180,
            )
            runs = [r1]

            # Se usar arquivo .bib externo e o 1º passe teve sucesso, roda bibtex
            tex_clean = _COMMENT_RE.sub("", tex_path.read_text(encoding="utf-8", errors="replace"))
            has_ext_bib = bool(_BIBRESOURCE_RE.search(tex_clean))
            bibtex_bin = shutil.which("bibtex") or str(Path(compiler_bin).parent / "bibtex.exe")
            if r1.returncode == 0 and run_bibtex and has_ext_bib and Path(bibtex_bin).exists():
                for bib_file in tex_dir.glob("*.bib"):
                    shutil.copy2(bib_file, build_dir / bib_file.name)
                for bst_file in tex_dir.glob("*.bst"):
                    shutil.copy2(bst_file, build_dir / bst_file.name)
                subprocess.run(
                    [bibtex_bin, stem],
                    cwd=str(build_dir),
                    capture_output=True,
                    text=True,
                    errors="replace",
                    timeout=60,
                )
                runs.append(
                    subprocess.run(
                        [*base_cmd, str(tex_path)],
                        cwd=str(tex_dir),
                        capture_output=True,
                        text=True,
                        errors="replace",
                        timeout=180,
                    )
                )

            # 2º passe final para resolver \ref, \cite e numeração
            if runs[-1].returncode == 0:
                runs.append(
                    subprocess.run(
                        [*base_cmd, str(tex_path)],
                        cwd=str(tex_dir),
                        capture_output=True,
                        text=True,
                        errors="replace",
                        timeout=180,
                    )
                )

        built_pdf = build_dir / f"{stem}.pdf"
        log_file = build_dir / f"{stem}.log"
        log_txt = log_file.read_text(encoding="utf-8", errors="replace") if log_file.exists() else (
            runs[-1].stdout + "\n" + runs[-1].stderr
        )

        # Extrai linhas de erro e avisos relevantes (overfull/undefined citations)
        error_lines = [
            ln.strip()
            for ln in log_txt.splitlines()
            if ln.startswith("!") or re.match(r"^.*:\d+:\s+", ln)
        ]
        warning_lines = [
            ln.strip()
            for ln in log_txt.splitlines()
            if "LaTeX Warning:" in ln or "Citation `" in ln or "Reference `" in ln
        ]

        if runs[-1].returncode != 0 or not built_pdf.exists():
            return {
                "status": "compilation_failed",
                "compiler": compiler_bin,
                "return_code": runs[-1].returncode,
                "errors": error_lines[:25],
                "warnings": warning_lines[:20],
                "log_tail": "\n".join(log_txt.splitlines()[-40:]),
            }

        shutil.copy2(built_pdf, target_pdf)
        if not clean_aux:
            for aux in build_dir.iterdir():
                if aux.suffix.lower() in (".aux", ".log", ".bbl", ".blg", ".out", ".toc"):
                    shutil.copy2(aux, tex_dir / aux.name)

    return {
        "status": "compiled",
        "compiler": compiler_bin,
        "passes": len(runs),
        "pdf_path": str(target_pdf),
        "size_bytes": target_pdf.stat().st_size,
        "warnings": warning_lines[:15],
    }


def edit_latex_document(
    path: str,
    action: str,
    find: str = "",
    replace: str = "",
    use_regex: bool = False,
    section_selector: str = "",
    new_content: str = "",
    section_level: str = "section",
    package_name: str = "",
    package_options: str = "",
    bib_entry: str = "",
    bib_path: str = "",
    output_path: str = "",
) -> dict[str, Any]:
    """Edição cirúrgica de arquivos `.tex` e `.bib`."""
    src = Path(path).expanduser().resolve()
    if not src.exists():
        raise FileNotFoundError(f"File not found: {src}")
    dst = Path(output_path).expanduser().resolve() if output_path else src
    dst.parent.mkdir(parents=True, exist_ok=True)

    tex = src.read_text(encoding="utf-8")

    if action == "replace_text":
        if not find:
            raise ValueError("Provide `find` for action='replace_text'.")
        if section_selector:
            sec_info = inspect_latex(str(src), mode="read_section", section_selector=section_selector)
            lines = tex.splitlines(keepends=True)
            s_i, e_i = sec_info["start_line"] - 1, sec_info["end_line"]
            sub = "".join(lines[s_i:e_i])
            if use_regex:
                new_sub, n = re.subn(find, replace, sub, flags=re.MULTILINE)
            else:
                n = sub.count(find)
                new_sub = sub.replace(find, replace)
            updated = "".join(lines[:s_i]) + new_sub + "".join(lines[e_i:])
        else:
            if use_regex:
                updated, n = re.subn(find, replace, tex, flags=re.MULTILINE)
            else:
                n = tex.count(find)
                updated = tex.replace(find, replace)
        dst.write_text(updated, encoding="utf-8")
        return {"status": "updated", "action": action, "replacements": n, "output_path": str(dst)}

    if action == "update_section":
        sec_info = inspect_latex(str(src), mode="read_section", section_selector=section_selector)
        lines = tex.splitlines()
        s_i, e_i = sec_info["start_line"] - 1, sec_info["end_line"]
        # Se new_content não trouxer cabeçalho \section, preserva a linha de título original
        replacement_lines = new_content.splitlines()
        if not re.match(r"^\s*\\(?:part|chapter|section|subsection|subsubsection)", new_content.lstrip()):
            replacement_lines = [lines[s_i], *replacement_lines]
        final_lines = [*lines[:s_i], *replacement_lines, *lines[e_i:]]
        dst.write_text("\n".join(final_lines) + "\n", encoding="utf-8")
        return {"status": "updated", "action": action, "section": sec_info["title"], "output_path": str(dst)}

    if action == "insert_section":
        header = f"\\{section_level}{{{section_selector or 'New Section'}}}"
        block = f"\n{header}\n{new_content.strip()}\n"
        if r"\end{document}" in tex:
            idx = tex.rfind(r"\end{document}")
            updated = tex[:idx].rstrip() + "\n" + block + "\n\\end{document}\n"
        else:
            updated = tex.rstrip() + "\n" + block
        dst.write_text(updated, encoding="utf-8")
        return {"status": "inserted", "action": action, "header": header, "output_path": str(dst)}

    if action == "delete_section":
        sec_info = inspect_latex(str(src), mode="read_section", section_selector=section_selector)
        lines = tex.splitlines()
        s_i, e_i = sec_info["start_line"] - 1, sec_info["end_line"]
        final_lines = [*lines[:s_i], *lines[e_i:]]
        dst.write_text("\n".join(final_lines) + "\n", encoding="utf-8")
        return {"status": "deleted", "action": action, "deleted_section": sec_info["title"], "output_path": str(dst)}

    if action == "add_package":
        if not package_name:
            raise ValueError("Provide `package_name` for action='add_package'.")
        clean = _COMMENT_RE.sub("", tex)
        loaded = {
            p.strip() for m in _USEPACKAGE_RE.finditer(clean) for p in m.group(2).split(",")
        }
        if package_name in loaded:
            return {"status": "already_present", "package": package_name, "output_path": str(dst)}
        opt_str = f"[{package_options}]" if package_options else ""
        stmt = f"\\usepackage{opt_str}{{{package_name}}}\n"
        m_doc = re.search(r"\\begin\{document\}", tex)
        if not m_doc:
            raise ValueError("\\begin{document} not found in LaTeX file.")
        updated = tex[: m_doc.start()] + stmt + tex[m_doc.start() :]
        dst.write_text(updated, encoding="utf-8")
        return {"status": "added_package", "statement": stmt.strip(), "output_path": str(dst)}

    if action == "add_bib_entry":
        if not bib_entry.strip():
            raise ValueError("Provide `bib_entry` (BibTeX entry string, e.g. '@inproceedings{key, ...}').")
        target_bib = Path(bib_path).expanduser().resolve() if bib_path else src.with_suffix(".bib")
        existing_bib = target_bib.read_text(encoding="utf-8") if target_bib.exists() else ""
        key_m = _BIB_ENTRY_RE.search(bib_entry)
        entry_key = key_m.group(1) if key_m else ""
        if entry_key and re.search(rf"@\w+\s*\{{\s*{re.escape(entry_key)}\s*,", existing_bib):
            return {"status": "duplicate_skipped", "key": entry_key, "bib_path": str(target_bib)}
        target_bib.parent.mkdir(parents=True, exist_ok=True)
        target_bib.write_text(
            (existing_bib.rstrip() + "\n\n" + bib_entry.strip() + "\n").lstrip(),
            encoding="utf-8",
        )
        return {"status": "bib_entry_added", "key": entry_key, "bib_path": str(target_bib)}

    raise ValueError(f"Invalid action: {action}")
