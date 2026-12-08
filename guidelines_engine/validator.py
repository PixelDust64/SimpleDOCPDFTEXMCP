"""
Document-Specific Guidelines Router, Rule Validators, and LLM Prompt-Injection Builder.

Implements specialized validation logic for:
1. Technical Reports (`technical_report`) — Temporal consistency & past-fact vs. future-plan separation.
2. Scientific Papers (`scientific_paper`) — Objective tone, subjective scale detection, first-person penalty.
3. Book Chapters / Fiction (`book_chapter`) — Narrative timeline, POV knowledge isolation, anti-spoiler/anachronism.
4. User Manuals / Step-by-Step Guides (`user_manual`) — Imperative action verbs, short sentences, simple conditionals.
5. Screenplays / Scripts (`screenplay`) — Show don't tell; flags unfilmable internal states in action lines.
(+ Any custom document types added by the user in `guidelines_config.yaml`!)
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pymupdf as fitz

from docx_mcp.document import DocxDocument
from docx_mcp.document.base import W14, W

from .config import load_guidelines_config
from .frequency import compile_term_regex, run_frequency_analysis, split_sentences

DOC_TYPE_ALIASES: dict[str, str] = {
    "report": "technical_report",
    "tech_report": "technical_report",
    "technical_reports": "technical_report",
    "paper": "scientific_paper",
    "scientific_papers": "scientific_paper",
    "academic_paper": "scientific_paper",
    "ieee": "scientific_paper",
    "article": "scientific_paper",
    "fiction": "book_chapter",
    "novel": "book_chapter",
    "book": "book_chapter",
    "book_chapters": "book_chapter",
    "manual": "user_manual",
    "guide": "user_manual",
    "user_manuals": "user_manual",
    "howto": "user_manual",
    "script": "screenplay",
    "screenplays": "screenplay",
}


@dataclass
class ParagraphUnit:
    unit_id: str
    text: str


# ============================================================================
# Document Loader (.docx, .pdf, .md, .txt, or raw text)
# ============================================================================


def extract_document_units(
    path: str = "",
    raw_text: str = "",
) -> tuple[list[ParagraphUnit], dict[str, str], Path | None]:
    """Extrai unidades indexadas (com `[para_id]`, `[Page N]` ou `[P#]`) e metadados do documento."""
    if raw_text and not path:
        units = [
            ParagraphUnit(unit_id=f"P{idx + 1}", text=chunk.strip())
            for idx, chunk in enumerate(re.split(r"\r?\n\s*\r?\n", raw_text))
            if chunk.strip()
        ]
        if not units and raw_text.strip():
            units = [ParagraphUnit(unit_id="P1", text=raw_text.strip())]
        return units, {}, None

    file_path = Path(path).expanduser().resolve()
    if not file_path.exists():
        raise FileNotFoundError(f"File not found: {file_path}")

    ext = file_path.suffix.lower()
    metadata: dict[str, str] = {"filename": file_path.name}

    if ext == ".docx":
        doc = DocxDocument(str(file_path))
        doc.open()
        try:
            props = doc.get_properties()
            for k, v in props.items():
                if v:
                    metadata[k] = str(v)
            root = doc._require("word/document.xml")
            body = root.find(f"{W}body")
            units = []
            for p in (body if body is not None else root).iter(f"{W}p"):
                txt = doc._text(p).strip()
                if txt:
                    pid = p.get(f"{W14}paraId", "")
                    units.append(ParagraphUnit(unit_id=pid or f"P{len(units) + 1}", text=txt))
            return units, metadata, file_path
        finally:
            doc.close()

    if ext == ".pdf":
        units = []
        with fitz.open(str(file_path)) as pdf:
            for k, v in (pdf.metadata or {}).items():
                if v:
                    metadata[k] = str(v)
            for p_idx, page in enumerate(pdf):
                page_txt = page.get_text("text").strip()
                for b_idx, block in enumerate(re.split(r"\n\s*\n", page_txt)):
                    b_clean = block.strip()
                    if b_clean:
                        units.append(
                            ParagraphUnit(unit_id=f"Page{p_idx + 1}-B{b_idx + 1}", text=b_clean)
                        )
        return units, metadata, file_path

    if ext == ".tex":
        from latex_engine import strip_latex_to_prose

        raw_tex = file_path.read_text(encoding="utf-8", errors="replace")
        dc_m = re.search(r"\\documentclass(?:\[[^\]]*\])?\{([^}]+)\}", raw_tex)
        if dc_m:
            dc_name = dc_m.group(1).strip().lower()
            if "ieee" in dc_name or dc_name in ("article", "acmart", "llncs"):
                metadata["category"] = "scientific"
            elif dc_name == "book":
                metadata["category"] = "book"
            elif dc_name == "report":
                metadata["category"] = "technical report"
        m_begin = re.search(r"\\begin\{document\}", raw_tex)
        m_end = re.search(r"\\end\{document\}", raw_tex)
        start_offset_lines = raw_tex.count("\n", 0, m_begin.end()) if m_begin else 0
        body_slice = (
            raw_tex[m_begin.end() : m_end.start() if m_end else len(raw_tex)]
            if m_begin
            else raw_tex
        )
        units = []
        cursor = 0
        for chunk in re.split(r"(\r?\n\s*\r?\n)", body_slice):
            if not chunk.strip() or re.fullmatch(r"\s+", chunk):
                cursor += len(chunk)
                continue
            line_no = start_offset_lines + body_slice.count("\n", 0, cursor) + 1
            cursor += len(chunk)
            prose_chunk = strip_latex_to_prose(chunk)
            if prose_chunk and len(prose_chunk.split()) >= 2:
                units.append(ParagraphUnit(unit_id=f"Line{line_no}", text=prose_chunk))
        return units, metadata, file_path

    # Texto puro / Markdown / Fountain screenplay
    content = file_path.read_text(encoding="utf-8")
    units = [
        ParagraphUnit(unit_id=f"Block{idx + 1}", text=chunk.strip())
        for idx, chunk in enumerate(re.split(r"\r?\n\s*\r?\n", content))
        if chunk.strip()
    ]
    return units, metadata, file_path


# ============================================================================
# Document Type Auto-Detection & Routing
# ============================================================================


def detect_document_type(
    units: list[ParagraphUnit],
    metadata: dict[str, str],
    explicit_doc_type: str,
    available_types: dict[str, Any],
) -> tuple[str, str]:
    """
    Identifica o tipo de documento por:
    1. Parâmetro explícito do usuário (`explicit_doc_type`),
    2. Metadados do arquivo (`subject`, `keywords`, `title`, `category`),
    3. Heurísticas estruturais no texto.
    Retorna `(resolved_doc_type, detection_source)`.
    """
    req = explicit_doc_type.strip().lower()
    if req and req != "auto":
        normalized = DOC_TYPE_ALIASES.get(req, req)
        if normalized in available_types:
            return normalized, "explicit_user_input"
        raise ValueError(
            f"Unknown doc_type '{explicit_doc_type}'. Available profiles: {list(available_types)}"
        )

    meta_blob = " ".join(metadata.values()).lower()
    for candidate, alias_target in {
        "screenplay": "screenplay",
        "script": "screenplay",
        "manual": "user_manual",
        "step-by-step": "user_manual",
        "scientific": "scientific_paper",
        "ieee": "scientific_paper",
        "manuscript": "scientific_paper",
        "technical report": "technical_report",
        "fiction": "book_chapter",
        "novel": "book_chapter",
        "chapter": "book_chapter",
    }.items():
        if candidate in meta_blob and alias_target in available_types:
            return alias_target, f"document_metadata ({candidate})"

    full_text = "\n".join(u.text for u in units[:80])
    lower_text = full_text.lower()

    # 1. Screenplay: INT. / EXT. sluglines
    if re.search(r"(?m)^\s*(?:INT\.|EXT\.|INT\./EXT\.)\s+[A-Z0-9]", full_text):
        return "screenplay", "heuristic (INT./EXT. scene headings)"

    # 2. Scientific Paper: Abstract + References / Index Terms / numbered citations [1]
    if ("abstract" in lower_text) and (
        "references" in lower_text
        or "index terms" in lower_text
        or bool(re.search(r"\[\d+\]", full_text))
    ):
        return "scientific_paper", "heuristic (Abstract + academic citations/references)"

    # 3. User Manual: procedural steps / imperative headers
    if re.search(r"(?i)\b(?:step\s+\d+|prerequisites|installation|troubleshooting)\b", full_text):
        return "user_manual", "heuristic (procedural steps / manual headings)"

    # 4. Book Chapter / Fiction: Chapter heading or high dialogue quote density
    quote_matches = len(re.findall(r"[\"“][^\"”]{8,120}[\"”]", full_text))
    if re.search(r"(?im)^\s*(?:chapter|prologue|epilogue)\s+(?:\d+|[ivxlc]+|\w+)\b", full_text) or (
        quote_matches >= 4
    ):
        return "book_chapter", "heuristic (narrative chapter / dialogue structure)"

    # 5. Default fallback: Technical Report
    return "technical_report", "heuristic_default (technical_report)"


# ============================================================================
# 5 Specialized Document-Type Validators
# ============================================================================


def _validate_technical_report(
    units: list[ParagraphUnit], rules: dict[str, Any]
) -> list[dict[str, Any]]:
    violations: list[dict[str, Any]] = []
    if not rules.get("detect_mixed_tense_paragraphs", True):
        return violations

    past_markers = rules.get("past_action_markers", [])
    future_markers = rules.get("future_planning_markers", [])
    past_pats = [(m, compile_term_regex(m)) for m in past_markers]
    future_pats = [(m, compile_term_regex(m)) for m in future_markers]

    for u in units:
        if len(u.text.split()) < 10:
            continue
        found_past = [m for m, p in past_pats if p.search(u.text)]
        found_future = [m for m, p in future_pats if p.search(u.text)]
        if found_past and found_future:
            violations.append(
                {
                    "rule": "temporal_consistency_tense_shift",
                    "severity": "high",
                    "location": u.unit_id,
                    "past_markers": found_past[:4],
                    "future_markers": found_future[:4],
                    "excerpt": u.text[:220] + ("..." if len(u.text) > 220 else ""),
                    "recommendation": (
                        "Split completed fact-reporting (past actions) from future planning or "
                        "hypotheses into separate sections or dedicated paragraphs."
                    ),
                }
            )
    return violations


def _validate_scientific_paper(
    units: list[ParagraphUnit], rules: dict[str, Any], total_words: int
) -> list[dict[str, Any]]:
    violations: list[dict[str, Any]] = []

    # 1. Subjective scale terms
    subj_map: dict[str, str] = rules.get("subjective_scale_terms", {}) or {}
    for term, replacement_hint in subj_map.items():
        pat = compile_term_regex(term)
        for u in units:
            if pat.search(u.text):
                violations.append(
                    {
                        "rule": "subjective_scale_language",
                        "severity": "medium",
                        "location": u.unit_id,
                        "flagged_term": term,
                        "excerpt": u.text[:200] + ("..." if len(u.text) > 200 else ""),
                        "recommendation": f"Avoid subjective scale '{term}'; {replacement_hint}.",
                    }
                )

    # 2. Anecdotal phrasing
    for phrase in rules.get("anecdotal_phrases", []) or []:
        pat = compile_term_regex(phrase)
        for u in units:
            if pat.search(u.text):
                violations.append(
                    {
                        "rule": "anecdotal_phrasing",
                        "severity": "high",
                        "location": u.unit_id,
                        "flagged_term": phrase,
                        "excerpt": u.text[:200] + ("..." if len(u.text) > 200 else ""),
                        "recommendation": f"Eliminate anecdotal phrase '{phrase}'; rely on empirical evidence.",
                    }
                )

    # 3. High penalty on first-person pronouns
    if rules.get("penalize_first_person", True) and total_words > 0:
        pronouns = rules.get("first_person_pronouns", ["I", "me", "my", "we", "us", "our"])
        max_rate = float(rules.get("first_person_max_per_1000_words", 1.5))
        counts_by_pronoun: dict[str, int] = {}
        locations: list[str] = []
        for pr in pronouns:
            pat = compile_term_regex(pr)
            c = 0
            for u in units:
                hits = len(pat.findall(u.text))
                if hits:
                    c += hits
                    if u.unit_id not in locations:
                        locations.append(u.unit_id)
            if c:
                counts_by_pronoun[pr] = c

        total_fp = sum(counts_by_pronoun.values())
        fp_rate = round((total_fp / total_words) * 1000.0, 2)
        has_singular = any(p in counts_by_pronoun for p in ("I", "me", "my", "mine"))
        if has_singular or fp_rate > max_rate:
            violations.append(
                {
                    "rule": "first_person_pronoun_penalty",
                    "severity": "high",
                    "location": ", ".join(locations[:8]) + ("..." if len(locations) > 8 else ""),
                    "counts": counts_by_pronoun,
                    "per_1000_words": fp_rate,
                    "max_per_1000_words": max_rate,
                    "recommendation": (
                        "First-person pronoun usage exceeds academic threshold. Prefer passive or "
                        "subject-led constructions (e.g., 'The experiment evaluates...', 'Results indicate...') "
                        "or adjust `first_person_max_per_1000_words` in guidelines_config.yaml."
                    ),
                }
            )
    return violations


def _validate_book_chapter(
    units: list[ParagraphUnit], rules: dict[str, Any]
) -> list[dict[str, Any]]:
    violations: list[dict[str, Any]] = []

    for marker in rules.get("foreshadowing_and_spoiler_markers", []) or []:
        pat = compile_term_regex(marker)
        for u in units:
            if pat.search(u.text):
                violations.append(
                    {
                        "rule": "narrative_spoiler_or_foreshadowing_leak",
                        "severity": "high",
                        "location": u.unit_id,
                        "flagged_term": marker,
                        "excerpt": u.text[:200] + ("..." if len(u.text) > 200 else ""),
                        "recommendation": (
                            f"Omniscient/foreshadowing phrase '{marker}' leaks future timeline knowledge. "
                            "Verify POV character knowledge isolation unless foreshadowing is intentional."
                        ),
                    }
                )

    for term in rules.get("anachronism_watchlist", []) or []:
        pat = compile_term_regex(term)
        for u in units:
            if pat.search(u.text):
                violations.append(
                    {
                        "rule": "potential_anachronism",
                        "severity": "medium",
                        "location": u.unit_id,
                        "flagged_term": term,
                        "excerpt": u.text[:200] + ("..." if len(u.text) > 200 else ""),
                        "recommendation": f"Verify whether modern term '{term}' fits the narrative era/world.",
                    }
                )
    return violations


def _validate_user_manual(
    units: list[ParagraphUnit], rules: dict[str, Any]
) -> list[dict[str, Any]]:
    violations: list[dict[str, Any]] = []
    max_words = int(rules.get("max_sentence_words", 20))
    action_verbs = {v.lower() for v in (rules.get("action_verbs") or [])}
    weak_openings = [compile_term_regex(w) for w in (rules.get("weak_non_imperative_openings") or [])]
    conditionals = [
        (c, compile_term_regex(c)) for c in (rules.get("complex_conditionals") or [])
    ]

    step_prefix_re = re.compile(r"^(?:step\s+\d+[:.)-]?\s*|\d+[.)]\s*|[-*•]\s+)", re.IGNORECASE)

    for u in units:
        # 1. Complex conditionals
        for cond_str, cond_pat in conditionals:
            if cond_pat.search(u.text):
                violations.append(
                    {
                        "rule": "complex_conditional_sentence",
                        "severity": "medium",
                        "location": u.unit_id,
                        "flagged_term": cond_str,
                        "excerpt": u.text[:200],
                        "recommendation": "Simplify conditional to 'If [clear condition], [action verb]...'.",
                    }
                )

        # 2. Weak non-imperative openings
        for w_pat in weak_openings:
            m = w_pat.search(u.text)
            if m:
                violations.append(
                    {
                        "rule": "non_imperative_guidance",
                        "severity": "medium",
                        "location": u.unit_id,
                        "flagged_term": m.group(0),
                        "excerpt": u.text[:200],
                        "recommendation": "Replace passive/advisory phrasing with a direct imperative verb (e.g., 'Click...', 'Connect...').",
                    }
                )
                break

        # 3. Step leading verb check + sentence length check
        for sent in split_sentences(u.text):
            words = re.findall(r"[A-Za-z0-9']+", sent)
            if len(words) > max_words:
                violations.append(
                    {
                        "rule": "sentence_too_long",
                        "severity": "medium",
                        "location": u.unit_id,
                        "word_count": len(words),
                        "max_sentence_words": max_words,
                        "excerpt": sent[:200] + ("..." if len(sent) > 200 else ""),
                        "recommendation": f"Split or tighten sentence ({len(words)} words > {max_words}-word manual limit).",
                    }
                )

        if rules.get("require_imperative_in_steps", True) and step_prefix_re.match(u.text):
            stripped = step_prefix_re.sub("", u.text).strip()
            first_word_match = re.match(r"^([A-Za-z]+)", stripped)
            if first_word_match:
                first_w = first_word_match.group(1).lower()
                if action_verbs and first_w not in action_verbs and first_w != "if":
                    violations.append(
                        {
                            "rule": "step_missing_leading_action_verb",
                            "severity": "low",
                            "location": u.unit_id,
                            "first_word": first_word_match.group(1),
                            "excerpt": u.text[:180],
                            "recommendation": "Start step instructions directly with an imperative action verb (e.g., 'Click', 'Run', 'Connect').",
                        }
                    )
    return violations


def _validate_screenplay(
    units: list[ParagraphUnit], rules: dict[str, Any]
) -> list[dict[str, Any]]:
    violations: list[dict[str, Any]] = []
    if not rules.get("check_unfilmable_action_lines", True):
        return violations

    unfilmable = [
        (term, compile_term_regex(term))
        for term in (rules.get("unfilmable_internal_verbs") or [])
    ]
    slugline_re = re.compile(r"^\s*(?:INT\.|EXT\.|INT\./EXT\.|I/E\.)\s+", re.IGNORECASE)
    transition_re = re.compile(r"^\s*[A-Z\s]+TO:\s*$")

    # Classify lines inside blocks so character dialogue isn't falsely flagged as action lines
    for u in units:
        lines = [ln.strip() for ln in u.text.splitlines() if ln.strip()]
        expecting_dialogue = False
        for ln in lines:
            if slugline_re.match(ln) or transition_re.match(ln):
                expecting_dialogue = False
                continue
            # Character cue: short uppercase line (not ending with period)
            if (
                len(ln) <= 40
                and ln == ln.upper()
                and re.search(r"[A-Z]", ln)
                and not ln.endswith(".")
            ):
                expecting_dialogue = True
                continue
            if ln.startswith("(") and ln.endswith(")"):
                continue
            if expecting_dialogue:
                # Dialogue line spoken by character — internal verbs ("I think...") are allowed!
                expecting_dialogue = False
                continue

            # Action line! Must only describe visible/audible action.
            for term, pat in unfilmable:
                if pat.search(ln):
                    violations.append(
                        {
                            "rule": "unfilmable_internal_state_in_action_line",
                            "severity": "high",
                            "location": u.unit_id,
                            "flagged_term": term,
                            "excerpt": ln[:200],
                            "recommendation": (
                                f"Show, don't tell: '{term}' describes an unfilmable internal state. "
                                "Rewrite using strictly visible physical action or audible dialogue/sound."
                            ),
                        }
                    )
    return violations


# ============================================================================
# Main Orchestrator & LLM Prompt Injection Builder
# ============================================================================


def build_llm_prompt_injection(
    doc_type: str,
    doc_profile: dict[str, Any],
    detection_source: str,
    advisory_message: str,
    config_paths: list[str],
    freq_report: dict[str, Any],
    violations: list[dict[str, Any]],
) -> str:
    """Gera o bloco estruturado de diretrizes e métricas pronto para injetar no contexto do LLM."""
    label = doc_profile.get("label", doc_type)
    guideline = doc_profile.get("guideline", "")
    instructions = doc_profile.get("llm_instructions", []) or []
    rules = doc_profile.get("rules", {}) or {}

    lines = [
        "<DOCUMENT_GUIDELINES_AND_STYLE_REPORT>",
        f"USER CUSTOMIZATION NOTICE: {advisory_message}",
        f"Active Config File(s): {', '.join(config_paths)}",
        "",
        f"## 1. Active Document Profile: {label} (`{doc_type}`, source: {detection_source})",
        f"- **Core Guideline:** {guideline}",
    ]
    for inst in instructions:
        lines.append(f"- **Directive:** {inst}")

    if doc_type == "book_chapter" and rules.get("enforce_pov_verification_prompt", True):
        pov_q = rules.get(
            "pov_verification_question",
            "Does the POV character know this information at this specific point in the timeline?",
        )
        lines.append(f"- **MANDATORY POV CHECK:** Ask before every paragraph edit: \"{pov_q}\"")

    stats = freq_report["statistics"]
    lines.extend(
        [
            "",
            "## 2. Word/Phrase Frequency & Statistical Baseline",
            (
                f"- Words: {stats['total_words']} | Sentences: {stats['total_sentences']} "
                f"| Avg Sentence Length: {stats['avg_sentence_words']} words "
                f"| Lexical Diversity (TTR): {stats['lexical_diversity_ttr']}"
            ),
        ]
    )

    overused = freq_report.get("overused_alerts", [])
    if overused:
        lines.append("- **Overused Word/Phrase Alerts (Reduce during editing):**")
        for al in overused:
            lines.append(
                f"  * `{al['term']}` [{al['severity'].upper()}]: {al['count']} hits "
                f"({al['per_1000_words']}/1k words > max {al['max_per_1000_words']}/1k) — {al['suggestion']}"
            )
    else:
        lines.append("- **Overused Word/Phrase Alerts:** None (all watched pronouns/auxiliaries within limits).")

    ngrams_rep = freq_report.get("repeated_ngrams_nltk", [])
    if ngrams_rep:
        top_ng = ", ".join(f"\"{g['phrase']}\" ({g['count']}x)" for g in ngrams_rep[:5])
        lines.append(f"- **Repeated Phrases (NLTK n-grams):** {top_ng}")

    lines.append("")
    lines.append(f"## 3. Document-Specific Consistency Findings ({len(violations)} issue(s))")
    if violations:
        for v in violations[:15]:
            flagged = f" (`{v['flagged_term']}`)" if "flagged_term" in v else ""
            lines.append(
                f"- **[{v['location']}] `{v['rule']}` ({v['severity'].upper()}){flagged}:** {v['recommendation']}"
            )
        if len(violations) > 15:
            lines.append(f"- ... plus {len(violations) - 15} additional findings in the structured JSON report.")
    else:
        lines.append("- No structural/style rule violations detected under current configuration.")

    lines.append("</DOCUMENT_GUIDELINES_AND_STYLE_REPORT>")
    return "\n".join(lines)


def analyze_document_guidelines(
    path: str = "",
    raw_text: str = "",
    doc_type: str = "auto",
    custom_config_path: str = "",
    frequency_only: bool = False,
) -> dict[str, Any]:
    """Executa o pipeline completo: extração -> roteamento de tipo -> Frequency Checker -> Validador -> Prompt Injection."""
    units, metadata, resolved_file = extract_document_units(path=path, raw_text=raw_text)
    config, loaded_paths = load_guidelines_config(
        custom_config_path=custom_config_path, document_path=resolved_file
    )
    advisory = config.get("advisory_message", "")
    doc_types_map: dict[str, Any] = config.get("document_types", {}) or {}

    resolved_type, detection_source = detect_document_type(
        units=units,
        metadata=metadata,
        explicit_doc_type=doc_type,
        available_types=doc_types_map,
    )

    full_text = "\n\n".join(u.text for u in units)
    freq_report = run_frequency_analysis(
        text=full_text,
        config=config,
        doc_type="" if frequency_only else resolved_type,
    )

    if frequency_only:
        return {
            "advisory_message": advisory,
            "active_config_paths": loaded_paths,
            "frequency_report": freq_report,
        }

    doc_profile = doc_types_map.get(resolved_type, {})
    violations: list[dict[str, Any]] = []

    if doc_profile.get("enabled", True):
        rules = doc_profile.get("rules", {}) or {}
        if resolved_type == "technical_report":
            violations = _validate_technical_report(units, rules)
        elif resolved_type == "scientific_paper":
            violations = _validate_scientific_paper(
                units, rules, freq_report["statistics"]["total_words"]
            )
        elif resolved_type == "book_chapter":
            violations = _validate_book_chapter(units, rules)
        elif resolved_type == "user_manual":
            violations = _validate_user_manual(units, rules)
        elif resolved_type == "screenplay":
            violations = _validate_screenplay(units, rules)

    prompt_injection = build_llm_prompt_injection(
        doc_type=resolved_type,
        doc_profile=doc_profile,
        detection_source=detection_source,
        advisory_message=advisory,
        config_paths=loaded_paths,
        freq_report=freq_report,
        violations=violations,
    )

    return {
        "advisory_message": advisory,
        "active_config_paths": loaded_paths,
        "document": {
            "path": str(resolved_file) if resolved_file else "<raw_text>",
            "detected_doc_type": resolved_type,
            "label": doc_profile.get("label", resolved_type),
            "detection_source": detection_source,
            "units_analyzed": len(units),
        },
        "frequency_report": freq_report,
        "guideline_violations_count": len(violations),
        "guideline_violations": violations,
        "llm_prompt_injection": prompt_injection,
    }
