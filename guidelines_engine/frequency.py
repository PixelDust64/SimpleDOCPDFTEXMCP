"""
Word & Phrase Frequency Checker combining:
- Boundary-aware Regex matching (contractions, pronouns, multi-word filler phrases)
- NLTK tokenization, FreqDist lexical metrics, and repeated n-gram detection
- Optional Vale CLI prose-linter bridge (when `vale` is installed on PATH)
"""

from __future__ import annotations

import json
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any

from nltk.probability import FreqDist
from nltk.tokenize import RegexpTokenizer
from nltk.util import ngrams

# Tokenizador rápido do NLTK (sem necessidade de download de corpora externos em runtime)
_WORD_TOKENIZER = RegexpTokenizer(r"[A-Za-z0-9]+(?:'[A-Za-z]+)?")
_SENTENCE_SPLIT_RE = re.compile(r"(?<=[.!?])\s+(?=[A-Z0-9\"'“(\[])")

# Stopwords triviais ignoradas apenas ao listar n-gramas repetidos de conteúdo
_TRIVIAL_STOPWORDS = frozenset(
    {
        "the",
        "a",
        "an",
        "of",
        "to",
        "in",
        "for",
        "on",
        "at",
        "by",
        "with",
        "from",
        "and",
        "or",
        "is",
        "are",
        "was",
        "were",
        "be",
        "been",
        "as",
        "that",
        "this",
        "it",
        "its",
    }
)


def split_sentences(text: str) -> list[str]:
    cleaned = re.sub(r"\s+", " ", text).strip()
    if not cleaned:
        return []
    return [s.strip() for s in _SENTENCE_SPLIT_RE.split(cleaned) if s.strip()]


def compile_term_regex(term: str) -> re.Pattern[str]:
    """
    Compila regex com word-boundary para palavras simples, contrações ('won't') e expressões ('in order to').
    Para 'I', mantém case-sensitive e ignora numerais romanos IEEE ('I. INTRODUCTION', 'Table I') e iniciais ('I. Stoica').
    """
    stripped = term.strip()
    if stripped == "I":
        return re.compile(
            r"(?<!Table\s)(?<!TABLE\s)(?<!Part\s)(?<!Section\s)(?<!Phase\s)(?<!Appendix\s)"
            r"(?<![A-Za-z0-9'])I(?![A-Za-z0-9'\.])"
        )
    escaped = re.escape(stripped).replace(r"\ ", r"\s+")
    pattern = rf"(?<![A-Za-z0-9']){escaped}(?![A-Za-z0-9'])"
    return re.compile(pattern, re.IGNORECASE)


def _run_vale_optional(text: str) -> list[dict[str, Any]]:
    """Executa o linter externo Vale (se instalado no sistema) e retorna alertas."""
    vale_bin = shutil.which("vale")
    if not vale_bin:
        return []
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp_file = Path(tmpdir) / "draft.md"
        tmp_file.write_text(text, encoding="utf-8")
        proc = subprocess.run(
            [vale_bin, "--output=JSON", str(tmp_file)],
            capture_output=True,
            text=True,
            timeout=15,
            check=False,
        )
        if not proc.stdout.strip():
            return []
        try:
            parsed = json.loads(proc.stdout)
        except json.JSONDecodeError:
            return []
        alerts: list[dict[str, Any]] = []
        for file_alerts in parsed.values():
            for item in file_alerts[:25]:
                alerts.append(
                    {
                        "check": item.get("Check", ""),
                        "severity": item.get("Severity", "suggestion"),
                        "line": item.get("Line", 0),
                        "match": item.get("Match", ""),
                        "message": item.get("Message", ""),
                    }
                )
        return alerts


def run_frequency_analysis(
    text: str,
    config: dict[str, Any],
    doc_type: str = "",
) -> dict[str, Any]:
    """
    Executa contagem estatística (Regex + NLTK FreqDist/ngrams + Vale opcional)
    comparando com `global_frequency.watched_terms` e `frequency_overrides` do tipo de documento.
    """
    tokens = _WORD_TOKENIZER.tokenize(text)
    total_words = len(tokens)
    sentences = split_sentences(text)
    total_sentences = len(sentences)
    avg_sentence_words = round(total_words / total_sentences, 2) if total_sentences else 0.0

    lower_tokens = [t.lower() for t in tokens]
    freq_dist = FreqDist(lower_tokens)
    lexical_diversity = round(len(freq_dist) / total_words, 3) if total_words else 0.0

    global_cfg = config.get("global_frequency", {})
    watched_terms: dict[str, dict[str, Any]] = global_cfg.get("watched_terms", {})
    doc_cfg = config.get("document_types", {}).get(doc_type, {})
    overrides: dict[str, float] = doc_cfg.get("frequency_overrides", {}) or {}

    alerts: list[dict[str, Any]] = []
    term_metrics: list[dict[str, Any]] = []

    for term, spec in watched_terms.items():
        if not isinstance(spec, dict):
            continue
        pat = compile_term_regex(term)
        matches = list(pat.finditer(text))
        count = len(matches)
        rate_per_1k = round((count / total_words) * 1000.0, 2) if total_words else 0.0
        threshold = float(overrides.get(term, spec.get("max_per_1000_words", 5.0)))
        exceeded = count > 0 and rate_per_1k > threshold

        entry = {
            "term": term,
            "category": spec.get("category", "watched"),
            "count": count,
            "per_1000_words": rate_per_1k,
            "max_per_1000_words": threshold,
            "exceeded": exceeded,
            "suggestion": spec.get("suggestion", ""),
        }
        term_metrics.append(entry)
        if exceeded:
            severity = "high" if (threshold == 0.0 or rate_per_1k >= threshold * 2.0) else "medium"
            alerts.append({**entry, "severity": severity})

    # NLTK Repeated Bigrams & Trigrams (identifica vícios de repetição no texto)
    linter_cfg = config.get("linter_integrations", {})
    repeated_phrases: list[dict[str, Any]] = []
    if linter_cfg.get("enable_nltk_ngrams", True) and len(lower_tokens) >= 10:
        min_count = int(linter_cfg.get("repeated_ngram_min_count", 4))
        alpha_tokens = [t for t in lower_tokens if len(t) > 1 and not t.isdigit()]
        for n_size in (3, 2):
            gram_dist = FreqDist(ngrams(alpha_tokens, n_size))
            for gram, cnt in gram_dist.most_common(12):
                if cnt < min_count:
                    break
                if all(w in _TRIVIAL_STOPWORDS for w in gram):
                    continue
                phrase = " ".join(gram)
                # Evita duplicar bigrama já contido em trigrama reportado
                if any(phrase in existing["phrase"] for existing in repeated_phrases):
                    continue
                repeated_phrases.append({"phrase": phrase, "n": n_size, "count": cnt})

    vale_alerts: list[dict[str, Any]] = []
    if linter_cfg.get("enable_vale_if_installed", True):
        vale_alerts = _run_vale_optional(text)

    alerts.sort(key=lambda x: (0 if x["severity"] == "high" else 1, -x["per_1000_words"]))

    return {
        "statistics": {
            "total_words": total_words,
            "unique_words": len(freq_dist),
            "lexical_diversity_ttr": lexical_diversity,
            "total_sentences": total_sentences,
            "avg_sentence_words": avg_sentence_words,
        },
        "overused_alerts": alerts,
        "watched_terms_summary": [m for m in term_metrics if m["count"] > 0],
        "repeated_ngrams_nltk": repeated_phrases[:10],
        "vale_linter_installed": shutil.which("vale") is not None,
        "vale_alerts": vale_alerts,
    }
