#!/usr/bin/env python3
"""
humanizer_engine.py — v4.2
==========================

Single-file humanization engine. Deterministic passes need no dependencies;
LLM stages need only an OpenAI-compatible client; detector adapters need
`requests` (pip install requests).

===========================================================================
DETECTOR STACK (v4.2 — ZeroGPT added)
===========================================================================
FREE TIER (sufficient to reach the 20–30% band):
    SAPLING_API_KEY     → Sapling    (50k chars/day, 250k/month)  [PRIMARY]
    WINSTON_API_KEY     → Winston AI (2,000 free credits)         [SECONDARY]
    ZEROGPT_API_KEY     → ZeroGPT    (5 requests/min, free)       [OPTIONAL]

PAID / OPTIONAL:
    GPTZERO_API_KEY     → GPTZero    ($45/mo API plan)
    COPLEAKS_EMAIL + COPLEAKS_API_KEY → Copyleaks (paid; sandbox free)
    ORIGINALITY_API_KEY → Originality.ai ($0.01/100 words)

Always active:
    local_ai_score      (offline heuristic — no API, no key)

The loop optimizes the *maximum* across all active detectors (worst-case),
so adding a detector only ever makes the target harder.

===========================================================================
WHERE TO PASTE THE API KEYS — 3 OPTIONS
===========================================================================
1) Shell export (Linux/macOS):
       export SAPLING_API_KEY='sapling_...'
       export ZEROGPT_API_KEY='your_zg_key'
2) PowerShell (Windows):
       $env:SAPLING_API_KEY = "sapling_..."
       $env:ZEROGPT_API_KEY = "your_zg_key"
3) .env file next to this script:
       OPENROUTER_API_KEY=sk-or-v1-...
       SAPLING_API_KEY=sapling_...
       ZEROGPT_API_KEY=your_zg_key

NEVER paste keys into this file. NEVER commit them to git.

===========================================================================
DETECTION BANDS (2026 calibration)
===========================================================================
Deterministic-only (no API):                40–65%
+ one model family, 6 passes:               30–45%
+ two model families + Sapling loop:        25–35%
+ two families + Sapling + Winston/ZeroGPT: 20–30%
+ three families + 3-detector loop:         15–25%

Run `python humanizer_engine.py` for the self-test.
"""

import re
import random
import os
import time
from collections import Counter

try:
    import requests
except ImportError:
    requests = None


# ===========================================================================
# SECTION 1 — Data tables
# ===========================================================================

AI_CLICHE_MAP = {
    r"\bdelve into\b":                     "examine",
    r"\bdelving into\b":                   "examining",
    r"\bdelve(s|d)?\b":                    "examine",
    r"\btapestry of\b":                    "range of",
    r"\blandscape of\b":                   "field of",
    r"\bmultifaceted\b":                   "complex",
    r"\bin the realm of\b":                "in",
    r"\bit is worth noting that\b":        "",
    r"\bit is important to note that\b":   "",
    r"\bit should be noted that\b":        "",
    r"\bit is interesting to note that\b": "",
    r"\bplays a (crucial|pivotal|key) role\b": "is central",
    r"\bunderscores? the importance\b":    "highlights",
    r"\bunderscoring\b":                   "highlighting",
    r"\bunderscore(s|d)?\b":               "highlight",
    r"\bnavigate the complexities\b":      "address the challenges",
    r"\ba myriad of\b":                    "many",
    r"\bcutting[-\s]edge\b":               "advanced",
    r"\bgroundbreaking\b":                 "novel",
    r"\bgame[-\s]changing\b":              "significant",
    r"\bleverag(e|es|ed|ing)\b":           "use",
    r"\bsheds? light on\b":                "clarifies",
    r"\bholistic\b":                       "integrated",
    r"\bsynerg(y|ies|istic)\b":            "interaction",
    r"\bparadigm shift\b":                 "substantial change",
    r"\bseamlessly\b":                     "smoothly",
    r"\brobust framework\b":               "sound framework",
    r"\bpivotal\b":                        "key",
    r"\bin conclusion\b":                  "In summary",
    r"\bfoster(s|ed|ing)?\b":              "support",
    r"\bfacilitat(e|es|ed|ing)\b":         "enable",
}

CONNECTIVE_SIMPLIFICATION = {
    r"\bin order to\b":                    "to",
    r"\bdue to the fact that\b":           "because",
    r"\bowing to the fact that\b":         "because",
    r"\bdespite the fact that\b":          "although",
    r"\bin spite of the fact that\b":      "although",
    r"\bfor the purpose of\b":             "to",
    r"\bwith the exception of\b":          "except",
    r"\bin the event that\b":              "if",
    r"\bat this point in time\b":          "now",
    r"\bprior to\b":                       "before",
    r"\bsubsequent to\b":                  "after",
    r"\ba large number of\b":              "many",
    r"\ba number of\b":                    "several",
    r"\bthe majority of\b":                "most",
    r"\bin the near future\b":             "soon",
    r"\bwith regard to\b":                 "regarding",
    r"\bin terms of\b":                    "for",
    r"\bin the light of\b":                "given",
    r"\bwith respect to\b":                "regarding",
    r"\bin the case of\b":                 "for",
}

SYNONYM_ROTATION = {
    "demonstrate":    ["show", "reveal", "indicate", "exhibit"],
    "demonstrates":   ["shows", "reveals", "indicates", "exhibits"],
    "demonstrated":   ["showed", "revealed", "indicated", "exhibited"],
    "demonstrating":  ["showing", "revealing", "indicating", "exhibiting"],
    "utilize":        ["use", "employ"],
    "utilizes":       ["uses", "employs"],
    "utilized":       ["used", "employed"],
    "utilizing":      ["using", "employing"],
    "utilization":    ["use", "employment"],
    "exhibit":        ["show", "display", "present"],
    "exhibits":       ["shows", "displays", "presents"],
    "exhibited":      ["showed", "displayed", "presented"],
    "exhibiting":     ["showing", "displaying", "presenting"],
    "significant":    ["notable", "marked", "considerable", "appreciable"],
    "significantly":  ["notably", "markedly", "considerably"],
    "important":      ["central", "notable", "key"],
    "importantly":    ["notably", "crucially"],
    "crucial":        ["key", "central", "essential"],
    "comprehensive":  ["thorough", "extensive", "broad"],
    "novel":          ["new", "original"],
    "robust":         ["reliable", "sound", "resilient"],
    "vital":          ["essential", "necessary", "critical"],
    "effectively":    ["successfully", "efficiently"],
    "efficiently":    ["effectively", "readily"],
    "rapidly":        ["quickly", "swiftly"],
}

TRANSITION_ROTATION = {
    "However":     ["Yet", "In contrast", "Nevertheless"],
    "Moreover":    ["Further", "Also", "Beyond this"],
    "Furthermore": ["Further", "Also", "In addition"],
    "Additionally":["Also", "Beyond this", "Further"],
    "Thus":        ["Consequently", "As a result", "Hence"],
    "Therefore":   ["Consequently", "Hence", "As a result"],
    "In addition": ["Also", "Further", "Beyond this"],
    "Consequently":["As a result", "Thus", "Therefore"],
}
_TRANSITION_SET = set(TRANSITION_ROTATION.keys())

_CONTRACTION_MAP = {
    r"\bdo not\b": "don't", r"\bdoes not\b": "doesn't", r"\bdid not\b": "didn't",
    r"\bis not\b": "isn't", r"\bare not\b": "aren't", r"\bwas not\b": "wasn't",
    r"\bwere not\b": "weren't", r"\bhave not\b": "haven't", r"\bhas not\b": "hasn't",
    r"\bhad not\b": "hadn't", r"\bcannot\b": "can't", r"\bcould not\b": "couldn't",
    r"\bwill not\b": "won't", r"\bwould not\b": "wouldn't", r"\bshould not\b": "shouldn't",
    r"\bit is\b": "it's", r"\bthat is\b": "that's", r"\bthere is\b": "there's",
    r"\bthey are\b": "they're", r"\bwe are\b": "we're", r"\byou are\b": "you're",
    r"\bwe have\b": "we've", r"\bthey have\b": "they've",
    r"\bwould have\b": "would've", r"\bcould have\b": "could've", r"\bshould have\b": "should've",
}

_SAFE_SPLIT_MARKERS = ["; ", ", and ", ", but ", ", yet ", ", so ", ", for "]

_INDEP_CLAUSE_OPENER = re.compile(
    r"^(the|a|an|its|his|her|their|this|that|these|those|we|they|it|he|she|"
    r"there|numerous|each|every|many|some|both|most|few|several|no|our|I)\b",
    re.I,
)

_ABBREV = ("e.g.", "i.e.", "Fig.", "Figs.", "Eq.", "Ref.", "vs.", "et al.", "approx.")

_FIDELITY_STOPWORDS = {
    "the", "a", "an", "and", "or", "but", "in", "on", "at", "to", "for", "of",
    "is", "are", "was", "were", "be", "been", "being", "have", "has", "had",
    "do", "does", "did", "will", "would", "could", "should", "may", "might",
    "that", "this", "these", "those", "it", "its", "they", "them", "we", "our",
    "with", "by", "from", "as", "not", "no", "if", "then", "than", "also",
    "there", "their", "which", "when", "where", "what", "who", "how",
    "but", "so", "such", "some", "any", "all", "can", "into", "over", "under",
}


# ===========================================================================
# SECTION 2 — Sentence splitter + block guards
# ===========================================================================

def _split_sentences(text):
    if not text:
        return []
    protected = text
    for abbr in _ABBREV:
        protected = protected.replace(abbr, abbr.replace(".", "\u00a7"))
    parts = re.split(r'(?<=[.!?])\s+(?=[A-Z0-9\u201c"\u2018\'(])', protected)
    return [p.replace("\u00a7", ".") for p in parts if p.strip()]


def _is_protected_block(block):
    s = block.lstrip()
    return (s.startswith("|") or s.startswith("[FIGURE") or
            s.startswith("[TABLE") or "|---|---" in block)


# ===========================================================================
# SECTION 3 — Deterministic passes
# ===========================================================================

def de_cliche(text, level="Moderate"):
    if not text:
        return text
    out = text
    for pat, repl in AI_CLICHE_MAP.items():
        if level == "Light" and pat not in (
            r"\bdelve into\b", r"\btapestry of\b",
            r"\bit is worth noting that\b",
            r"\bplays a (crucial|pivotal|key) role\b",
        ):
            continue
        out = re.sub(pat, repl, out, flags=re.I)
    out = re.sub(r"[ \t]{2,}", " ", out)
    out = re.sub(r"\n +", "\n", out)
    out = re.sub(r" +([.,;:!?])", r"\1", out)
    return out


def simplify_connectives(text):
    if not text:
        return text
    out = text
    for pat, repl in CONNECTIVE_SIMPLIFICATION.items():
        out = re.sub(pat, repl, out, flags=re.I)
    out = re.sub(r"[ \t]{2,}", " ", out)
    out = re.sub(r"\n +", "\n", out)
    return out


def active_lexical_rotation(text, level="Moderate"):
    if not text or level == "Light":
        return text
    keys = list(SYNONYM_ROTATION.keys())
    pattern = re.compile(r"\b(" + "|".join(re.escape(k) for k in keys) + r")\b", re.I)
    counters = {}

    def replace_one(m):
        word = m.group(1)
        key = word.lower()
        alts = SYNONYM_ROTATION.get(key)
        if not alts:
            return word
        n = counters.get(key, 0) + 1
        counters[key] = n
        if n == 1:
            return word
        alt = alts[(n - 2) % len(alts)]
        if word[0].isupper():
            alt = alt[0].upper() + alt[1:]
        return alt

    return pattern.sub(replace_one, text)


def vary_transitions(text):
    if not text:
        return text
    paragraphs = re.split(r"(\n\s*\n)", text)
    out = []
    for block in paragraphs:
        if not block.strip() or _is_protected_block(block):
            out.append(block)
            continue
        sents = _split_sentences(block)
        prev_had = False
        rot_cache = {}
        new = []
        for s in sents:
            stripped = s.lstrip()
            first = stripped.split()[0].rstrip(",") if stripped else ""
            if first in _TRANSITION_SET and stripped.startswith(first + ","):
                if prev_had:
                    alts = TRANSITION_ROTATION[first]
                    idx = rot_cache.get(first, 0) % len(alts)
                    rot_cache[first] = idx + 1
                    s = alts[idx] + stripped[len(first):]
                prev_had = True
            else:
                prev_had = False
            new.append(s)
        out.append(" ".join(new))
    return "".join(out)


def inject_burstiness(text, level="Moderate"):
    if not text:
        return text
    threshold = {"Light": 50, "Moderate": 35, "Aggressive": 28}.get(level, 35)

    paragraphs = re.split(r"(\n\s*\n)", text)
    out_parts = []
    for block in paragraphs:
        if not block.strip() or re.fullmatch(r"\s+", block):
            out_parts.append(block)
            continue
        if _is_protected_block(block):
            out_parts.append(block)
            continue

        sents = _split_sentences(block)
        new_sents = []
        for s in sents:
            if len(s.split()) <= threshold:
                new_sents.append(s)
                continue
            split_done = False
            for marker in _SAFE_SPLIT_MARKERS:
                pos = s.find(marker)
                if pos < 0:
                    continue
                left = s[:pos].strip().rstrip(",;:")
                right = s[pos + len(marker):].strip()
                if not _INDEP_CLAUSE_OPENER.match(right):
                    continue
                if len(left.split()) < 4 or len(right.split()) < 4:
                    continue
                if marker in (", but ", ", yet "):
                    right = "However, " + right[0].lower() + right[1:]
                left = left + "."
                right = right[0].upper() + right[1:]
                if not right.endswith((".", "!", "?")):
                    right += "."
                new_sents.append(left)
                new_sents.append(right)
                split_done = True
                break
            if not split_done:
                new_sents.append(s)
        out_parts.append(" ".join(new_sents))
    return "".join(out_parts)


def inject_contractions(text, rate=0.35, seed=None):
    if not text:
        return text
    rng = random.Random(seed) if seed is not None else random
    out = text
    for pat, repl in _CONTRACTION_MAP.items():
        def _maybe(m, _r=repl):
            return _r if rng.random() < rate else m.group(0)
        out = re.sub(pat, _maybe, out, flags=re.I)
    return out


# ===========================================================================
# SECTION 4 — Diagnostics
# ===========================================================================

def humanization_diagnostics(text):
    if not text:
        return {"burstiness_cv": 0.0, "cliche_count": 0,
                "transition_stack_count": 0, "sentence_count": 0,
                "mean_length": 0.0, "cliche_hits": [],
                "connective_hits": 0}
    sents = _split_sentences(text)
    lens = [len(s.split()) for s in sents if s.strip()]
    if not lens:
        return {"burstiness_cv": 0.0, "cliche_count": 0,
                "transition_stack_count": 0, "sentence_count": 0,
                "mean_length": 0.0, "cliche_hits": [],
                "connective_hits": 0}
    mean = sum(lens) / len(lens)
    var = sum((x - mean) ** 2 for x in lens) / len(lens)
    cv = (var ** 0.5) / mean if mean else 0.0

    hits = []
    for pat in AI_CLICHE_MAP:
        hits.extend(m.group(0) for m in re.finditer(pat, text, flags=re.I))
    conn_hits = sum(
        len(re.findall(pat, text, flags=re.I)) for pat in CONNECTIVE_SIMPLIFICATION
    )

    prev = False
    stacked = 0
    for s in sents:
        s2 = s.lstrip()
        first = s2.split()[0].rstrip(",") if s2 else ""
        is_trans = first in _TRANSITION_SET and s2.startswith(first + ",")
        if is_trans and prev:
            stacked += 1
        prev = is_trans

    return {
        "burstiness_cv": round(cv, 3),
        "cliche_count": len(hits),
        "cliche_hits": list(dict.fromkeys(hits))[:12],
        "transition_stack_count": stacked,
        "sentence_count": len(lens),
        "mean_length": round(mean, 1),
        "connective_hits": conn_hits,
    }


def local_ai_score(text):
    if not text or len(text.split()) < 30:
        return 50
    sents = _split_sentences(text)
    lens = [len(s.split()) for s in sents]
    if not lens:
        return 50
    mean = sum(lens) / len(lens)
    var = sum((x - mean) ** 2 for x in lens) / len(lens)
    cv = (var ** 0.5) / mean if mean else 0.0

    cliches = sum(len(re.findall(p, text, re.I)) for p in AI_CLICHE_MAP)
    connectives = sum(len(re.findall(p, text, re.I)) for p in CONNECTIVE_SIMPLIFICATION)

    prev = False
    stacks = 0
    for s in sents:
        s2 = s.lstrip()
        first = s2.split()[0].rstrip(",") if s2 else ""
        is_trans = first in _TRANSITION_SET and s2.startswith(first + ",")
        if is_trans and prev:
            stacks += 1
        prev = is_trans

    contractions = len(re.findall(r"\b\w+'(t|s|re|ve|ll|d|m)\b", text))
    contraction_density = contractions / max(len(text.split()), 1) * 100

    score = 0
    if cv < 0.25:
        score += 30
    elif cv < 0.35:
        score += 20
    elif cv < 0.45:
        score += 10
    score += min(25, cliches * 5)
    score += min(15, connectives * 3)
    score += min(15, stacks * 5)
    if contraction_density < 0.2:
        score += 10
    elif contraction_density < 0.5:
        score += 5

    return min(100, max(0, score))


local_ai_score._label = "local_ai_score"


def _build_report(text, working, diag_before, score_before,
                  final_detector_score=None):
    diag_after = humanization_diagnostics(working)
    return {
        "before": diag_before,
        "after": diag_after,
        "delta_cv": round(diag_after["burstiness_cv"] - diag_before["burstiness_cv"], 3),
        "cliches_removed": max(0, diag_before["cliche_count"] - diag_after["cliche_count"]),
        "stacks_resolved": max(0, diag_before["transition_stack_count"] - diag_after["transition_stack_count"]),
        "connectives_simplified": max(0, diag_before["connective_hits"] - diag_after["connective_hits"]),
        "changed": working != text,
        "score_before": score_before,
        "score_after": local_ai_score(working),
        "final_detector_score": final_detector_score,
    }


def humanization_report(rep):
    if not rep:
        return "No change report available."
    b, a = rep["before"], rep["after"]
    lines = [
        f"Burstiness CV:       {b['burstiness_cv']}  ->  {a['burstiness_cv']}   "
        f"(delta {rep['delta_cv']:+.3f})",
        f"AI clichés:          {b['cliche_count']}  ->  {a['cliche_count']}   "
        f"({rep['cliches_removed']} removed)",
        f"Transition stacks:   {b['transition_stack_count']}  ->  {a['transition_stack_count']}",
        f"Verbose connectives: {b['connective_hits']}  ->  {a['connective_hits']}",
        f"Sentences:           {b['sentence_count']}  ->  {a['sentence_count']}",
        f"Local AI score:      {rep.get('score_before', '?')}  ->  {rep.get('score_after', '?')}",
    ]
    if rep.get("final_detector_score") is not None:
        lines.append(f"Detector final:      {rep['final_detector_score']}%")
    if not rep["changed"]:
        lines.append("")
        lines.append("WARNING: output identical to input — text may already be humanised,")
        lines.append("or level='Light' did not trigger any transform. Try level='Moderate'.")
    return "\n".join(lines)


# ===========================================================================
# SECTION 5 — Prompt builders
# ===========================================================================

def build_humanization_prompt_addendum(level="Moderate"):
    base = (
        "\n\n=================== HUMANIZATION DIRECTIVES (MANDATORY) ===================\n"
        "1. BURSTINESS: Vary sentence length deliberately. At least one sentence under\n"
        "   10 words and one over 25 per paragraph. Do not write uniformly paced text;\n"
        "   the diagnostic measures sentence-length variance and will flag uniformity.\n"
        "2. SYNTACTIC VARIETY: Open sentences differently. Do not start every sentence\n"
        "   with the subject or a transition adverb.\n"
        "3. CLICHE BAN: Never use - delve, tapestry, landscape, multifaceted, in the\n"
        "   realm of, it is worth noting, plays a crucial role, underscores the\n"
        "   importance, navigate the complexities, a myriad of, cutting-edge,\n"
        "   groundbreaking, transformative, leverage (verb), holistic, synergy,\n"
        "   paradigm shift, seamlessly, robust framework, pivotal.\n"
        "4. TRANSITIONS: Do not stack however/moreover/furthermore/additionally in\n"
        "   consecutive sentences. Omit half the transitions you would write; let\n"
        "   content carry the logical flow.\n"
        "5. HEDGING: Vary hedge strength. Well-supported claims may be direct.\n"
        "   Reserve 'may suggest' for genuinely uncertain evidence.\n"
        "6. SPECIFICITY: Prefer concrete technical nouns and field-standard verbs over\n"
        "   abstract nominalisations.\n"
        "7. HUMAN FLAW: An occasional short fragment for emphasis is acceptable in\n"
        "   Results or Discussion. Do not over-polish every sentence to the same finish.\n"
    )
    if level == "Aggressive":
        base += (
            "8. AGGRESSIVE MODE:\n"
            "   - Split any sentence longer than 40 words at a semantic boundary.\n"
            "   - Replace utilise / facilitate / demonstrate / exhibit / possess with\n"
            "     concrete field-appropriate verbs where possible.\n"
            "   - Do not repeat the same sentence structure in two consecutive sentences.\n"
        )
    return base


def _build_paraphrase_prompt(text, system_prompt="", level="Moderate",
                              pass_num=1, total=3):
    base_system = (system_prompt or
        "You are a senior academic editor revising a manuscript for journal submission.") + (
        "\n\nPARAPHRASE TASK — pass %d of %d.\n"
        "Rewrite the text below. Preserve every number, equation, citation, figure marker,\n"
        "table, and scientific claim exactly. Change word choice, sentence boundaries,\n"
        "clause order, and rhythm — not content.\n\n"
        "Rules for this pass:\n"
        "1. Do not reuse the same syntactic structure for two consecutive sentences.\n"
        "2. Vary paragraph openings; do not begin every paragraph with a transition.\n"
        "3. Prefer concrete verbs and field-standard nouns over abstract nominalisations.\n"
        "4. Introduce natural unevenness: one or two short sentences per paragraph,\n"
        "   one or two longer qualified sentences.\n"
        "5. Occasionally use a contraction where the register permits; never uniformly.\n"
        "6. Return ONLY the rewritten text. No preamble, no commentary.\n"
    ) % (pass_num, total)
    return {"system": base_system, "user": text}


# ===========================================================================
# SECTION 6 — LLM stages
# ===========================================================================

def _normalize_clients(client, model, clients):
    if clients:
        return clients
    if client is not None and model:
        return [{"client": client, "model": model, "label": "primary"}]
    return []


def adversarial_refine(client, model, first_output, level="Moderate",
                       base_system="", max_tokens=8000):
    diag_before = humanization_diagnostics(first_output)
    issues = []
    if diag_before["burstiness_cv"] < 0.35 and diag_before["sentence_count"] >= 5:
        issues.append(
            f"Sentence-length variation too uniform (CV={diag_before['burstiness_cv']}, "
            f"target >=0.45). Mix short (<=10w) and long (>=30w) sentences."
        )
    if diag_before["cliche_count"] > 0:
        hits = ", ".join(diag_before.get("cliche_hits", []))
        issues.append(f"AI-typical phrases still present: {hits}. Replace them.")
    if diag_before["transition_stack_count"] > 0:
        issues.append(
            f"{diag_before['transition_stack_count']} consecutive transition openers. "
            f"Remove or vary them."
        )
    if not issues:
        return first_output, diag_before, diag_before

    system = (base_system or "You are a senior academic editor.") \
        + build_humanization_prompt_addendum(level) \
        + ("\n\nYou are now in a REFINEMENT pass. Fix ONLY the listed issues. "
           "Preserve every number, equation, citation, figure marker, table, and claim EXACTLY.")

    user_msg = (
        "Refine the following text to eliminate residual AI signals.\n\n"
        "ISSUES TO FIX:\n" + "\n".join(f"- {i}" for i in issues) + "\n\n"
        "RULES:\n"
        "- Do not change numbers, equations, references, or scientific claims.\n"
        "- Do not add or remove content - only rhythm, transitions, word choice.\n"
        "- Return ONLY the refined text.\n\n"
        "TEXT:\n" + first_output
    )
    try:
        resp = client.chat.completions.create(
            model=model,
            messages=[
                {"role": "system", "content": system},
                {"role": "user", "content": user_msg},
            ],
            temperature=0.85,
            max_tokens=max_tokens,
        )
        refined = (resp.choices[0].message.content or "").strip()
        return refined, diag_before, humanization_diagnostics(refined)
    except Exception:
        return first_output, diag_before, diag_before


def recursive_humanize(text, clients, system_prompt="", level="Moderate",
                       passes=3, max_tokens=8000, log_fn=None):
    if not text or not clients:
        return text

    working = text
    for i in range(passes):
        c = clients[i % len(clients)]
        temp = 0.75 + 0.05 * i
        prompt = _build_paraphrase_prompt(
            working, system_prompt=system_prompt, level=level,
            pass_num=i + 1, total=passes,
        )
        try:
            resp = c["client"].chat.completions.create(
                model=c["model"],
                messages=[
                    {"role": "system", "content": prompt["system"]},
                    {"role": "user", "content": prompt["user"]},
                ],
                temperature=min(temp, 1.0),
                max_tokens=max_tokens,
            )
            new_text = (resp.choices[0].message.content or "").strip()
            if len(new_text) < len(working) * 0.5:
                if log_fn:
                    log_fn(f"Pass {i+1}: output collapsed, keeping prior text")
                continue
            working = new_text
            if log_fn:
                log_fn(f"Pass {i+1} via {c.get('label', '?')} — {len(working.split())} words")
        except Exception as e:
            if log_fn:
                log_fn(f"Pass {i+1} failed: {e}")
            continue
    return working


def detector_guided_humanize(text, clients, detector_fn, target_score=20,
                              passes=4, max_tokens=8000, log_fn=None):
    if not text or not clients:
        try:
            return text, detector_fn(text), []
        except Exception:
            return text, None, []

    try:
        best_score = detector_fn(text)
    except Exception:
        best_score = 100
    best_text = text
    history = [{"pass": 0, "score": best_score, "words": len(text.split())}]

    for i in range(1, passes + 1):
        c = clients[(i - 1) % len(clients)]
        temp = 0.80 + 0.05 * i
        try:
            resp = c["client"].chat.completions.create(
                model=c["model"],
                messages=[
                    {"role": "system", "content":
                        "Paraphrase the following text to sound more like a careful "
                        "human scholar. Preserve all facts, numbers, citations, and "
                        "figure markers. Return only the rewritten text."},
                    {"role": "user", "content": best_text},
                ],
                temperature=min(temp, 1.0),
                max_tokens=max_tokens,
            )
            candidate = (resp.choices[0].message.content or "").strip()
        except Exception as e:
            if log_fn:
                log_fn(f"Pass {i} failed: {e}")
            history.append({"pass": i, "score": best_score,
                            "words": len(best_text.split()), "error": str(e)})
            continue

        if len(candidate) < len(best_text) * 0.5:
            if log_fn:
                log_fn(f"Pass {i}: candidate too short, skipped")
            continue

        try:
            score = detector_fn(candidate)
        except Exception:
            score = best_score

        history.append({"pass": i, "score": score, "words": len(candidate.split())})
        if log_fn:
            log_fn(f"Pass {i}: {score}% (was {best_score}%)")
        if score < best_score:
            best_text, best_score = candidate, score
        if best_score <= target_score:
            break

    return best_text, best_score, history


# ===========================================================================
# SECTION 7 — v4.0 additions
# ===========================================================================

def semantic_fidelity(source_text, candidate_text):
    if not source_text or not candidate_text:
        return 0.0
    src_words = {w.lower() for w in re.findall(r"[A-Za-z]{4,}", source_text)
                 if w.lower() not in _FIDELITY_STOPWORDS}
    cand_words = {w.lower() for w in re.findall(r"[A-Za-z]{4,}", candidate_text)}
    if not src_words:
        return 1.0
    return len(src_words & cand_words) / len(src_words)


def detector_guided_humanize_v2(
    text, clients, detector_fns, target_score=20,
    passes=6, max_tokens=8000,
    min_fidelity=0.55, log_fn=None,
):
    if not text or not clients or not detector_fns:
        return text, None, []

    def score_of(candidate):
        scores = []
        for fn in detector_fns:
            try:
                v = fn(candidate)
                if v is None:
                    continue
                scores.append(float(v))
            except Exception:
                continue
        return max(scores) if scores else 100.0

    best_text = text
    best_score = score_of(text)
    history = [{"pass": 0, "score": best_score,
                "words": len(text.split()), "fidelity": 1.0}]

    for i in range(1, passes + 1):
        c = clients[(i - 1) % len(clients)]
        temp = 0.75 + 0.06 * i
        try:
            resp = c["client"].chat.completions.create(
                model=c["model"],
                messages=[
                    {"role": "system", "content":
                        "You are a senior academic editor. Rewrite the text so it "
                        "reads as human-authored scholarly prose. Preserve every "
                        "number, equation, citation, figure marker, table, and "
                        "scientific claim exactly. Vary sentence length aggressively: "
                        "include at least one sentence under 8 words and one over "
                        "30 words. Do not reuse the same syntactic pattern in two "
                        "consecutive sentences. Return only the rewritten text."},
                    {"role": "user", "content": best_text},
                ],
                temperature=min(temp, 1.0),
                max_tokens=max_tokens,
            )
            candidate = (resp.choices[0].message.content or "").strip()
        except Exception as e:
            history.append({"pass": i, "score": best_score, "error": str(e)})
            if log_fn:
                log_fn(f"Pass {i} failed: {e}")
            continue

        if len(candidate) < len(best_text) * 0.6:
            history.append({"pass": i, "score": best_score, "skipped": "too short"})
            if log_fn:
                log_fn(f"Pass {i}: too short, skipped")
            continue

        fidelity = semantic_fidelity(text, candidate)
        if fidelity < min_fidelity:
            history.append({"pass": i, "score": best_score,
                            "fidelity": round(fidelity, 3), "skipped": "fidelity"})
            if log_fn:
                log_fn(f"Pass {i}: fidelity {fidelity:.2f} < {min_fidelity}, skipped")
            continue

        score = score_of(candidate)
        history.append({"pass": i, "score": score,
                        "words": len(candidate.split()),
                        "fidelity": round(fidelity, 3)})
        if log_fn:
            log_fn(f"Pass {i}: max-detector {score}% (was {best_score}%), "
                   f"fidelity {fidelity:.2f}")
        if score < best_score:
            best_text, best_score = candidate, score
        if best_score <= target_score:
            break

    return best_text, best_score, history


# ===========================================================================
# SECTION 8 — Top-level pipelines
# ===========================================================================

def humanize_pipeline(
    text,
    client=None, model=None, clients=None,
    detector_fn=None, target_score=20,
    system_prompt="", level="Moderate",
    enable_refine=True, enable_contractions=True,
    paraphrase_passes=3, max_tokens=8000,
    log_fn=None, report=False, iterations=2,
):
    if not text or not isinstance(text, str):
        return (text, {}) if report else text

    diag_before = humanization_diagnostics(text)
    score_before = local_ai_score(text)

    working = text
    for _ in range(max(1, iterations)):
        working = de_cliche(working, level=level)
        working = simplify_connectives(working)
        working = active_lexical_rotation(working, level=level)
        working = vary_transitions(working)
        working = inject_burstiness(working, level=level)

    if enable_contractions:
        working = inject_contractions(working, rate=0.35)

    client_list = _normalize_clients(client, model, clients)
    final_score = None

    if enable_refine and client_list:
        if detector_fn is not None:
            working, final_score, _ = detector_guided_humanize(
                working, client_list, detector_fn,
                target_score=target_score, passes=paraphrase_passes,
                max_tokens=max_tokens, log_fn=log_fn,
            )
        else:
            working = recursive_humanize(
                working, client_list, system_prompt=system_prompt,
                level=level, passes=paraphrase_passes,
                max_tokens=max_tokens, log_fn=log_fn,
            )

    if enable_contractions:
        working = inject_contractions(working, rate=0.15)
    working = de_cliche(working, level="Moderate")

    if not report:
        return working

    return working, _build_report(text, working, diag_before,
                                   score_before, final_score)


def humanize_pipeline_v2(
    text,
    clients=None, detector_fns=None,
    target_score=20, paraphrase_passes=6,
    level="Moderate", min_fidelity=0.55,
    enable_contractions=True, log_fn=None, report=False,
):
    if not text or not isinstance(text, str):
        return (text, {}) if report else text

    diag_before = humanization_diagnostics(text)
    score_before = local_ai_score(text)

    working = text
    for _ in range(2):
        working = de_cliche(working, level=level)
        working = simplify_connectives(working)
        working = active_lexical_rotation(working, level=level)
        working = vary_transitions(working)
        working = inject_burstiness(working, level=level)

    if enable_contractions:
        working = inject_contractions(working, rate=0.35)

    final_score = None
    if clients:
        if not detector_fns:
            detector_fns = [local_ai_score]
        working, final_score, _ = detector_guided_humanize_v2(
            working, clients, detector_fns,
            target_score=target_score, passes=paraphrase_passes,
            min_fidelity=min_fidelity, log_fn=log_fn,
        )

    if enable_contractions:
        working = inject_contractions(working, rate=0.15)
    working = de_cliche(working, level="Moderate")

    if not report:
        return working

    return working, _build_report(text, working, diag_before,
                                   score_before, final_score)


# ===========================================================================
# SECTION 9 — Detector adapters (v4.2: ZeroGPT added)
# ===========================================================================
# Contract: callable(text) -> float 0..100, OR None on error.
# Returning None lets the loop skip a broken detector instead of treating
# its failure as a fake 50% AI score.
# ===========================================================================


def make_zerogpt_detector(api_key, variant="auto"):
    """
    ZeroGPT AI detector — supports BOTH known API variants.

    Variant A (zerogpt.com — ApiKey header, free tier 5 req/min):
        POST https://api.zerogpt.com/api/detect/detectText
        Header: ApiKey: <key>
        Returns: data.fakePercentage (0–100 int), data.isHuman (bool)
        Free tier: 5 requests/min  (per detector-list reference)

    Variant B (zerogpt.net — Bearer token, Pro-plan API):
        POST https://app.zerogpt.net/api/v1/text/detect
        Header: Authorization: Bearer zg_live_...
        Returns: documents[0].ai_score (0–100 float)

    variant="auto" tries Variant A first, then falls back to Variant B.
    ZeroGPT scores are known to be unstable (20+ point swings on identical
    input) — use only as a supplementary signal, never as the sole detector.
    Env var: ZEROGPT_API_KEY
    """
    if not api_key:
        raise ValueError("ZeroGPT API key required (env: ZEROGPT_API_KEY)")

    def _score_variant_a(text):
        try:
            r = requests.post(
                "https://api.zerogpt.com/api/detect/detectText",
                headers={
                    "ApiKey": api_key,
                    "Content-Type": "application/json",
                },
                json={"input_text": text},
                timeout=60,
            )
            if r.status_code != 200:
                return None
            data = r.json().get("data") or {}
            fake = data.get("fakePercentage")
            if fake is not None:
                return round(float(fake), 1)
            return None
        except Exception:
            return None

    def _score_variant_b(text):
        try:
            r = requests.post(
                "https://app.zerogpt.net/api/v1/text/detect",
                headers={
                    "Authorization": f"Bearer {api_key}",
                    "Content-Type": "application/json",
                },
                json={"document": text},
                timeout=60,
            )
            if r.status_code != 200:
                return None
            docs = r.json().get("documents") or [{}]
            ai_score = docs[0].get("ai_score")
            if ai_score is not None:
                return round(float(ai_score), 1)
            return None
        except Exception:
            return None

    def _score(text):
        if requests is None:
            raise ImportError("pip install requests for ZeroGPT detector")
        if variant == "a":
            return _score_variant_a(text)
        if variant == "b":
            return _score_variant_b(text)
        # auto: try A, fall back to B
        v = _score_variant_a(text)
        if v is not None:
            return v
        return _score_variant_b(text)

    _score._label = "zerogpt"
    return _score


def make_sapling_detector(api_key):
    """Sapling AI detector — free 50k chars/day, 250k/month. [PRIMARY]"""
    if not api_key:
        raise ValueError("Sapling API key required (env: SAPLING_API_KEY)")

    def _score(text):
        if requests is None:
            raise ImportError("pip install requests for Sapling detector")
        try:
            r = requests.post(
                "https://api.sapling.ai/api/v1/aidetect",
                headers={"Content-Type": "application/json"},
                json={"key": api_key, "text": text},
                timeout=60,
            )
            if r.status_code != 200:
                return None
            data = r.json()
            score = data.get("score")
            if isinstance(score, list):
                if not score:
                    return None
                return round(sum(score) / len(score) * 100, 1)
            if score is not None:
                return round(float(score) * 100, 1)
            return None
        except Exception:
            return None

    _score._label = "sapling"
    return _score


def make_winston_detector(api_key):
    """Winston AI detector — free 2,000 credits (2,000 words). [SECONDARY]"""
    if not api_key:
        raise ValueError("Winston API key required (env: WINSTON_API_KEY)")

    def _score(text):
        if requests is None:
            raise ImportError("pip install requests for Winston detector")
        try:
            r = requests.post(
                "https://api.gowinston.ai/v2/ai-content-detection",
                headers={
                    "Authorization": f"Bearer {api_key}",
                    "Content-Type": "application/json",
                },
                json={"text": text, "sentences": True, "version": "3.0"},
                timeout=60,
            )
            if r.status_code != 200:
                return None
            data = r.json()
            score = data.get("score")
            if score is None:
                return None
            score = float(score)
            return round(score * 100, 1) if score <= 1.0 else round(score, 1)
        except Exception:
            return None

    _score._label = "winston"
    return _score


def make_copyleaks_detector(email, api_key, sandbox=False):
    """Copyleaks AI detector — paid credits; sandbox=True for free mock runs."""
    if not email or not api_key:
        raise ValueError("Copyleaks requires COPLEAKS_EMAIL + COPLEAKS_API_KEY")

    _token_cache = {"token": None, "expires": 0.0}

    def _get_token():
        now = time.time()
        if _token_cache["token"] and now < _token_cache["expires"]:
            return _token_cache["token"]
        try:
            r = requests.post(
                "https://id.copyleaks.com/v3/account/login/api",
                headers={"Content-Type": "application/json"},
                json={"email": email, "key": api_key},
                timeout=30,
            )
            if r.status_code != 200:
                return None
            data = r.json()
            token = data.get("access_token")
            if token:
                _token_cache["token"] = token
                _token_cache["expires"] = now + 3600
            return token
        except Exception:
            return None

    def _score(text):
        if requests is None:
            raise ImportError("pip install requests for Copyleaks detector")
        token = _get_token()
        if not token:
            return None
        try:
            r = requests.post(
                "https://api.copyleaks.com/v1/ai-content-detector",
                headers={
                    "Authorization": f"Bearer {token}",
                    "Content-Type": "application/json",
                },
                json={
                    "text": text,
                    "sandbox": bool(sandbox),
                    "includeAiResults": True,
                },
                timeout=60,
            )
            if r.status_code != 200:
                return None
            data = r.json()
            summary = data.get("summary") or {}
            ai = summary.get("ai")
            if ai is None:
                ai = data.get("aiScore") or data.get("ai_score") or data.get("ai")
            if ai is None:
                return None
            ai = float(ai)
            return round(ai * 100, 1) if ai <= 1.0 else round(ai, 1)
        except Exception:
            return None

    _score._label = "copyleaks" + ("_sandbox" if sandbox else "")
    return _score


def make_gptzero_detector(api_key):
    """GPTZero API detector — paid ($45/mo+); free web tier too small for a loop."""
    if not api_key:
        raise ValueError("GPTZero API key required (env: GPTZERO_API_KEY)")

    def _score(text):
        if requests is None:
            raise ImportError("pip install requests for GPTZero detector")
        try:
            r = requests.post(
                "https://api.gptzero.me/v2/predict/text",
                headers={
                    "x-api-key": api_key,
                    "Content-Type": "application/json",
                },
                json={"document": text, "multilingual": False},
                timeout=60,
            )
            if r.status_code != 200:
                return None
            docs = r.json().get("documents") or [{}]
            prob = docs[0].get("average_generated_prob")
            return round(float(prob) * 100, 1) if prob is not None else None
        except Exception:
            return None

    _score._label = "gptzero"
    return _score


def make_originality_detector(api_key):
    """Originality.ai detector — $0.01/100 words; no free tier."""
    if not api_key:
        raise ValueError("Originality.ai API key required (env: ORIGINALITY_API_KEY)")

    def _score(text):
        if requests is None:
            raise ImportError("pip install requests for Originality detector")
        try:
            r = requests.post(
                "https://api.originality.ai/api/v1/scan/ai",
                headers={
                    "X-OAI-API-KEY": api_key,
                    "Content-Type": "application/json",
                },
                json={"content": text},
                timeout=60,
            )
            if r.status_code != 200:
                return None
            data = r.json()
            score = (data.get("score") or {}).get("ai")
            if score is None:
                return None
            score = float(score)
            return round(score * 100, 1) if score <= 1.0 else round(score, 1)
        except Exception:
            return None

    _score._label = "originality"
    return _score


def make_turnitin_detector(api_key="", base_url="https://api.turnitin.com"):
    """Placeholder — Turnitin is institution-gated."""
    def _score(text):
        raise NotImplementedError(
            "Turnitin API requires institutional access. "
            "Use make_sapling_detector() or make_zerogpt_detector()."
        )
    _score._label = "turnitin"
    return _score


# ===========================================================================
# SECTION 10 — Client + detector builders
# ===========================================================================

def build_clients_from_env():
    try:
        from openai import OpenAI
    except ImportError:
        return []

    clients = []

    def _add(env_key, base_url, model, label):
        key = os.environ.get(env_key, "").strip()
        if not key:
            return
        try:
            c = OpenAI(api_key=key, base_url=base_url) if base_url \
                else OpenAI(api_key=key)
            clients.append({"client": c, "model": model, "label": label})
        except Exception:
            pass

    _add("OPENAI_API_KEY", None, "gpt-4o", "openai")
    _add("OPENROUTER_API_KEY", "https://openrouter.ai/api/v1",
         os.environ.get("OPENROUTER_MODEL", "anthropic/claude-3.5-sonnet"),
         "openrouter-claude")
    if os.environ.get("OPENROUTER_API_KEY"):
        _add("OPENROUTER_API_KEY", "https://openrouter.ai/api/v1",
             os.environ.get("OPENROUTER_MODEL_2", "google/gemini-2.5-pro"),
             "openrouter-gemini")
        _add("OPENROUTER_API_KEY", "https://openrouter.ai/api/v1",
             os.environ.get("OPENROUTER_MODEL_3", "deepseek/deepseek-chat"),
             "openrouter-deepseek")
    _add("DEEPSEEK_API_KEY", "https://api.deepseek.com/v1",
         os.environ.get("DEEPSEEK_MODEL", "deepseek-chat"), "deepseek")
    _add("GROQ_API_KEY", "https://api.groq.com/openai/v1",
         os.environ.get("GROQ_MODEL", "llama-3.3-70b-versatile"), "groq")

    return clients


def build_default_detectors(
    use_local=True,
    use_sapling=True,
    use_winston=True,
    use_zerogpt=True,
    use_copyleaks=True,
    use_gptzero=True,
    use_originality=False,
):
    """
    Build the detector function list from environment variables.
    Any detector whose env var is unset is silently skipped.

    ZeroGPT is included by default (use_zerogpt=True) because it is free
    (5 requests/min) — but its scores are unstable (20+ point swings on
    identical input), so it is best treated as a supplementary signal, not
    the primary. Sapling remains the recommended primary detector.
    """
    dets = []
    if use_local:
        dets.append(local_ai_score)

    if use_sapling:
        sk = os.environ.get("SAPLING_API_KEY", "").strip()
        if sk:
            try:
                dets.append(make_sapling_detector(sk))
            except Exception:
                pass

    if use_winston:
        wk = os.environ.get("WINSTON_API_KEY", "").strip()
        if wk:
            try:
                dets.append(make_winston_detector(wk))
            except Exception:
                pass

    if use_zerogpt:
        zk = os.environ.get("ZEROGPT_API_KEY", "").strip()
        if zk:
            try:
                dets.append(make_zerogpt_detector(zk))
            except Exception:
                pass

    if use_copyleaks:
        ce = os.environ.get("COPLEAKS_EMAIL", "").strip()
        ck = os.environ.get("COPLEAKS_API_KEY", "").strip()
        sandbox = os.environ.get("COPLEAKS_SANDBOX", "").strip().lower() in ("1", "true", "yes")
        if ce and ck:
            try:
                dets.append(make_copyleaks_detector(ce, ck, sandbox=sandbox))
            except Exception:
                pass

    if use_gptzero:
        gk = os.environ.get("GPTZERO_API_KEY", "").strip()
        if gk:
            try:
                dets.append(make_gptzero_detector(gk))
            except Exception:
                pass

    if use_originality:
        ok = os.environ.get("ORIGINALITY_API_KEY", "").strip()
        if ok:
            try:
                dets.append(make_originality_detector(ok))
            except Exception:
                pass

    return dets


def describe_detectors(detector_fns):
    return [getattr(fn, "_label", getattr(fn, "__name__", "?")) for fn in detector_fns]


# ===========================================================================
# SECTION 11 — UI helper
# ===========================================================================

def install_humanizer_ui(app, parent_frame, use_grid=False):
    import customtkinter as ctk
    row = ctk.CTkFrame(parent_frame, fg_color="transparent")
    if use_grid:
        row.grid(sticky="ew", padx=10, pady=(6, 2))
    else:
        row.pack(fill="x", padx=10, pady=(6, 2))
    ctk.CTkLabel(row, text="Humanize:", font=ctk.CTkFont(size=12)).pack(side="left", padx=(0, 6))
    app.humanize_level_var = ctk.StringVar(value="Moderate")
    ctk.CTkOptionMenu(
        row, variable=app.humanize_level_var,
        values=["Light", "Moderate", "Aggressive"], width=110,
    ).pack(side="left", padx=(0, 10))
    app.enable_refine_var = ctk.BooleanVar(value=True)
    ctk.CTkCheckBox(
        row, text="Adversarial refine (2nd pass)",
        variable=app.enable_refine_var,
        font=ctk.CTkFont(size=11),
    ).pack(side="left")


# ===========================================================================
# SECTION 12 — Self-test / demo
# ===========================================================================

_SAMPLE_AI = """In recent years, the development of sustainable energy technologies has
emerged as a critical area of research. It is important to note that significant progress has
been made in the field of lithium-ion batteries. Moreover, the utilization of novel electrode
materials has facilitated substantial improvements in energy density. Furthermore, comprehensive
studies have demonstrated that nanostructured materials can enhance cycling stability. However,
the comprehensive evaluation of long-term degradation remains a challenge. Additionally, it is
worth noting that robust frameworks are needed to facilitate the transition from laboratory-scale
to industrial-scale production, and the development of such frameworks requires a comprehensive
understanding of degradation mechanisms under realistic operating conditions."""


def _demo_deterministic():
    print("=" * 74)
    print("DEMO 1 — Deterministic pipeline (no API key required)")
    print("=" * 74)
    print()
    print(f"BEFORE  local_ai_score = {local_ai_score(_SAMPLE_AI)}")
    d = humanization_diagnostics(_SAMPLE_AI)
    print(f"        burstiness CV  = {d['burstiness_cv']}")
    print(f"        clichés        = {d['cliche_count']}")
    print(f"        stacks         = {d['transition_stack_count']}")
    print(f"        connectives    = {d['connective_hits']}")
    print()
    print("--- BEFORE ---")
    print(_SAMPLE_AI)
    print()

    for level in ("Light", "Moderate", "Aggressive"):
        out, rep = humanize_pipeline(
            _SAMPLE_AI, level=level, iterations=2, report=True,
        )
        print("-" * 74)
        print(f"--- AFTER ({level}) ---")
        print(humanization_report(rep))
        print()
        print(out)
        print()


def _demo_v4_from_env():
    clients = build_clients_from_env()
    if not clients:
        print("=" * 74)
        print("DEMO 2 — v4.2 recursive + detector-guided (SKIPPED)")
        print("=" * 74)
        print("Set at least one of: OPENAI_API_KEY, OPENROUTER_API_KEY,")
        print("                     DEEPSEEK_API_KEY, GROQ_API_KEY")
        print()
        print("RECOMMENDED: OPENROUTER_API_KEY alone gives you 3 model families")
        print("(Claude, Gemini, DeepSeek) — the fastest route to the 20% band.")
        return

    detectors = build_default_detectors()

    print("=" * 74)
    print(f"DEMO 2 — v4.2 pipeline")
    print(f"  clients:   {[c['label'] + ' / ' + c['model'] for c in clients]}")
    print(f"  detectors: {describe_detectors(detectors)}")
    print("=" * 74)

    def log(m):
        print(f"  [log] {m}")

    out, rep = humanize_pipeline_v2(
        _SAMPLE_AI,
        clients=clients,
        detector_fns=detectors,
        target_score=20,
        paraphrase_passes=6,
        level="Moderate",
        min_fidelity=0.55,
        log_fn=log,
        report=True,
    )
    print()
    print(humanization_report(rep))
    print()
    print("--- FINAL TEXT ---")
    print(out)


def _demo_detector_status():
    """Show which detectors are wired up, with quota hints and where to paste keys."""
    print()
    print("=" * 74)
    print("DETECTOR STATUS — which env vars are set")
    print("=" * 74)
    checks = [
        ("SAPLING_API_KEY",     "Sapling    (free: 50k chars/day, 250k/mo)", "PRIMARY"),
        ("WINSTON_API_KEY",     "Winston AI (free: 2,000 credits = 2k words)", "SECONDARY"),
        ("ZEROGPT_API_KEY",     "ZeroGPT    (free: 5 requests/min)", "OPTIONAL"),
        ("COPLEAKS_EMAIL",      "Copyleaks  (paid; sandbox free)", "TERTIARY"),
        ("COPLEAKS_API_KEY",    "Copyleaks  (with email above)", "TERTIARY"),
        ("GPTZERO_API_KEY",     "GPTZero    (paid $45/mo+)", "OPTIONAL"),
        ("ORIGINALITY_API_KEY", "Originality ($0.01 / 100 words)", "OPTIONAL"),
    ]
    for env_var, label, tier in checks:
        set_flag = bool(os.environ.get(env_var, "").strip())
        mark = "[OK]  " if set_flag else "[ -- ]"
        print(f"  {mark}  {tier:10s}  {label}")
        print(f"           env: {env_var}")
    print()
    print("  Always active:  local_ai_score  (offline heuristic — no API)")
    print()
    print("  WHERE TO PASTE KEYS — choose one method:")
    print("    1) Shell:   export SAPLING_API_KEY='sapling_...'")
    print("                export ZEROGPT_API_KEY='your_zg_key'")
    print("    2) PowerShell: $env:SAPLING_API_KEY = 'sapling_...'")
    print("    3) .env file next to this script:")
    print("         SAPLING_API_KEY=sapling_...")
    print("         ZEROGPT_API_KEY=your_zg_key")
    print()
    print("  NEVER paste keys into this .py file. NEVER commit them to git.")
    print()


def _demo_integration_recipe():
    print()
    print("=" * 74)
    print("INTEGRATION RECIPE — copy into manuscript_humanizer.py")
    print("=" * 74)
    print("""
    from humanizer_engine import (
        humanize_pipeline_v2,
        build_clients_from_env,
        build_default_detectors,
        describe_detectors,
        local_ai_score,
        humanization_report,
    )

    # --- In your app __init__ (once): ---
    self._humanizer_clients = build_clients_from_env()
    self._humanizer_detectors = build_default_detectors(
        use_local=True,
        use_sapling=True,    # PRIMARY — free
        use_winston=True,    # SECONDARY — free 2k credits
        use_zerogpt=True,    # OPTIONAL — free 5 req/min
        use_copyleaks=True,  # paid / sandbox
        use_gptzero=True,    # paid
        use_originality=False,
    )
    self.log_status(f"Detectors: {describe_detectors(self._humanizer_detectors)}")

    # Optional: add your own AI Scanner as another detector
    self._humanizer_detectors.append(
        lambda t: int(re.search(r"\\((\\d+)/100\\)",
                     run_ai_scanner(t)).group(1))
    )

    # --- In your mode-run handler: ---
    raw, rep = humanize_pipeline_v2(
        raw,
        clients=self._humanizer_clients,
        detector_fns=self._humanizer_detectors,
        target_score=20,
        paraphrase_passes=6,
        level=self.humanize_level_var.get(),
        min_fidelity=0.55,
        log_fn=self.log_status,
        report=True,
    )
    self.log_status(
        f"Humanize: local {rep['score_before']}→{rep['score_after']}, "
        f"detector final {rep.get('final_detector_score')}%"
    )

    # --- ENVIRONMENT VARIABLES (paste keys here, not in the code) ---
    #   LLM clients (at least one):
    #       OPENROUTER_API_KEY=sk-or-v1-...
    #       OPENAI_API_KEY=sk-...
    #       DEEPSEEK_API_KEY=sk-...
    #       GROQ_API_KEY=gsk_...
    #
    #   Detectors (free tier is enough to start):
    #       SAPLING_API_KEY=SY9IMPET0D8ODXE1W3F3DKTRIPRDVQQU     [PRIMARY — free]
    #       WINSTON_API_KEY=winston_...      [SECONDARY — free 2k credits]
    #       ZEROGPT_API_KEY=d0dd9ecb-a075-4568-a5d5-caa70a7f105f   [OPTIONAL — free 5 req/min]
    #       COPLEAKS_EMAIL=seunmt@gmail.com   [paid]
    #       COPLEAKS_API_KEY=e8924657-e6b2-4a63-ab13-c399fcbf9cc9
    #       GPTZERO_API_KEY=...              [paid $45/mo]
    #       ORIGINALITY_API_KEY=...          [paid]
    """)


def _main():
    print()
    print("humanizer_engine.py v4.2 — self-test")
    print()
    _demo_detector_status()
    _demo_deterministic()
    _demo_v4_from_env()
    _demo_integration_recipe()
    print()
    print("=" * 74)
    print("END OF SELF-TEST")
    print("=" * 74)


if __name__ == "__main__":
    _main()