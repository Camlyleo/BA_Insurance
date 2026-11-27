"""Deck data model: a plain JSON-able dict, plus normalisation/validation.

The LLM (or the offline heuristic) produces a dict shaped like:

{
  "title": str, "subtitle": str,
  "slides": [ {"type": ..., "title": ..., "narration": ..., ...type-specific fields} ]
}

Slide types and their fields:
  title        subtitle
  objectives   bullets
  section      subtitle
  bullets      bullets
  concepts     concepts: [{term, definition}]
  process      steps: [str]           (rendered as a native, editable flow diagram)
  comparison   left_title, left, right_title, right
  stats        stats: [{value, label, detail}]   (2-4 big numbers)
  glossary     terms: [{term, definition}]
  summary      bullets
  quiz         question, options: [str], answer_index, explanation
  quiz_answers answers: [{question, answer, explanation}]
  closing      subtitle

Every slide may carry "narration" (spoken text, goes into speaker notes + audio)
optional "callout" (one-line key point shown in a bar at the bottom), and optionally "mermaid" (Mermaid source, rendered if mmdc is installed).
"""
from __future__ import annotations

import json
import re
from pathlib import Path

SLIDE_TYPES = {
    "title", "objectives", "section", "bullets", "concepts", "process",
    "comparison", "stats", "glossary", "summary", "quiz", "quiz_answers", "closing",
}

MAX_BULLETS = 6
MAX_STEPS = 7
MAX_CONCEPTS = 4
GLOSSARY_PER_SLIDE = 6


def _s(x) -> str:
    if x is None:
        return ""
    if isinstance(x, (list, tuple)):
        return " ".join(_s(i) for i in x)
    return re.sub(r"\s+", " ", str(x)).strip()


def _list(x) -> list[str]:
    if not x:
        return []
    if isinstance(x, str):
        parts = [p for p in re.split(r"\n|;\s", x) if p.strip()]
        return [_s(p).lstrip("-*• ").strip() for p in parts]
    return [_s(i).lstrip("-*• ").strip() for i in x if _s(i)]


def _pairs(x) -> list[dict]:
    out = []
    for item in x or []:
        if isinstance(item, dict):
            term = _s(item.get("term") or item.get("name") or item.get("concept"))
            d = _s(item.get("definition") or item.get("description") or item.get("meaning"))
            vi = _s(item.get("vietnamese"))
        elif isinstance(item, str) and ":" in item:
            (term, d), vi = (p.strip() for p in item.split(":", 1)), ""
        else:
            continue
        if term:
            out.append({"term": term, "definition": d, **({"vietnamese": vi} if vi else {})})
    return out


def normalise_slide(s: dict) -> dict | None:
    if not isinstance(s, dict):
        return None
    t = _s(s.get("type")).lower().replace("-", "_").replace(" ", "_")
    aliases = {"content": "bullets", "bullet": "bullets", "concept": "concepts",
               "key_concepts": "concepts", "diagram": "process", "flow": "process",
               "compare": "comparison", "two_column": "comparison", "agenda": "objectives",
               "numbers": "stats", "stat": "stats"}
    t = aliases.get(t, t)
    # infer type from fields if missing/unknown
    if t not in SLIDE_TYPES:
        if s.get("steps"):
            t = "process"
        elif s.get("concepts"):
            t = "concepts"
        elif s.get("left") or s.get("right"):
            t = "comparison"
        elif s.get("stats"):
            t = "stats"
        else:
            t = "bullets"
    out = {"type": t, "title": _s(s.get("title")), "narration": _s(s.get("narration"))}
    if _s(s.get("callout")):
        out["callout"] = _s(s.get("callout"))
    if _s(s.get("eyebrow")):
        out["eyebrow"] = _s(s.get("eyebrow"))
    if s.get("mermaid"):
        out["mermaid"] = str(s["mermaid"]).strip()
    if t in ("title", "section", "closing"):
        out["subtitle"] = _s(s.get("subtitle"))
    elif t in ("objectives", "bullets", "summary"):
        out["bullets"] = _list(s.get("bullets") or s.get("points"))[:MAX_BULLETS]
        if not out["bullets"] and t == "bullets":
            return None
    elif t == "concepts":
        out["concepts"] = _pairs(s.get("concepts"))[:MAX_CONCEPTS]
        if not out["concepts"]:
            return None
    elif t == "process":
        out["steps"] = _list(s.get("steps"))[:MAX_STEPS]
        if len(out["steps"]) < 2:
            return None
    elif t == "comparison":
        out["left_title"] = _s(s.get("left_title")) or "Option A"
        out["right_title"] = _s(s.get("right_title")) or "Option B"
        out["left"] = _list(s.get("left"))[:MAX_BULLETS]
        out["right"] = _list(s.get("right"))[:MAX_BULLETS]
        if not (out["left"] or out["right"]):
            return None
    elif t == "stats":
        out["stats"] = [{"value": _s(d.get("value")), "label": _s(d.get("label")),
                         "detail": _s(d.get("detail"))}
                        for d in (s.get("stats") or []) if isinstance(d, dict) and _s(d.get("value"))][:4]
        if len(out["stats"]) < 2:
            return None
    elif t == "glossary":
        out["terms"] = _pairs(s.get("terms"))
    elif t == "quiz":
        opts = _list(s.get("options"))[:4]
        q = _s(s.get("question"))
        if not q or len(opts) < 2:
            return None
        try:
            ai = int(s.get("answer_index", 0))
        except (TypeError, ValueError):
            ai = 0
        out.update(question=q, options=opts, answer_index=max(0, min(ai, len(opts) - 1)),
                   explanation=_s(s.get("explanation")))
        out["title"] = out["title"] or "Quick check"
    elif t == "quiz_answers":
        out["answers"] = [a for a in (s.get("answers") or []) if isinstance(a, dict)]
    return out


def paginate_glossary(slides: list[dict]) -> list[dict]:
    res = []
    for s in slides:
        if s["type"] != "glossary" or len(s.get("terms", [])) <= GLOSSARY_PER_SLIDE:
            res.append(s)
            continue
        terms = s["terms"]
        pages = [terms[i:i + GLOSSARY_PER_SLIDE] for i in range(0, len(terms), GLOSSARY_PER_SLIDE)]
        for n, page in enumerate(pages, 1):
            res.append({**s, "terms": page,
                        "title": f"{s['title'] or 'Glossary'} ({n}/{len(pages)})",
                        "narration": s["narration"] if n == 1 else ""})
    return res


def normalise_deck(d: dict) -> dict:
    slides = [x for x in (normalise_slide(s) for s in d.get("slides", [])) if x]
    slides = paginate_glossary(slides)
    for s in slides:
        if not s["narration"]:
            s["narration"] = default_narration(s)
    return {"title": _s(d.get("title")) or "Untitled course",
            "subtitle": _s(d.get("subtitle")), "slides": slides}


def default_narration(s: dict) -> str:
    """Narration for slides the model left silent, so every slide has audio."""
    t = s["type"]
    if t == "section":
        return f"Next, let's look at {s['title']}."
    if t == "glossary":
        return "Here are the key terms from this part of the course. " + " ".join(
            f"{x['term']}: {x['definition']}" for x in s.get("terms", []))
    if t == "quiz":
        letters = "ABCD"
        opts = " ".join(f"{letters[i]}: {o}." for i, o in enumerate(s["options"]))
        return f"Quick check. {s['question']} {opts} Pause the presentation and choose your answer."
    if t == "quiz_answers":
        return "Let's go through the answers. " + " ".join(
            f"{a.get('answer', '')}. {a.get('explanation', '')}" for a in s.get("answers", []))
    if t == "closing":
        return "Thank you for joining this session."
    items = s.get("bullets") or s.get("steps") or [c["term"] for c in s.get("concepts", [])]
    return (s.get("title", "") + ". " + ". ".join(items)).strip(". ") + "."


def add_quiz_answers(slides: list[dict]) -> list[dict]:
    quiz = [s for s in slides if s["type"] == "quiz"]
    if not quiz or any(s["type"] == "quiz_answers" for s in slides):
        return slides
    letters = "ABCD"
    answers = [{"question": q["question"],
                "answer": f"{letters[q['answer_index']]}. {q['options'][q['answer_index']]}",
                "explanation": q.get("explanation", "")} for q in quiz]
    last = max(i for i, s in enumerate(slides) if s["type"] == "quiz")
    ans = normalise_slide({"type": "quiz_answers", "title": "Quiz answers", "answers": answers})
    ans["narration"] = default_narration(ans)
    return slides[:last + 1] + [ans] + slides[last + 1:]


def save_deck(d: dict, path: Path) -> None:
    path.write_text(json.dumps(d, ensure_ascii=False, indent=2), encoding="utf-8")


def load_deck(path: Path) -> dict:
    d = normalise_deck(json.loads(path.read_text(encoding="utf-8")))
    d["slides"] = add_quiz_answers(d["slides"])
    return d
