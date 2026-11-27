"""Turn a teaching script into a deck dict using a local LLM via Ollama.

Two passes so that it works with long scripts on a 7B model with a modest context:
  1. For each chunk of the script: content slides (bullets / concepts / process /
     comparison) grouped into sections, plus glossary terms found in that chunk.
  2. One pass over the compact outline of everything produced: course title,
     objectives, summary, quiz, and the intro/closing narration.

`HeuristicBackend` builds a reasonable deck without any LLM (for testing the
pipeline, or when Ollama is not running).
"""
from __future__ import annotations

import json
import re
import sys
import time

import requests

from .deck import normalise_deck, add_quiz_answers

STYLE = (
    "You are an instructional designer building a training course on Business Analysis "
    "in the insurance industry. Write in clear British English with British spelling "
    "(organisation, analyse, behaviour, programme, licence). Slide text must be short: "
    "bullets of at most 12 words, no full stops at the end of bullets. Narration is what "
    "a friendly British lecturer says aloud for that slide: 2 to 5 natural spoken sentences, "
    "no markdown, no bullet symbols, no emojis, do not read the bullets word for word. "
    "Stay faithful to the source script and do not invent facts."
)

SLIDE_SCHEMA = {
    "type": "object",
    "properties": {
        "type": {"type": "string", "enum": ["bullets", "concepts", "process", "comparison", "stats"]},
        "title": {"type": "string"},
        "bullets": {"type": "array", "items": {"type": "string"}},
        "concepts": {"type": "array", "items": {
            "type": "object",
            "properties": {"term": {"type": "string"}, "definition": {"type": "string"}},
            "required": ["term", "definition"]}},
        "steps": {"type": "array", "items": {"type": "string"}},
        "left_title": {"type": "string"}, "left": {"type": "array", "items": {"type": "string"}},
        "right_title": {"type": "string"}, "right": {"type": "array", "items": {"type": "string"}},
        "stats": {"type": "array", "items": {
            "type": "object",
            "properties": {"value": {"type": "string"}, "label": {"type": "string"},
                           "detail": {"type": "string"}},
            "required": ["value", "label"]}},
        "callout": {"type": "string"},
        "narration": {"type": "string"},
    },
    "required": ["type", "title", "narration"],
}

CHUNK_SCHEMA = {
    "type": "object",
    "properties": {
        "sections": {"type": "array", "items": {
            "type": "object",
            "properties": {"title": {"type": "string"},
                           "slides": {"type": "array", "items": SLIDE_SCHEMA}},
            "required": ["title", "slides"]}},
        "glossary": {"type": "array", "items": {
            "type": "object",
            "properties": {"term": {"type": "string"}, "vietnamese": {"type": "string"},
                           "definition": {"type": "string"}},
            "required": ["term", "vietnamese", "definition"]}},
    },
    "required": ["sections", "glossary"],
}

META_SCHEMA = {
    "type": "object",
    "properties": {
        "title": {"type": "string"},
        "subtitle": {"type": "string"},
        "title_narration": {"type": "string"},
        "objectives": {"type": "array", "items": {"type": "string"}},
        "objectives_narration": {"type": "string"},
        "summary": {"type": "array", "items": {"type": "string"}},
        "summary_narration": {"type": "string"},
        "quiz": {"type": "array", "items": {
            "type": "object",
            "properties": {
                "question": {"type": "string"},
                "options": {"type": "array", "items": {"type": "string"}},
                "answer_index": {"type": "integer"},
                "explanation": {"type": "string"}},
            "required": ["question", "options", "answer_index", "explanation"]}},
        "closing_narration": {"type": "string"},
    },
    "required": ["title", "subtitle", "objectives", "summary", "quiz"],
}

CHUNK_PROMPT = """Convert the following part ({part} of {total}) of a teaching script into presentation slides.

Rules:
- Group slides into sections that follow the script's own structure (one section per major topic).
- Use slide type "process" (with 3-7 short "steps") whenever the text describes a sequence, workflow or lifecycle (e.g. claims handling, underwriting, requirements gathering).
- Use "concepts" (2-4 term + one-sentence definition) for key ideas being defined.
- Use "comparison" (left/right lists) when two things are contrasted.
- Use "stats" (2-4 items: big "value" like "$1M", short "label", one-line "detail") when the script walks through a numerical example.
- Otherwise use "bullets" (3-6 bullets).
- Optionally add "callout": one short sentence with the key point or a concrete example (use it on about half the slides).
- Aim for roughly one slide per 120-180 words of script. Every slide needs "narration".
- The script may be a rough transcript with filler words and grammar slips: clean it up, keep the meaning and the examples, and fix obvious speech-to-text errors (e.g. 'summer short' means 'sum assured').
- {lang_rule}
- "glossary": insurance or BA terms that appear in this part, each with "vietnamese" (the Vietnamese translation) and a one-sentence English definition.

Return JSON only.

SCRIPT PART:
\"\"\"
{text}
\"\"\"
"""

META_PROMPT = """Below is the outline of a course built from a teaching script.
Write the framing for the course:
- "title": a concise course title; "subtitle": one line.
- "title_narration": a warm 2-3 sentence welcome.
- "objectives": 3-5 learning objectives starting with a verb (Explain, Identify, Apply ...); plus "objectives_narration".
- "summary": 4-6 key takeaways; plus "summary_narration".
- "quiz": {n_quiz} multiple-choice questions testing the content, each with exactly 4 options, the 0-based "answer_index" of the correct option, and a one-sentence "explanation".
- "closing_narration": 1-2 sentences to close the session.
- {lang_rule}

Return JSON only.

OUTLINE:
{outline}
"""


LANG_RULES = {
    "en": "All slide text and narration in British English.",
    "vi": ("Slide text (title, bullets, steps, concepts, labels, callout, quiz) in Vietnamese, keeping "
           "standard English insurance terms in brackets where useful, e.g. 'Phí bảo hiểm (premium)'. "
           "Narration ALWAYS in British English."),
}


def split_script(text: str, max_words: int = 1400) -> list[str]:
    """Split on paragraph boundaries into chunks of at most ~max_words words."""
    paras = [p.strip() for p in re.split(r"\n\s*\n", text) if p.strip()]
    chunks, cur, n = [], [], 0
    for p in paras:
        w = len(p.split())
        if cur and n + w > max_words:
            chunks.append("\n\n".join(cur))
            cur, n = [], 0
        cur.append(p)
        n += w
    if cur:
        chunks.append("\n\n".join(cur))
    return chunks


def _extract_json(text: str) -> dict:
    text = text.strip()
    text = re.sub(r"^```(?:json)?|```$", "", text, flags=re.M).strip()
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        m = re.search(r"\{.*\}", text, flags=re.S)
        if m:
            return json.loads(m.group(0))
        raise


class OllamaBackend:
    def __init__(self, model: str = "qwen2.5:7b", host: str = "http://localhost:11434",
                 num_ctx: int = 6144, temperature: float = 0.3, verbose: bool = True, lang: str = "en"):
        self.model, self.host = model, host.rstrip("/")
        self.lang_rule = LANG_RULES.get(lang, LANG_RULES["en"])
        self.num_ctx, self.temperature, self.verbose = num_ctx, temperature, verbose

    def check(self) -> None:
        try:
            r = requests.get(f"{self.host}/api/tags", timeout=5)
            r.raise_for_status()
        except requests.RequestException as e:
            raise SystemExit(
                f"Cannot reach Ollama at {self.host} ({e}).\n"
                "Start it with `ollama serve` (or open the Ollama app), or use --llm heuristic.")
        names = [m["name"] for m in r.json().get("models", [])]
        if not any(n == self.model or n.split(":")[0] == self.model for n in names):
            raise SystemExit(f"Model '{self.model}' is not pulled. Run: ollama pull {self.model}\n"
                             f"Available: {', '.join(names) or '(none)'}")

    def _chat(self, prompt: str, schema: dict, retries: int = 2) -> dict:
        body = {
            "model": self.model, "stream": False, "format": schema,
            "messages": [{"role": "system", "content": STYLE},
                         {"role": "user", "content": prompt}],
            "options": {"temperature": self.temperature, "num_ctx": self.num_ctx},
            "keep_alive": "2m",
        }
        last = None
        for attempt in range(retries + 1):
            t0 = time.time()
            try:
                r = requests.post(f"{self.host}/api/chat", json=body, timeout=1800)
                r.raise_for_status()
                out = _extract_json(r.json()["message"]["content"])
                if self.verbose:
                    print(f"    LLM ok in {time.time() - t0:.0f}s", file=sys.stderr)
                return out
            except (requests.RequestException, json.JSONDecodeError, KeyError) as e:
                last = e
                print(f"    LLM attempt {attempt + 1} failed: {e}", file=sys.stderr)
                body["options"]["temperature"] = 0.1
        raise RuntimeError(f"LLM failed after {retries + 1} attempts: {last}")

    def unload(self) -> None:
        """Free the model's RAM before TTS starts (matters on 8 GB Macs)."""
        try:
            requests.post(f"{self.host}/api/generate", json={"model": self.model, "keep_alive": 0}, timeout=30)
        except requests.RequestException:
            pass

    def build(self, script: str, n_quiz: int = 5, max_words: int = 1000) -> dict:
        self.check()
        chunks = split_script(script, max_words)
        sections, glossary = [], []
        for i, ch in enumerate(chunks, 1):
            print(f"  [LLM] content pass {i}/{len(chunks)}", file=sys.stderr)
            res = self._chat(CHUNK_PROMPT.format(part=i, total=len(chunks), text=ch,
                                                  lang_rule=self.lang_rule), CHUNK_SCHEMA)
            for sec in res.get("sections", []):
                # merge with previous section if the model repeats the title across chunks
                if sections and sections[-1]["title"].lower() == str(sec.get("title", "")).lower():
                    sections[-1]["slides"] += sec.get("slides", [])
                else:
                    sections.append({"title": sec.get("title", ""), "slides": sec.get("slides", [])})
            glossary += res.get("glossary", [])

        outline = "\n".join(
            f"## {s['title']}\n" + "\n".join(
                f"- {sl.get('title', '')}: " + "; ".join(
                    (sl.get("bullets") or sl.get("steps") or
                     [c.get("term", "") for c in sl.get("concepts", []) if isinstance(c, dict)] or
                     (sl.get("left", []) + sl.get("right", [])))[:6])
                for sl in s["slides"])
            for s in sections)
        print("  [LLM] framing pass (title, objectives, summary, quiz)", file=sys.stderr)
        meta = self._chat(META_PROMPT.format(outline=outline[:12000], n_quiz=n_quiz,
                                             lang_rule=self.lang_rule), META_SCHEMA)
        self.unload()
        return assemble(meta, sections, glossary, self.lang_rule.startswith("Slide text"))


def assemble(meta: dict, sections: list[dict], glossary: list[dict], vi: bool = False) -> dict:
    title = meta.get("title") or (sections[0]["title"] if sections else "Course")
    slides = [{"type": "title", "title": title, "subtitle": meta.get("subtitle", ""),
               "narration": meta.get("title_narration", "")},
              {"type": "objectives", "title": "Mục tiêu bài học" if vi else "Learning objectives",
               "bullets": meta.get("objectives", []),
               "narration": meta.get("objectives_narration", "")}]
    multi = len(sections) > 1
    for sec in sections:
        if multi:
            slides.append({"type": "section", "title": sec["title"], "subtitle": ""})
        slides += sec["slides"]
    seen, terms = set(), []
    for g in glossary:
        if isinstance(g, dict) and g.get("term") and g["term"].lower() not in seen:
            seen.add(g["term"].lower())
            terms.append(g)
    if terms:
        terms.sort(key=lambda g: g["term"].lower())
        slides.append({"type": "glossary", "title": "Từ vựng chính" if vi else "Key terms", "terms": terms})
    slides.append({"type": "summary", "title": "Tóm tắt" if vi else "Key takeaways", "bullets": meta.get("summary", []),
                   "narration": meta.get("summary_narration", "")})
    for q in meta.get("quiz", []):
        if isinstance(q, dict):
            slides.append({"type": "quiz", "title": "Quick check", **q})
    slides.append({"type": "closing", "title": "Cảm ơn bạn!" if vi else "Thank you", "subtitle": title,
                   "narration": meta.get("closing_narration", "")})
    deck = normalise_deck({"title": title, "subtitle": meta.get("subtitle", ""), "slides": slides})
    deck["slides"] = add_quiz_answers(deck["slides"])
    return deck


class HeuristicBackend:
    """No-LLM fallback. Uses '#'/'Section'/numbered headings and paragraphs.

    Lines like "Step 1: ..." / "1. ..." become process steps, "Term: definition" lines
    become concepts. Good enough to test the pipeline end to end; use Ollama for quality.
    """

    HEADING = re.compile(r"^(#{1,3}\s+|section\s+\d+[:.]\s*|part\s+\d+[:.]\s*|module\s+\d+[:.]\s*"
                         r"|\d+\.\s+(?=[A-Z][^.?!]{3,80}$))", re.I)
    STEP = re.compile(r"^(step\s*\d+[:.)]|\d+[.)])\s+", re.I)
    TERM = re.compile(r"^([A-Z][\w &/()-]{1,40}):\s+(.{10,})$")

    def build(self, script: str, n_quiz: int = 5, **_) -> dict:
        lines = script.splitlines()
        title = next((self.HEADING.sub("", l).strip() for l in lines if l.strip()), "Course")
        sections, cur = [], None
        buf: list[str] = []

        def flush():
            if buf and cur is not None:
                cur["paras"].append(" ".join(buf))
            buf.clear()

        for raw in lines[1:]:
            line = raw.strip()
            if not line:
                flush()
                continue
            if self.HEADING.match(line):
                flush()
                cur = {"title": self.HEADING.sub("", line).strip(), "paras": [], "steps": [], "terms": []}
                sections.append(cur)
                continue
            if cur is None:
                cur = {"title": "Introduction", "paras": [], "steps": [], "terms": []}
                sections.append(cur)
            if self.STEP.match(line):
                flush()
                cur["steps"].append(self.STEP.sub("", line))
            elif self.TERM.match(line):
                flush()
                m = self.TERM.match(line)
                cur["terms"].append({"term": m.group(1), "definition": m.group(2)})
            else:
                buf.append(line)
        flush()

        out_secs, glossary = [], []
        for sec in sections:
            slides = []
            for p in sec["paras"]:
                sents = [x.strip() for x in re.split(r"(?<=[.!?])\s+", p) if len(x.split()) > 3]
                bullets = [_shorten(x) for x in sents[:5]]
                if bullets:
                    slides.append({"type": "bullets", "title": sec["title"], "bullets": bullets,
                                   "narration": p})
            if sec["steps"]:
                slides.append({"type": "process", "title": f"{sec['title']}: the process",
                               "steps": [_shorten(s, 6) for s in sec["steps"]],
                               "narration": " ".join(sec["steps"])})
            if sec["terms"]:
                for i in range(0, len(sec["terms"]), 4):
                    grp = sec["terms"][i:i + 4]
                    slides.append({"type": "concepts", "title": f"{sec['title']}: key concepts",
                                   "concepts": grp,
                                   "narration": " ".join(f"{t['term']}. {t['definition']}" for t in grp)})
                glossary += sec["terms"]
            if slides:
                out_secs.append({"title": sec["title"], "slides": slides})

        sec_titles = [s["title"] for s in out_secs]
        quiz = []
        for t in glossary[:n_quiz]:
            others = [g["term"] for g in glossary if g is not t][:3]
            if len(others) < 3:
                break
            opts = [t["term"]] + others
            k = len(quiz) % 4
            opts[0], opts[k] = opts[k], opts[0]
            quiz.append({"question": f"Which term matches: \"{_shorten(t['definition'], 18)}\"?",
                         "options": opts, "answer_index": k,
                         "explanation": f"{t['term']}: {t['definition']}"})
        meta = {"title": title, "subtitle": "Business Analysis in Insurance",
                "title_narration": f"Welcome to this session: {title}.",
                "objectives": [f"Explain {s.lower()}" for s in sec_titles[:5]],
                "objectives_narration": "By the end of this session you will be able to " +
                                        "; ".join(s.lower() for s in sec_titles[:5]) + ".",
                "summary": sec_titles[:6],
                "summary_narration": "Let's recap. We covered " + ", ".join(sec_titles) + ".",
                "quiz": quiz}
        return assemble(meta, out_secs, glossary)


def _shorten(s: str, words: int = 12) -> str:
    w = s.rstrip(".").split()
    return " ".join(w[:words]) + ("…" if len(w) > words else "")
