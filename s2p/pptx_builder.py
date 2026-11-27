"""Render a deck dict to .pptx with python-pptx.

Default design reproduces the style of the user's "Template ppt.pptx": cream background,
navy titles, green eyebrow labels, white cards, navy key-point bar, amber section slides,
font "Be Vietnam Pro". Everything is drawn with native, editable shapes.

With --template (a .pptx/.potx that has real layouts with title placeholders) the slides
use those layouts instead, and the body is drawn below the layout's title.

Speaker notes = narration. Per-slide MP3 embedded as audio that starts automatically
when the slide opens (PowerPoint); optional auto-advance when the audio ends.
"""
from __future__ import annotations

import io
import shutil
import subprocess
import tempfile
from pathlib import Path

from lxml import etree
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt


def rgb(h: str) -> RGBColor:
    return RGBColor.from_string(h.lstrip("#").upper())


class Theme:
    """Colours/font taken from the user's template."""

    def __init__(self, primary="14213D", accent="1F7A63", highlight="F2C27A", section="E8A33D",
                 bg="F7F6F1", card="FFFFFC", card_line="E3E1D8", mint="EAF2EE", text="4A5568",
                 font="Be Vietnam Pro"):
        self.primary, self.accent, self.highlight = rgb(primary), rgb(accent), rgb(highlight)
        self.section, self.bg, self.card = rgb(section), rgb(bg), rgb(card)
        self.card_line, self.mint, self.text = rgb(card_line), rgb(mint), rgb(text)
        self.white, self.light_on_dark, self.mint_on_dark = rgb("FFFFFF"), rgb("BFD8D5"), rgb("8FD3BF")
        self.font = font


LABELS = {
    "en": {"section": "SECTION", "objectives": "LEARNING OBJECTIVES", "glossary": "GLOSSARY",
           "summary": "SUMMARY", "quiz": "QUICK CHECK", "answers": "ANSWERS", "step": "STEP",
           "term": "Term", "definition": "Definition", "vi": "Vietnamese", "key": "Key point:"},
    "vi": {"section": "PHẦN", "objectives": "MỤC TIÊU BÀI HỌC", "glossary": "TỪ VỰNG",
           "summary": "TÓM TẮT", "quiz": "KIỂM TRA NHANH", "answers": "ĐÁP ÁN", "step": "BƯỚC",
           "term": "English", "definition": "Định nghĩa", "vi": "Tiếng Việt", "key": "Ghi nhớ:"},
}


class DeckBuilder:
    def __init__(self, template: Path | None = None, theme: Theme | None = None,
                 autoplay: bool = True, auto_advance: bool = False, lang: str = "en"):
        self.th = theme or Theme()
        self.autoplay, self.auto_advance = autoplay, auto_advance
        self.L = LABELS.get(lang, LABELS["en"])
        self.prs, self.templated = None, False
        if template:
            prs = Presentation(str(template))
            if _has_title_layout(prs):
                self.prs, self.templated = prs, True
                _remove_all_slides(prs)
        if self.prs is None:  # no template, or a "drawn" template with no usable layouts
            self.prs = Presentation()
            self.prs.slide_width, self.prs.slide_height = Inches(13.333), Inches(7.5)
        self.W, self.H = self.prs.slide_width, self.prs.slide_height
        self.M = Inches(0.89)
        self._icon = _speaker_icon()
        self.section_no, self.section_title = 0, ""

    # ---------- primitives ----------
    def _layout(self, kind):
        want = {"title": ["title slide"], "body": ["title only", "title and content", "title and body"],
                "blank": ["blank"]}[kind]
        for w in want:
            for l in self.prs.slide_layouts:
                if l.name.lower() == w:
                    return l
        return self.prs.slide_layouts[-1 if kind == "blank" else 0]

    def _new(self, t):
        if not self.templated:
            return self.prs.slides.add_slide(self._layout("blank"))
        return self.prs.slides.add_slide(self._layout("title" if t in ("title", "closing") else "body"))

    def _font(self, run, size, bold=False, color=None, spacing=None):
        run.font.size, run.font.bold, run.font.name = Pt(size), bold, self.th.font
        run.font.color.rgb = color or self.th.text
        if spacing:
            run._r.get_or_add_rPr().set("spc", str(spacing))

    def _text(self, slide, x, y, w, h, text, size=16, bold=False, color=None, align=PP_ALIGN.LEFT,
              anchor=MSO_ANCHOR.TOP, spacing=None, line_spacing=None):
        tb = slide.shapes.add_textbox(x, y, w, h)
        tf = tb.text_frame
        tf.word_wrap, tf.vertical_anchor = True, anchor
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        for i, line in enumerate(text if isinstance(text, list) else [text]):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            if line_spacing:
                p.line_spacing = line_spacing
            self._font(p.add_run(), size, bold, color, spacing)
            p.runs[0].text = line
        _autofit(tf)
        return tb

    def _box(self, slide, x, y, w, h, fill, line=None, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.04):
        s = slide.shapes.add_shape(shape, x, y, w, h)
        s.fill.solid()
        s.fill.fore_color.rgb = fill
        if line is None:
            s.line.fill.background()
        else:
            s.line.color.rgb, s.line.width = line, Pt(1)
        s.shadow.inherit = False
        if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
            s.adjustments[0] = radius
        return s

    def _card(self, slide, x, y, w, h, eyebrow, title, body, mint=False, title_size=15):
        th = self.th
        self._box(slide, x, y, w, h, th.mint if mint else th.card, th.accent if mint else th.card_line)
        pad = Inches(0.22)
        cy = y + pad
        if eyebrow:
            self._text(slide, x + pad, cy, w - 2 * pad, Inches(0.25), eyebrow, 10, True, th.accent)
            cy += Inches(0.32)
        if title:
            self._text(slide, x + pad, cy, w - 2 * pad, Inches(0.6), title, title_size, True, th.primary)
            cy += Inches(0.62) if len(title) > 30 * w / Inches(3.5) else Inches(0.42)
        if body:
            self._text(slide, x + pad, cy, w - 2 * pad, y + h - cy - pad, body, 13, False, th.text,
                       line_spacing=1.15)

    def _header(self, slide, s, eyebrow=None):
        if self.templated and slide.shapes.title is not None:
            slide.shapes.title.text = s["title"]
            ph = slide.shapes.title
            for p in list(slide.placeholders):
                if p.placeholder_format.idx != 0:
                    p._element.getparent().remove(p._element)
            return ph.top + ph.height + Inches(0.3)
        th = self.th
        eb = eyebrow or (f"{self.L['section']} {self.section_no} · {self.section_title}"
                         if self.section_no else "")
        if eb:
            self._text(slide, self.M, Inches(0.6), self.W - 2 * self.M, Inches(0.28), eb.upper(),
                       11, True, th.accent, spacing=150)
        self._text(slide, self.M, Inches(0.95), self.W - 2 * self.M, Inches(0.75), s["title"],
                   30, True, th.primary, anchor=MSO_ANCHOR.TOP)
        return Inches(1.95)

    def _callout(self, slide, text):
        th = self.th
        y, h = Inches(6.05), Inches(0.62)
        bar = self._box(slide, self.M, y, self.W - 2 * self.M, h, th.primary, radius=0.08)
        tf = bar.text_frame
        tf.word_wrap, tf.vertical_anchor = True, MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = Inches(0.25)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        r1, r2 = p.add_run(), p.add_run()
        r1.text, r2.text = self.L["key"] + " ", text
        self._font(r1, 13, True, th.highlight)
        self._font(r2, 13, False, th.white)
        _autofit(tf)

    def _body(self, top, s):
        bottom = Inches(5.8) if s.get("callout") and not self.templated else self.H - Inches(0.7)
        return self.M, top, self.W - 2 * self.M, bottom - top

    def _bg(self, slide, color):
        if not self.templated:
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = color

    # ---------- slide types ----------
    def r_title(self, slide, s, closing=False):
        th = self.th
        if self.templated:
            if slide.shapes.title is not None:
                slide.shapes.title.text = s["title"]
            for ph in slide.placeholders:
                if ph.placeholder_format.idx == 1:
                    ph.text = s.get("subtitle", "")
            return
        self._bg(slide, th.primary)
        if s.get("eyebrow"):
            self._text(slide, self.M, Inches(3.3), self.W - 2 * self.M, Inches(0.3), s["eyebrow"].upper(),
                       12, True, th.mint_on_dark, spacing=150)
        self._text(slide, self.M, Inches(3.7), self.W - 2 * self.M, Inches(1.9), s["title"],
                   48, True, th.white, anchor=MSO_ANCHOR.TOP, line_spacing=1.0)
        if s.get("subtitle"):
            self._text(slide, self.M, Inches(5.75), Inches(10), Inches(0.8), s["subtitle"], 16,
                       False, th.light_on_dark)

    def r_section(self, slide, s):
        th = self.th
        self.section_no += 1
        self.section_title = s["title"]
        if self.templated:
            slide.shapes.title.text = s["title"]
            return
        self._bg(slide, th.section)
        self._text(slide, self.M, Inches(2.7), Inches(10), Inches(0.3),
                   f"{self.L['section']} {self.section_no}", 12, True, th.primary, spacing=150)
        self._text(slide, self.M, Inches(3.1), Inches(10.5), Inches(1.8), s["title"], 44, True,
                   th.primary, line_spacing=1.0)
        if s.get("subtitle"):
            self._text(slide, self.M, Inches(5.0), Inches(10), Inches(0.6), s["subtitle"], 18, True, th.primary)

    def r_bullets(self, slide, s, eyebrow=None, marker="•", numbered=False):
        th = self.th
        x, y, w, h = self._body(self._header(slide, s, eyebrow), s)
        items = s.get("bullets", [])
        if numbered:
            n = max(len(items), 1)
            row = min(h // n, Inches(0.95))
            for i, b in enumerate(items):
                ry = y + i * row
                self._box(slide, x, ry + Inches(0.06), w, row - Inches(0.12), th.card, th.card_line)
                self._text(slide, x + Inches(0.25), ry, Inches(0.6), row, f"{i + 1:02d}", 16, True,
                           th.accent, anchor=MSO_ANCHOR.MIDDLE)
                self._text(slide, x + Inches(0.9), ry, w - Inches(1.1), row, b, 17, True, th.primary,
                           anchor=MSO_ANCHOR.MIDDLE)
            return
        n = len(items)
        size = 20 if n <= 3 else 18 if n <= 5 else 16
        tb = self._text(slide, x, y, min(w, Inches(10.5)), h, items, size, False, th.primary)
        for p in tb.text_frame.paragraphs:
            _bullet(p, marker, th.accent, th.font)
            p.space_after = Pt(size * 0.8)

    def r_concepts(self, slide, s):
        x, y, w, h = self._body(self._header(slide, s), s)
        cs = s["concepts"]
        cols = len(cs) if len(cs) <= 3 else 2
        rows = (len(cs) + cols - 1) // cols
        gap = Inches(0.25)
        cw, ch = (w - gap * (cols - 1)) // cols, min((h - gap * (rows - 1)) // rows, Inches(2.6))
        for i, c in enumerate(cs):
            self._card(slide, x + (i % cols) * (cw + gap), y + (i // cols) * (ch + gap), cw, ch,
                       f"{i + 1:02d}", c["term"], c["definition"], title_size=17)

    def r_stats(self, slide, s):
        th = self.th
        x, y, w, h = self._body(self._header(slide, s), s)
        st = s["stats"]
        gap = Inches(0.4)
        cw = (w - gap * (len(st) - 1)) // len(st)
        rules = [th.primary, th.section, th.accent, th.primary]
        for i, d in enumerate(st):
            cx = x + i * (cw + gap)
            self._box(slide, cx, y, cw, Inches(0.04), rules[i % 4], shape=MSO_SHAPE.RECTANGLE)
            self._text(slide, cx, y + Inches(0.2), cw, Inches(0.9), d["value"], 40, True, th.primary)
            self._text(slide, cx, y + Inches(1.15), cw, Inches(0.35), d["label"], 14, True, th.primary)
            if d.get("detail"):
                self._text(slide, cx, y + Inches(1.5), cw, Inches(1.2), d["detail"], 12, False, th.text)

    def r_process(self, slide, s):
        th = self.th
        top = self._header(slide, s)
        if s.get("mermaid") and self._mermaid(slide, s["mermaid"], top, s):
            return
        x, y, w, h = self._body(top, s)
        steps = s["steps"]
        n = len(steps)
        per_row = n if n <= 5 else (n + 1) // 2
        rows = 1 if n <= 5 else 2
        arrow = Inches(0.45)
        cw = (w - arrow * (per_row - 1)) // per_row
        ch = Inches(1.45)
        vgap = Inches(0.45)
        y0 = y + max(0, (h - (ch * rows + vgap * (rows - 1))) // 3)
        for i, st in enumerate(steps):
            r, c = divmod(i, per_row)
            cx, cy = x + c * (cw + arrow), y0 + r * (ch + vgap)
            self._card(slide, cx, cy, cw, ch, f"{self.L['step']} {i + 1}", None, None)
            self._text(slide, cx + Inches(0.2), cy + Inches(0.52), cw - Inches(0.4), ch - Inches(0.65),
                       st, 13 if per_row >= 5 else 14, True, th.primary)
            if c < per_row - 1 and i < n - 1:
                self._text(slide, cx + cw, cy, arrow, ch, "→", 20, False, th.primary,
                           align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    def _mermaid(self, slide, src, top, s) -> bool:
        mmdc = shutil.which("mmdc")
        if not mmdc:
            return False
        with tempfile.TemporaryDirectory() as td:
            mmd, png = Path(td) / "d.mmd", Path(td) / "d.png"
            mmd.write_text(src, encoding="utf-8")
            r = subprocess.run([mmdc, "-i", str(mmd), "-o", str(png), "-b", "transparent", "-s", "3"],
                               capture_output=True)
            if r.returncode or not png.exists():
                return False
            x, y, w, h = self._body(top, s)
            with Image.open(png) as im:
                k = min(w / im.width, h / im.height)
                pw, ph = int(im.width * k), int(im.height * k)
            slide.shapes.add_picture(str(png), x + (w - pw) // 2, y + (h - ph) // 2, pw, ph)
            return True

    def r_comparison(self, slide, s):
        th = self.th
        x, y, w, h = self._body(self._header(slide, s), s)
        gap = Inches(0.3)
        cw = (w - gap) // 2
        n = max(len(s["left"]), len(s["right"]), 1)
        h = min(h, Inches(1.25) + Inches(0.48) * n)
        for k, (t, items) in enumerate([(s["left_title"], s["left"]), (s["right_title"], s["right"])]):
            cx = x + k * (cw + gap)
            self._box(slide, cx, y, cw, h, th.mint, th.accent)
            self._text(slide, cx + Inches(0.25), y + Inches(0.22), cw - Inches(0.5), Inches(0.4), t,
                       17, True, th.primary)
            tb = self._text(slide, cx + Inches(0.25), y + Inches(0.75), cw - Inches(0.5), h - Inches(0.95),
                            items, 15, False, th.text)
            for p in tb.text_frame.paragraphs:
                _bullet(p, "•", th.accent, th.font)
                p.space_after = Pt(9)

    def r_glossary(self, slide, s):
        th = self.th
        x, y, w, h = self._body(self._header(slide, s, self.L["glossary"]), s)
        terms = s["terms"]
        has_vi = any(t.get("vietnamese") for t in terms)
        cols = [self.L["term"]] + ([self.L["vi"]] if has_vi else []) + [self.L["definition"]]
        widths = [0.22, 0.2, 0.58] if has_vi else [0.28, 0.72]
        tbl = slide.shapes.add_table(len(terms) + 1, len(cols), x, y, w,
                                     min(h, Inches(0.55) * (len(terms) + 1))).table
        tbl.first_row = False
        tbl.horz_banding = False
        for c, f in enumerate(widths):
            tbl.columns[c].width = int(w * f)
        for c, label in enumerate(cols):
            self._cell(tbl.cell(0, c), label, 12, th.accent, True, rgb("E9E7DF"))
        for r, t in enumerate(terms, 1):
            vals = [t["term"]] + ([t.get("vietnamese", "")] if has_vi else []) + [t["definition"]]
            for c, v in enumerate(vals):
                self._cell(tbl.cell(r, c), v, 12, th.primary if c == 0 else th.text, c == 0, th.card)

    def _cell(self, cell, text, size, color, bold, fill):
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
        cell.text = ""
        cell.margin_left = cell.margin_right = Inches(0.12)
        r = cell.text_frame.paragraphs[0].add_run()
        r.text = text
        self._font(r, size, bold, color)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE

    def r_quiz(self, slide, s):
        th = self.th
        x, y, w, h = self._body(self._header(slide, {"title": s["question"]}, self.L["quiz"]), s)
        gap = Inches(0.25)
        ow, oh = (w - gap) // 2, Inches(1.2)
        for i, o in enumerate(s["options"]):
            ox, oy = x + (i % 2) * (ow + gap), y + Inches(0.2) + (i // 2) * (oh + gap)
            self._box(slide, ox, oy, ow, oh, th.card, th.card_line)
            c = self._box(slide, ox + Inches(0.25), oy + (oh - Inches(0.5)) // 2, Inches(0.5), Inches(0.5),
                          th.accent, shape=MSO_SHAPE.OVAL)
            c.text_frame.text = ""
            r = c.text_frame.paragraphs[0].add_run()
            r.text = "ABCD"[i]
            c.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
            self._font(r, 15, True, th.white)
            self._text(slide, ox + Inches(0.95), oy, ow - Inches(1.15), oh, o, 15, True, th.primary,
                       anchor=MSO_ANCHOR.MIDDLE)

    def r_quiz_answers(self, slide, s):
        th = self.th
        x, y, w, h = self._body(self._header(slide, s, self.L["answers"]), s)
        ans = s["answers"]
        row = min(h // max(len(ans), 1), Inches(0.95))
        for i, a in enumerate(ans):
            ry = y + i * row
            self._text(slide, x, ry, Inches(0.6), row, f"{i + 1:02d}", 16, True, th.accent)
            self._text(slide, x + Inches(0.7), ry, w - Inches(0.7), Inches(0.35), a.get("answer", ""),
                       15, True, th.primary)
            self._text(slide, x + Inches(0.7), ry + Inches(0.36), w - Inches(0.7), row - Inches(0.4),
                       a.get("explanation", ""), 12, False, th.text)

    # ---------- audio ----------
    def embed_audio(self, slide, mp3: Path, duration: float):
        size = Inches(0.4)
        x, y = self.W - size - Inches(0.25), self.H - size - Inches(0.2)
        movie = slide.shapes.add_movie(str(mp3), x, y, size, size,
                                       poster_frame_image=io.BytesIO(self._icon), mime_type="audio/mpeg")
        pic = movie._element
        nvpicpr = pic.find(qn("p:nvPicPr"))
        vf = nvpicpr.find(qn("p:nvPr")).find(qn("a:videoFile"))
        rid = vf.get(qn("r:link"))
        vf.tag = qn("a:audioFile")
        audio_rid = slide.part.relate_to(slide.part.related_part(rid), RT.AUDIO)
        vf.set(qn("r:link"), audio_rid)
        slide.part.drop_rel(rid)  # the legacy "video" relationship is no longer referenced
        cnv = nvpicpr.find(qn("p:cNvPr"))
        cnv.set("name", mp3.name)
        sld = slide._element
        old = sld.find(qn("p:timing"))
        if old is not None:
            sld.remove(old)
        dur_ms = int(duration * 1000) if duration else "indefinite"
        sld.append(etree.fromstring(_timing_xml(cnv.get("id"), dur_ms, self.autoplay)))
        if self.auto_advance and duration:
            _set_transition(sld, int(duration * 1000) + 800)

    # ---------- main ----------
    def build(self, deck: dict, audio: dict[int, tuple[Path, float]], out: Path):
        render = {"concepts": self.r_concepts, "process": self.r_process, "stats": self.r_stats,
                  "comparison": self.r_comparison, "glossary": self.r_glossary, "quiz": self.r_quiz,
                  "quiz_answers": self.r_quiz_answers, "section": self.r_section, "bullets": self.r_bullets}
        for i, s in enumerate(deck["slides"]):
            t = s["type"]
            slide = self._new(t)
            if t in ("title", "closing"):
                self.r_title(slide, s, closing=(t == "closing"))
            elif t == "objectives":
                self.section_no = 0
                self.r_bullets(slide, s, eyebrow=self.L["objectives"], numbered=True)
            elif t == "summary":
                self.r_bullets(slide, s, eyebrow=self.L["summary"], marker="✓")
            else:
                render[t](slide, s)
            if s.get("callout") and t not in ("title", "closing", "section"):
                self._callout(slide, s["callout"])
            if t not in ("title", "closing", "section") and not self.templated:
                self._text(slide, self.W - self.M - Inches(1.2), Inches(0.6), Inches(1.2), Inches(0.28),
                           str(i + 1), 10, False, self.th.text, align=PP_ALIGN.RIGHT)
            slide.notes_slide.notes_text_frame.text = s.get("narration", "")
            if i in audio:
                self.embed_audio(slide, *audio[i])
        self.prs.save(str(out))


# ---------- XML helpers ----------
def _timing_xml(spid: str, dur, autoplay: bool) -> str:
    ns = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
    play = ""
    if autoplay:
        play = (
            '<p:par><p:cTn id="2" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>'
            '<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>'
            '<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            '<p:par><p:cTn id="4" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" '
            'nodeType="afterEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            f'<p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="5" dur="{dur}" fill="hold"/>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:cmd>'
            '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>')
    return (
        f'<p:timing {ns}><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">'
        f'<p:childTnLst>{play}'
        '<p:audio><p:cMediaNode vol="80000" showWhenStopped="0"><p:cTn id="6" fill="hold" display="0">'
        '<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:endCondLst>'
        '<p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst></p:cTn>'
        f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cMediaNode></p:audio>'
        '</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>')


def _set_transition(sld, adv_ms: int):
    old = sld.find(qn("p:transition"))
    if old is not None:
        sld.remove(old)
    tr = etree.Element(qn("p:transition"), advTm=str(adv_ms))
    timing = sld.find(qn("p:timing"))
    if timing is not None:
        timing.addprevious(tr)
    else:
        sld.find(qn("p:clrMapOvr")).addnext(tr)


def _bullet(p, char, color, font):
    pPr = p._p.get_or_add_pPr()
    pPr.set("marL", str(Inches(0.4)))
    pPr.set("indent", str(-Inches(0.32)))
    clr = etree.SubElement(pPr, qn("a:buClr"))
    etree.SubElement(clr, qn("a:srgbClr")).set("val", str(color))
    etree.SubElement(pPr, qn("a:buFont")).set("typeface", font)
    etree.SubElement(pPr, qn("a:buChar")).set("char", char)


def _autofit(tf):
    """normAutofit: PowerPoint shrinks text that overflows its box."""
    bp = tf._txBody.find(qn("a:bodyPr"))
    for child in list(bp):
        if child.tag in (qn("a:spAutoFit"), qn("a:noAutofit"), qn("a:normAutofit")):
            bp.remove(child)
    etree.SubElement(bp, qn("a:normAutofit"))


def _has_title_layout(prs) -> bool:
    for l in prs.slide_layouts:
        if l.name.lower() in ("title only", "title and content") and any(
                ph.placeholder_format.idx == 0 for ph in l.placeholders):
            return True
    return False


def _remove_all_slides(prs):
    lst = prs.slides._sldIdLst
    for sid in list(lst):
        prs.part.drop_rel(sid.rId)
        lst.remove(sid)


def _speaker_icon() -> bytes:
    im = Image.new("RGBA", (128, 128), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.ellipse((0, 0, 127, 127), fill=(31, 122, 99, 255))
    d.polygon([(30, 52), (48, 52), (70, 32), (70, 96), (48, 76), (30, 76)], fill="white")
    d.arc((62, 40, 94, 88), -50, 50, fill="white", width=6)
    d.arc((60, 28, 108, 100), -50, 50, fill="white", width=6)
    buf = io.BytesIO()
    im.save(buf, "PNG")
    return buf.getvalue()
