"""inklab — 中核二三 ITER 汇报 PPTX 引擎 v3「墨纸 · 冷冽工业」
Paper + ink, one loud signal colour (brand blue; party pages red), HUD chrome that persists through Morph,
and a motion grammar ported from the H1 web deck: scan / shutter transitions, redact, glitch, scramble,
count-up, line draw, blink cursor, spin, photo develop.  python-pptx + raw OOXML timing."""
import os, random
import numpy as np
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_PATTERN
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from PIL import Image, ImageDraw, ImageFont, ImageOps

# ------------------------------------------------------------------ tokens
PAPER, PAPER2, INK, INK2, MUTE, LINE, WHITE = "F6F5F2", "E8E6E1", "111111", "55534F", "9C9992", "D3D0C9", "FFFFFF"
BLUE, RED, VOLT = "004EA1", "C8102E", "C9E836"
SIG = BLUE                      # the one loud colour; set_signal(RED) on party pages
DISP, DISPL, CN, MONO = "Bahnschrift", "Bahnschrift Light", "微软雅黑", "Consolas"
FONT_DISPLAY = None             # Montserrat ExtraBold TTF for giant(); falls back to Noto Sans CJK Black

prs = BLANK = None
ASSETS, TOTAL, SECTIONS, SLIDES = ".", 1, [], []
MARK = ("ITER · CNI23", "TOKAMAK ASSEMBLY · 2025", "ANNUAL", "REVIEW")
COMPILED = "CNI23"
BG = {"torus": "k_torus", "torus_sec": "k_torus_sec", "paper": "k_paper"}


def init(assets_dir, total, sections, mark=None, compiled=None):
    """sections: [(code, no, en), ...] — drives the progress dots, the bottom-left tag and scan codes"""
    global prs, BLANK, ASSETS, TOTAL, SECTIONS, SLIDES, MARK, COMPILED
    prs = Presentation(); prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    BLANK = prs.slide_layouts[6]
    ASSETS, TOTAL, SECTIONS, SLIDES = assets_dir, total, sections, []
    if mark: MARK = mark
    if compiled: COMPILED = compiled
    return prs


def set_signal(col):
    global SIG
    SIG = col


def px(v): return v / 144.0          # design in 1920x1080 px, place in inches


# ------------------------------------------------------------------ primitives
def hexrgb(h): return RGBColor.from_string(h)


def _alpha(parent, a):
    srgb = parent.find(qn("a:srgbClr"))
    for o in srgb.findall(qn("a:alpha")): srgb.remove(o)
    etree.SubElement(srgb, qn("a:alpha"), val=str(int(a * 1000)))


def fill(sp, col, alpha=None):
    sp.fill.solid(); sp.fill.fore_color.rgb = hexrgb(col)
    if alpha is not None: _alpha(sp._element.spPr.find(qn("a:solidFill")), alpha)


def line(sp, col=None, w=0.75, dash=None):
    if col is None: sp.line.fill.background(); return
    sp.line.color.rgb = hexrgb(col); sp.line.width = Pt(w)
    if dash: etree.SubElement(sp._element.spPr.find(qn("a:ln")), qn("a:prstDash"), val=dash)


def box(s, x, y, w, h, col=None, alpha=None, ln=None, lw=1.0, shape=MSO_SHAPE.RECTANGLE, dash=None, rot=0, name=None):
    sp = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if col: fill(sp, col, alpha)
    else: sp.fill.background()
    if ln: line(sp, ln, lw, dash)
    else: line(sp)
    if rot: sp.rotation = rot
    sp.text_frame.text = ""
    if name: sp.name = name
    return sp


def hatch(s, x, y, w, h, col=INK, bg=None, ln=INK, lw=1.5):
    """diagonal-hatched block (native pattern fill) — 'forecast / other' segment"""
    sp = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.fill.patterned(); sp.fill.pattern = MSO_PATTERN.WIDE_UPWARD_DIAGONAL
    sp.fill.fore_color.rgb = hexrgb(col); sp.fill.back_color.rgb = hexrgb(bg or PAPER)
    line(sp, ln, lw); sp.text_frame.text = ""
    return sp


def R(t, sz, col=INK, b=False, font=CN, **ex): return (t, sz, col, b, font, ex)


def text(s, x, y, w, h, paras, align="l", anchor="t", name=None, spacing=None, wrap=True):
    """paras: [ [runs] | {"runs":[...], "before":pt, "after":pt, "ls":x} ];  run = R(txt, size, col, bold, font, spc=, alpha=, outline=)"""
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = wrap
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT, "j": PP_ALIGN.JUSTIFY}[align]
        if spacing: p.line_spacing = spacing
        runs = para if isinstance(para, list) else para["runs"]
        if isinstance(para, dict):
            if "before" in para: p.space_before = Pt(para["before"])
            if "after" in para: p.space_after = Pt(para["after"])
            if "ls" in para: p.line_spacing = para["ls"]
        for (t, sz, col, b, font, ex) in runs:
            r = p.add_run(); r.text = t
            r.font.size = Pt(sz); r.font.bold = b; r.font.color.rgb = hexrgb(col)
            rPr = r._r.get_or_add_rPr()
            for tg in ("a:latin", "a:ea", "a:cs"):
                e = rPr.find(qn(tg))
                if e is None: e = etree.SubElement(rPr, qn(tg))
                e.set("typeface", font)
            if "spc" in ex: rPr.set("spc", str(int(ex["spc"] * 100)))
            if "alpha" in ex: _alpha(rPr.find(qn("a:solidFill")), ex["alpha"])
            if ex.get("outline"):
                sf = rPr.find(qn("a:solidFill")); rPr.remove(sf)
                ln = etree.Element(qn("a:ln"), w=str(Pt(ex["outline"])))
                lf = etree.SubElement(ln, qn("a:solidFill")); etree.SubElement(lf, qn("a:srgbClr"), val=col)
                rPr.insert(0, ln); rPr.insert(1, etree.Element(qn("a:noFill")))
    if name: tb.name = name
    return tb


def polyline(s, pts, col=INK, w=1.0, dash=None):
    fb = s.shapes.build_freeform(Inches(pts[0][0]), Inches(pts[0][1]), scale=1.0)
    fb.add_line_segments([(Inches(x), Inches(y)) for x, y in pts[1:]], close=False)
    sp = fb.convert_to_shape(); sp.fill.background(); sp.line.color.rgb = hexrgb(col); sp.line.width = Pt(w)
    if dash: etree.SubElement(sp._element.spPr.find(qn("a:ln")), qn("a:prstDash"), val=dash)
    return sp


def picture(s, path, x, y, w, h, crop=True):
    iw, ih = Image.open(path).size
    p = s.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))
    if crop:
        tr, ir = w / h, iw / ih
        if ir > tr: c = (1 - tr / ir) / 2; p.crop_left = p.crop_right = c
        else: c = (1 - ir / tr) / 2; p.crop_top = p.crop_bottom = c
    return p


def A(an, sh, kind, d=0, du=600):
    """register an effect. entrance: fade rise left scale wipeL wipeR wipeT wipeB zoomS circle barn appear flyB
    exit: xfade xwipe xwipeR xbarn xbarnV xhide   path: 'path:M 0 0 L 1.4 0 E'   loop: 'spin:ms' 'blink:ms' 'pulse:ms'"""
    an.append((sh.shape_id, kind, d, du)); return sh


# ------------------------------------------------------------------ timing XML
class _Ctr:
    def __init__(self): self.n = 4
    def id(self): self.n += 1; return self.n


def _tgt(sp): return f'<p:tgtEl><p:spTgt spid="{sp}"/></p:tgtEl>'


def _vis(t, sp, val="visible", at=0):
    return (f'<p:set><p:cBhvr><p:cTn id="{t.id()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="{at}"/></p:stCondLst></p:cTn>{_tgt(sp)}'
            f'<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="{val}"/></p:to></p:set>')


def _fx(t, sp, filt, dur, out=False):
    return f'<p:animEffect transition="{"out" if out else "in"}" filter="{filt}"><p:cBhvr><p:cTn id="{t.id()}" dur="{dur}"/>{_tgt(sp)}</p:cBhvr></p:animEffect>'


def _prop(t, sp, attr, a, b, dur):
    return (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{t.id()}" dur="{dur}" fill="hold"/>{_tgt(sp)}'
            f'<p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>'
            f'<p:tav tm="0"><p:val><p:strVal val="{a}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="{b}"/></p:val></p:tav></p:tavLst></p:anim>')


def _par(t, cls, pid, sub, delay, body, ease=""):
    return (f'<p:par><p:cTn id="{t.id()}" presetID="{pid}" presetClass="{cls}" presetSubtype="{sub}" fill="hold"{ease} nodeType="withEffect">'
            f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>{body}</p:childTnLst></p:cTn></p:par>')


def _effect(t, sp, kind, d, du):
    dec = ' decel="100000"'
    if kind.startswith("path:"):
        body = (f'<p:animMotion origin="layout" path="{kind[5:]}" pathEditMode="relative" ptsTypes=""><p:cBhvr>'
                f'<p:cTn id="{t.id()}" dur="{du}" fill="hold"/>{_tgt(sp)}<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>'
                f'</p:cBhvr><p:rCtr x="0" y="0"/></p:animMotion>')
        return _par(t, "path", 0, 0, d, body, ' accel="40000" decel="20000"')
    if ":" in kind:                                 # looping emphasis
        k, ms = kind.split(":"); ms = int(ms)
        if k == "spin":
            body = (f'<p:animRot by="21600000"><p:cBhvr><p:cTn id="{t.id()}" dur="{ms}" repeatCount="indefinite" fill="hold"/>{_tgt(sp)}'
                    f'<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>')
            return _par(t, "emph", 8, 0, d, body)
        if k == "blink":
            body = (f'<p:anim calcmode="discrete" valueType="str"><p:cBhvr override="childStyle"><p:cTn id="{t.id()}" dur="{ms}" repeatCount="indefinite" fill="hold"/>{_tgt(sp)}'
                    f'<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>'
                    f'<p:tav tm="0"><p:val><p:strVal val="visible"/></p:val></p:tav><p:tav tm="50000"><p:val><p:strVal val="hidden"/></p:val></p:tav></p:tavLst></p:anim>')
            return _par(t, "emph", 35, 0, d, body)
        if k == "pulse":
            body = (f'<p:animScale><p:cBhvr><p:cTn id="{t.id()}" dur="{ms}" autoRev="1" repeatCount="indefinite" fill="hold"/>{_tgt(sp)}</p:cBhvr>'
                    f'<p:by x="112000" y="112000"/></p:animScale>')
            return _par(t, "emph", 6, 0, d, body)
        raise ValueError(kind)
    if kind.startswith("x"):                        # exits
        if kind == "xhide": return _par(t, "exit", 1, 0, d, _vis(t, sp, "hidden"))
        filt = {"xfade": "fade", "xwipe": "wipe(left)", "xwipeR": "wipe(right)", "xbarn": "barn(inHorizontal)", "xbarnV": "barn(inVertical)"}[kind]
        pid = {"xfade": 10, "xwipe": 22, "xwipeR": 22, "xbarn": 16, "xbarnV": 16}[kind]
        return _par(t, "exit", pid, 0, d, _fx(t, sp, filt, du, out=True) + _vis(t, sp, "hidden", max(du - 1, 0)))
    v = _vis(t, sp)
    if kind == "appear": return _par(t, "entr", 1, 0, d, v)
    if kind == "fade": return _par(t, "entr", 10, 0, d, v + _fx(t, sp, "fade", du))
    if kind in ("wipeL", "wipeR", "wipeT", "wipeB"):
        f, sub = {"wipeL": ("wipe(left)", 8), "wipeR": ("wipe(right)", 2), "wipeT": ("wipe(up)", 1), "wipeB": ("wipe(down)", 4)}[kind]
        return _par(t, "entr", 22, sub, d, v + _fx(t, sp, f, du))
    if kind == "circle": return _par(t, "entr", 6, 16, d, v + _fx(t, sp, "circle(in)", du), dec)
    if kind == "barn": return _par(t, "entr", 16, 21, d, v + _fx(t, sp, "barn(outVertical)", du), dec)
    if kind == "rise":
        return _par(t, "entr", 42, 0, d, v + _fx(t, sp, "fade", du) + _prop(t, sp, "ppt_x", "#ppt_x", "#ppt_x", du) + _prop(t, sp, "ppt_y", "#ppt_y+.045", "#ppt_y", du), dec)
    if kind == "left":
        return _par(t, "entr", 42, 0, d, v + _fx(t, sp, "fade", du) + _prop(t, sp, "ppt_x", "#ppt_x-.04", "#ppt_x", du) + _prop(t, sp, "ppt_y", "#ppt_y", "#ppt_y", du), dec)
    if kind == "scale":
        return _par(t, "entr", 53, 16, d, v + _prop(t, sp, "ppt_w", "#ppt_w*1.08", "#ppt_w", du) + _prop(t, sp, "ppt_h", "#ppt_h*1.08", "#ppt_h", du) + _fx(t, sp, "fade", du), dec)
    if kind == "zoomS":
        return _par(t, "entr", 53, 16, d, v + _prop(t, sp, "ppt_w", "0", "#ppt_w", du) + _prop(t, sp, "ppt_h", "0", "#ppt_h", du), dec)
    if kind == "flyB":
        return _par(t, "entr", 2, 4, d, v + _prop(t, sp, "ppt_x", "#ppt_x", "#ppt_x", du) + _prop(t, sp, "ppt_y", "1+#ppt_h/2", "#ppt_y", du), dec)
    raise ValueError(kind)


def _timing(video_id, effects):
    t = _Ctr(); vid = media = ""
    if video_id is not None:
        vid = (f'<p:par><p:cTn id="{t.id()}" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="withEffect">'
               f'<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr>'
               f'<p:cTn id="{t.id()}" dur="10000" fill="hold"/>{_tgt(video_id)}</p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>')
    pars = "".join(_effect(t, sp, k, d, du) for (sp, k, d, du) in sorted(effects, key=lambda e: e[2]))
    if video_id is not None:
        media = (f'<p:video><p:cMediaNode vol="0" mute="1"><p:cTn id="{t.id()}" repeatCount="indefinite" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn>'
                 f'{_tgt(video_id)}</p:cMediaNode></p:video>')
    return ('<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
            '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
            '<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>'
            f'<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>{vid}{pars}</p:childTnLst></p:cTn></p:par>'
            '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>'
            '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
            '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
            f'{media}</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>')


_TRANS = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
          '<mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">'
          '<p:transition xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" spd="slow" p14:dur="{d}"><p159:morph option="byObject"/></p:transition></mc:Choice>'
          '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>')


def finalize(out, morph_ms=900):
    for (s, v, an, movie) in SLIDES:
        el = s._element
        for o in el.findall(qn("p:timing")): el.remove(o)
        tree = s.shapes._spTree; tree.remove(v._element); tree.insert(2, v._element)
        el.append(etree.fromstring(_TRANS.format(d=morph_ms)))
        el.append(etree.fromstring(_timing(v.shape_id if movie else None, an)))
    prs.save(out); return out


def final_state(out):
    """QA only: drop every shape that exits, so the static render shows each page's end state. Call after finalize()."""
    for (s, v, an, movie) in SLIDES:
        gone = {sp for (sp, k, d, du) in an if k.startswith("x")}
        for o in s._element.findall(qn("p:timing")): s._element.remove(o)
        for sh in list(s.shapes):
            if sh.shape_id in gone: sh._element.getparent().remove(sh._element)
    prs.save(out); return out


# ------------------------------------------------------------------ atoms
def tag(s, x, y, label, kind="ink", sz=8, w=None, h=0.23):
    """ink block / 'o' outline / 's' signal / 'v' volt / 'paper'; returns (block, text) — animate both"""
    w = w or (0.16 + 0.083 * len(label) * sz / 8)
    bg, fg, ln = {"ink": (INK, PAPER, None), "o": (None, INK, INK), "s": (SIG, PAPER, None), "v": (VOLT, INK, None), "paper": (PAPER, INK, None)}[kind]
    b = box(s, x, y, w, h, bg, ln=ln, lw=1.1)
    t = text(s, x, y, w, h, [[R(label.upper(), sz, fg, True, DISP, spc=1.2)]], align="c", anchor="m")
    return b, t


def kicker(s, x, y, w, plain, bold=None, col=INK2, sz=8):
    """mono, wide-tracked caps; optional bold lead in ink"""
    runs = ([R(bold.upper() + "  ·  ", sz, INK, True, MONO, spc=3)] if bold else []) + [R(plain.upper(), sz, col, False, MONO, spc=3)]
    return text(s, x, y, w, 0.25, [runs])


def hair(s, x, y, w, col=LINE, t=0.008): return box(s, x, y, w, t, col)
def vhair(s, x, y, h, col=LINE, t=0.008): return box(s, x, y, t, h, col)
def rule(s, x, y, w, ink=True): return box(s, x, y, w, 0.02 if ink else 0.008, INK if ink else LINE)


def num(s, x, y, w, h, value, size=72, col=INK, small=None, small_col=INK, align="l", font=DISP, bold=True, outline=None):
    """tabular display figure; small = trailing unit in CN"""
    runs = [R(value, size, col, bold, font, spc=-size * 0.02, **({"outline": outline} if outline else {}))]
    if small: runs.append(R(small, size * 0.42, small_col, True, CN))
    return text(s, x, y, w, h, [runs], align=align, anchor="b")


def glyph(s, x, y, h, col=PAPER):
    """deck glyph: ring + D-block (tokamak section), one group"""
    g = s.shapes.add_group_shape(); u = h / 64
    ring = g.shapes.add_shape(MSO_SHAPE.DONUT, Inches(x + 10 * u), Inches(y + 10 * u), Inches(44 * u), Inches(44 * u))
    ring.adjustments[0] = 0.23; fill(ring, col); line(ring)
    dd = g.shapes.add_shape(MSO_SHAPE.FLOWCHART_DELAY, Inches(x + 72 * u), Inches(y + 8 * u), Inches(38 * u), Inches(48 * u))
    fill(dd, col); line(dd)
    return g


def plate(s, an, x, y, role, name, d=0, sq=0.68):
    """name plate: ink square with glyph + role / name over a heavy rule"""
    A(an, box(s, x, y, sq, sq, INK), "wipeL", d, 450)
    A(an, glyph(s, x + sq * 0.12, y + sq * 0.3, sq * 0.4), "fade", d + 300, 400)
    t = text(s, x + sq + 0.12, y + 0.02, 4.6, sq - 0.04, [[R(role.upper(), 10, INK, False, DISP, spc=1)], [R(name, 22, INK, True, CN, spc=2)]], anchor="m", spacing=1.05)
    A(an, t, "left", d + 150, 600)
    A(an, box(s, x + sq + 0.12, y + sq - 0.025, 4.0, 0.025, INK), "wipeL", d + 200, 600)
    return t


def callout(s, an, pts, title, sub, tx, ty, d=0, signal=False, align="l"):
    """leader line (draws on) ending at a two-line callout; first point gets a dot"""
    A(an, polyline(s, pts, INK, 1.0), "wipeL" if pts[-1][0] >= pts[0][0] else "wipeR", d, 700)
    r = 0.055 if signal else 0.045
    A(an, box(s, pts[0][0] - r, pts[0][1] - r, 2 * r, 2 * r, SIG if signal else INK, shape=MSO_SHAPE.OVAL), "zoomS", d, 300)
    t = text(s, tx, ty, 2.4, 0.4, [[R(title.upper(), 10, INK, True, DISP, spc=1.5)], [R(sub.upper(), 7, MUTE, False, MONO, spc=2)]], align=align, spacing=1.15)
    A(an, t, "fade", d + 500, 500)


def photo(s, an, path, x, y, w, h, label=None, cn=None, d=0, develop=True):
    """grayscale print with corner ticks + mono label; develops into colour after it lands"""
    gp = os.path.splitext(path)[0] + "_g.jpg"
    if not os.path.exists(gp):
        ImageOps.autocontrast(Image.open(path).convert("L"), cutoff=1).convert("RGB").save(gp, quality=92)
    A(an, picture(s, gp, x, y, w, h), "scale", d, 900)
    if develop: A(an, picture(s, path, x, y, w, h), "fade", d + 1500, 1600)
    for (cx, cy, sx, sy) in ((x + 0.07, y + 0.07, 1, 1), (x + w - 0.07, y + h - 0.07, -1, -1)):
        A(an, polyline(s, [(cx, cy + sy * 0.12), (cx, cy), (cx + sx * 0.12, cy)], PAPER, 1.5), "fade", d + 600, 300)
    if label:
        b, t = tag(s, x, y + h - 0.2, label, "ink", 7, h=0.2); A(an, b, "wipeL", d + 500, 300); A(an, t, "fade", d + 650, 300)
    if cn:
        w2 = 0.2 + 0.15 * len(cn)
        A(an, box(s, x + w - w2, y, w2, 0.24, PAPER), "wipeR", d + 500, 300)
        A(an, text(s, x + w - w2, y, w2, 0.24, [[R(cn, 9, INK, True, CN, spc=1)]], align="c", anchor="m"), "fade", d + 650, 300)


def body(items, sz=11, col=INK2, ls=1.6, gap=6, bold_col=INK):
    """paragraphs; item = str or (bold lead, rest)"""
    out = []
    for i, it in enumerate(items):
        runs = [R(it[0], sz, bold_col, True, CN), R(it[1], sz, col, False, CN)] if isinstance(it, tuple) else [R(it, sz, col, False, CN)]
        out.append({"runs": runs, "before": 0 if i == 0 else gap, "ls": ls})
    return out


# ------------------------------------------------------------------ composite motion
def redact(s, an, tb, d=0, bar=None, pad=(0.04, 0.03), dur=900):
    """ink bar wipes over the whole box, text appears under it, bar pulls away to the right"""
    x, y, w, h = [v / 914400 for v in (tb.left, tb.top, tb.width, tb.height)]
    b = box(s, x - pad[0], y - pad[1], w + 2 * pad[0], h + 2 * pad[1], bar or INK); half = dur // 2
    A(an, b, "wipeL", d, half - 40); A(an, tb, "appear", d + half - 30, 1); A(an, b, "xwipe", d + half + 30, half)
    return b


def fit_redact(s, an, tb, d=0, bar=None, chars=None, sz=None):
    """redact with the bar trimmed to the text length (CJK char = 1, latin ≈ 0.55)"""
    x, y, w, h = [v / 914400 for v in (tb.left, tb.top, tb.width, tb.height)]
    if chars and sz: w = min(w, chars * sz / 72 * 1.04 + 0.08)
    b = box(s, x - 0.05, y + h * 0.08, w + 0.1, h * 0.84, bar or INK)
    A(an, b, "wipeL", d, 410); A(an, tb, "appear", d + 420, 1); A(an, b, "xwipe", d + 480, 430)
    return b


def glitch(s, an, make, d=0, ghosts=((-0.16, "sig"), (0.13, "ink"), (-0.05, "ink"))):
    """make(dx, colour) builds one copy; three offset ghosts flash ~70 ms each, then the clean copy lands"""
    t = d
    for dx, c in ghosts:
        g = make(dx, SIG if c == "sig" else INK); A(an, g, "appear", t, 1); A(an, g, "xhide", t + 70, 1); t += 70
    final = make(0, None); A(an, final, "appear", t, 1)
    return final


def slice_bars(s, an, x, y, w, h, d=0, n=3, seed=1):
    rnd = random.Random(seed)
    for k in range(n):
        b = box(s, x + rnd.uniform(-0.2, 0.4), y + rnd.random() * h, w * rnd.uniform(.35, .9), rnd.choice([0.03, 0.05, 0.09]), SIG if k % 2 == 0 else INK)
        A(an, b, "appear", d + k * 60, 1); A(an, b, "xhide", d + k * 60 + 80, 1)


GL = "ABCDEFGHJKLMNPQRSTUVWXYZ0123456789/#+"
def scramble(s, an, x, y, w, h, final, size, col=INK, font=MONO, bold=True, d=0, steps=6, step_ms=70, spc=2, align="l", seed=3):
    """decoding text: random glyphs resolve left-to-right into `final`"""
    rnd = random.Random(seed); n = len(final)
    for k in range(steps):
        p = (k + 1) / (steps + 1)
        out = "".join(c if (c == " " or i < p * n) else rnd.choice(GL) for i, c in enumerate(final))
        tb = text(s, x, y, w, h, [[R(out, size, col, bold, font, spc=spc)]], align=align, anchor="m")
        A(an, tb, "appear", d + k * step_ms, 1); A(an, tb, "xhide", d + (k + 1) * step_ms, 1)
    tb = text(s, x, y, w, h, [[R(final, size, col, bold, font, spc=spc)]], align=align, anchor="m")
    A(an, tb, "appear", d + steps * step_ms, 1)
    return tb


def countup(s, an, make, value, d=0, frames=9, dur=1100, dec=0, sep=False, pre="", suf=""):
    """make(text) builds the number box; ease-out frames flash in place, the final value stays (top-most)"""
    fmt = lambda v: pre + (f"{v:,.{dec}f}" if sep else f"{v:.{dec}f}") + suf
    step = dur // frames
    for k in range(frames):
        e = 1 - (1 - (k + 1) / (frames + 1)) ** 4
        tb = make(fmt(value * e)); A(an, tb, "appear", d + k * step, 1); A(an, tb, "xhide", d + (k + 1) * step, 1)
    tb = make(fmt(value)); A(an, tb, "appear", d + frames * step, 1)
    return tb


def strike(s, an, tb, label=None, d=0, col=INK):
    """heavy bar slides through a word, tiny mono label at its end"""
    x, y, w, h = [v / 914400 for v in (tb.left, tb.top, tb.width, tb.height)]
    A(an, box(s, x - 0.1, y + h * 0.42, w + 0.2, h * 0.2, col), "wipeL", d, 500)
    if label:
        A(an, text(s, x - 0.1, y + h * 0.42, w + 0.12, h * 0.2, [[R(label.upper(), 6.5, PAPER, True, MONO, spc=2)]], align="r", anchor="m"), "fade", d + 450, 300)


def scan_open(s, an, code, d=0):
    """page arrives sealed in ink with a centred mono code, then splits open from the centre line"""
    b = box(s, 0, 0, 13.333, 7.5, INK)
    t = text(s, 0, 3.4, 13.333, 0.7, [[R(code.upper(), 18, PAPER, True, MONO, spc=9)]], align="c", anchor="m")
    A(an, t, "xhide", d + 380, 1); A(an, b, "xbarn", d + 420, 650)


def shutter(s, an, d=0, rev=False):
    """soft ink bars sweep across the page as it lands (motion path, off-page to off-page)"""
    for (top, hh, dl) in ((0.18, 0.62, 0), (0.44, 0.15, 50), (0.61, 0.97, 20), (0.82, 0.25, 80)):
        b = box(s, -6.5 if not rev else 13.6, 7.5 * top, 6.2, hh, INK)
        etree.SubElement(etree.SubElement(b._element.spPr, qn("a:effectLst")), qn("a:softEdge"), rad=str(Pt(6)))
        A(an, b, f"path:M 0 0 L {1.55 if not rev else -1.55} 0 E", d + dl, 620)


def blink_cursor(s, an, x, y, h=0.17, d=0, col=None):
    c = box(s, x, y, 0.02, h, col or SIG); A(an, c, "blink:1000", d, 1); return c


def rings(s, an, cx, cy, radii, d=0, spin_ms=60000):
    """concentric hairline rings; the second one is dashed and turns slowly"""
    for i, r in enumerate(radii):
        o = box(s, cx - r, cy - r, 2 * r, 2 * r, None, ln=LINE, lw=0.9, shape=MSO_SHAPE.OVAL, dash="dash" if i == 1 else None)
        A(an, o, "fade", d + i * 60, 900)
        if i == 1: A(an, o, f"spin:{spin_ms}", d, 1)


# ------------------------------------------------------------------ HUD chrome (persistent '!!' objects → Morph glides between pages)
def page(n, bg="paper", sec=0, cap=None, enter="shutter"):
    """bg: torus | torus_sec | paper.  sec: index into SECTIONS.  cap: (cn, en) caption.  enter: 'shutter' | 'scan' | None"""
    s = prs.slides.add_slide(BLANK)
    name = BG[bg]; mp4 = f"{ASSETS}/{name}.mp4"; movie = os.path.exists(mp4)
    if movie: v = s.shapes.add_movie(mp4, 0, 0, prs.slide_width, prs.slide_height, poster_frame_image=f"{ASSETS}/{name}.png", mime_type="video/mp4")
    else: v = s.shapes.add_picture(f"{ASSETS}/{name}.png", 0, 0, prs.slide_width, prs.slide_height)
    v.name = "!!bg"
    an = []
    gap = 0.014; tw = (13.333 - gap * (TOTAL - 1)) / TOTAL
    for i in range(TOTAL):
        box(s, i * (tw + gap), 0, tw, 0.022, INK if i < n - 1 else (SIG if i == n - 1 else LINE), name=f"!!tk{i}")
    lg = s.shapes.add_picture(f"{ASSETS}/logo.png", Inches(0.67), Inches(0.36), Inches(1.32)); lg.name = "!!logo"
    vhair(s, 2.16, 0.4, 0.5, INK, 0.012).name = "!!mkl"
    text(s, 2.3, 0.33, 3.5, 0.3, [[R(MARK[0], 15, INK, True, DISP, spc=0.3)]], name="!!mk1")
    text(s, 2.31, 0.6, 3.5, 0.18, [[R(MARK[1], 6.5, INK, True, DISP, spc=1)]], name="!!mk2")
    text(s, 2.3, 0.73, 3.5, 0.26, [[R(MARK[2] + " ", 12, INK, False, DISPL, spc=0.5), R(MARK[3], 12, INK, True, DISP, spc=0.5)]], name="!!mk3")
    ns = len(SECTIONS)
    for i in range(ns - 1, -1, -1):
        cx = 12.68 - (ns - 1 - i) * 0.3
        if i == sec:
            box(s, cx - 0.06, 0.37, 0.12, 0.12, None, ln=SIG, lw=1.5, shape=MSO_SHAPE.OVAL, name=f"!!pd{i}")
            box(s, cx - 0.03, 0.4, 0.06, 0.06, SIG, shape=MSO_SHAPE.OVAL, name="!!pdc")
        else:
            box(s, cx - 0.025, 0.405, 0.05, 0.05, SIG, alpha=100 if i < sec else 35, shape=MSO_SHAPE.OVAL, name=f"!!pd{i}")
        if i < ns - 1: box(s, cx + 0.07, 0.425, 0.16, 0.012, SIG, alpha=100 if i < sec else 25, name=f"!!ps{i}")
    code, no, en = SECTIONS[sec]
    text(s, 8.7, 0.55, 4.0, 0.2, [[R(f"{no} · {en}".upper(), 7, INK2, False, MONO, spc=2.5)]], align="r", name="!!plbl")
    b, t = tag(s, 0.67, 6.98, code, "ink", 7, w=0.58, h=0.2); b.name = "!!ctb"; t.name = "!!ctt"
    text(s, 1.36, 6.98, 2.4, 0.2, [[R(f"{n:02d} / {TOTAL:02d}", 8, INK2, False, MONO, spc=2.5), R("    INDEX", 7, MUTE, False, MONO, spc=2.5)]], anchor="m", name="!!cnt")
    text(s, 9.6, 6.98, 2.85, 0.2, [[R("COMPILED BY ", 8, INK, False, DISP, spc=0.8), R(COMPILED, 8, INK, True, DISP, spc=0.8)]], align="r", anchor="m", name="!!cred")
    box(s, 12.52, 7.06, 0.15, 0.03, INK, name="!!credb")
    if cap:
        cn, en_ = cap
        A(an, text(s, 3.2, 6.82, 6.93, 0.25, [[R(cn, 12, INK, False, CN, spc=1.8)]], align="c", anchor="m"), "wipeL", 500, 900)
        text(s, 3.2, 7.1, 6.93, 0.16, [[R(en_.upper(), 6, MUTE, False, MONO, spc=3.5)]], align="c", anchor="m")
        wcn = sum(1.0 if ord(c) > 255 else 0.55 for c in cn) * 12 / 72 * 1.12 + len(cn) * 1.8 / 72
        blink_cursor(s, an, 3.2 + 6.93 / 2 + wcn / 2 + 0.05, 6.86, 0.17, 1300)
    if enter == "scan": scan_open(s, an, f"{no} · {code}")
    elif enter == "shutter": shutter(s, an, 0)
    SLIDES.append((s, v, an, movie))
    return s, an


def title(s, an, idx, k, cn, d=100, x=0.67, y=1.22, size=36):
    """[tag idx] mono kicker / redacted bold headline (named !!title so Morph carries it)"""
    b, t = tag(s, x, y, idx, "ink", 8, w=0.62); A(an, b, "wipeL", d, 300); A(an, t, "fade", d + 150, 300)
    A(an, kicker(s, x + 0.75, y + 0.01, 9, k), "fade", d + 100, 600)
    h = text(s, x - 0.02, y + 0.32, 10, size / 72 * 1.3, [[R(cn, size, INK, True, CN, spc=size * 0.04)]], anchor="m"); h.name = "!!title"
    fit_redact(s, an, h, d + 150, chars=sum(1 if ord(c) > 255 else 0.55 for c in cn) * 1.04, sz=size)
    return h


# ------------------------------------------------------------------ display type as images (Montserrat 800)
def _font(size):
    for p in (FONT_DISPLAY, "/usr/share/fonts/opentype/noto/NotoSansCJK-Black.ttc"):
        if p and os.path.exists(p): return ImageFont.truetype(p, size)
    return ImageFont.load_default()


def type_png(txt, px_size, col, path, track=-0.03, scale=2):
    """render a display word to a tight transparent PNG; returns (path, w_in, h_in)"""
    f = _font(px_size * scale); widths = [f.getlength(c) for c in txt]; tr = track * px_size * scale
    asc, desc = f.getmetrics()
    im = Image.new("RGBA", (int(sum(widths) + tr * (len(txt) - 1) + 20), asc + desc), (0, 0, 0, 0)); dr = ImageDraw.Draw(im); x = 10
    rgb = tuple(int(col[i:i + 2], 16) for i in (0, 2, 4))
    for c, w in zip(txt, widths): dr.text((x, 0), c, font=f, fill=rgb + (255,)); x += w + tr
    im = im.crop(im.getbbox()); im.save(path)
    return path, im.size[0] / scale / 144, im.size[1] / scale / 144


def giant(s, an, word, x, top, px_size, d=0, ghost=True, name="g", align="c"):
    """giant display word; align 'c' centres on x, 'l' starts at x; glitches in. returns (x, y, w, h)"""
    p_ink, w, h = type_png(word, px_size, INK, f"{ASSETS}/_{name}_{word}_ink.png")
    x0 = x - w / 2 if align == "c" else x
    if ghost:
        p_sig = type_png(word, px_size, SIG, f"{ASSETS}/_{name}_{word}_sig.png")[0]
        glitch(s, an, lambda dx, c: s.shapes.add_picture(p_sig if c == SIG else p_ink, Inches(x0 + dx), Inches(top), Inches(w), Inches(h)), d)
    else:
        A(an, s.shapes.add_picture(p_ink, Inches(x0), Inches(top), Inches(w), Inches(h)), "fade", d, 900)
    return x0, top, w, h


def ink_disc(s, an, word, gx, gy, gw, gh, cx, cy, r, d=350, name="g"):
    """an ink disc opens over the giant word and inverts the letters it covers"""
    im = Image.open(f"{ASSETS}/_{name}_{word}_ink.png").convert("RGBA"); sc = im.size[0] / gw
    side = int(2 * r * sc); ox, oy = (cx - r - gx) * sc, (cy - r - gy) * sc
    canvas = Image.new("RGBA", (side, side), (0, 0, 0, 0))
    canvas.paste(Image.new("RGBA", im.size, (246, 245, 242, 255)), (int(-ox), int(-oy)), im)
    mask = Image.new("L", (side, side), 0); ImageDraw.Draw(mask).ellipse((0, 0, side - 1, side - 1), fill=255)
    canvas.putalpha(Image.fromarray(np.minimum(np.array(canvas.getchannel("A")), np.array(mask))))
    pinv = f"{ASSETS}/_{name}_{word}_inv.png"; canvas.save(pinv)
    A(an, box(s, cx - r, cy - r, 2 * r, 2 * r, INK, shape=MSO_SHAPE.OVAL), "circle", d, 1100)
    A(an, s.shapes.add_picture(pinv, Inches(cx - r), Inches(cy - r), Inches(2 * r), Inches(2 * r)), "circle", d, 1100)


def codebox(s, an, x, y, w, h, code, en, cap="SECTION", foot=None, d=0):
    """ink panel with a big code and a tracked English line; caption above, kicker below"""
    A(an, text(s, x, y - 0.24, w, 0.2, [[R(cap, 7, INK2, True, DISP, spc=2.4)]], align="c"), "fade", d)
    b = box(s, x, y, w, h, INK)
    t = text(s, x, y, w, h, [[R(code, 48, PAPER, True, DISP, spc=-0.5)], {"runs": [R(en.upper(), 7, PAPER, False, DISP, spc=1.8)], "before": 6}], align="c", anchor="m")
    dot = box(s, x + w - 0.17, y + 0.1, 0.07, 0.07, "8D8B86", shape=MSO_SHAPE.OVAL)
    A(an, b, "wipeL", d, 420); A(an, t, "appear", d + 420, 1); A(an, dot, "appear", d + 420, 1)
    cover = box(s, x, y, w, h, INK); A(an, cover, "appear", d + 420, 1); A(an, cover, "xwipe", d + 470, 450)
    if foot: A(an, text(s, x, y + h + 0.1, w, 0.2, [[R(foot.upper(), 7, INK2, False, MONO, spc=3)]], align="r"), "fade", d + 700)


def section(n, sec, cn, code, en, cx=7.85, cy=3.75, r=1.75, cap=None):
    """divider: scan-open, slow rings, glitching giant code, ink-disc inversion, volt spark, codebox, name plate"""
    s, an = page(n, "torus_sec", sec, cap, enter="scan")
    rings(s, an, cx, cy, [r * 1.29, r * 1.71, r * 2.29, r * 3.04, r * 3.92], d=600)
    gx, gy, gw, gh = giant(s, an, code, 6.667, 2.23, 400, d=700, name=f"s{n}")
    ink_disc(s, an, code, gx, gy, gw, gh, cx, cy, r, d=1050, name=f"s{n}")
    sp = box(s, cx + r * 0.95, cy - r * 1.1, 0.1, 0.1, VOLT, shape=MSO_SHAPE.OVAL); A(an, sp, "zoomS", 2000, 300); A(an, sp, "pulse:1600", 2300, 1)
    no = SECTIONS[sec][1]
    codebox(s, an, 13.333 - 0.67 - 2.22, 1.46, 2.22, 1.53, no, en, foot="ITER PROJECT · 2025", d=1100)
    plate(s, an, 0.67, 5.69, f"SECTION {no} / {code}", cn, d=1400)
    return s, an