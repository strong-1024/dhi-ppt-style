# -*- coding: utf-8 -*-
"""DHI 原生版式渲染器（dhi-ppt-style 插件 · v9）。

v9 依据 6 份原件共 157 页的 shape XML 逐条实测重写，几何/字号/配色全部对齐原件：

画布 13.333×7.5in｜内容页纯白（低多边形底纹仅封面/幕封/封底）｜左 0.131in 重工蓝竖条｜右上 DHiE 字标（压扁 1.528×0.542）
章行 20pt #213B92 @(0.458,0.194)｜节行 19pt #CC0000 @(0.361,0.625)｜红线 0.019in @y1.097
页脚「第 X 页 共 Y 页」10pt #333333 @(5.278,7.167)

卡片：白底＋描边 #D0D5DD 0.75pt＋顶部 0.042 色条＋0.278in 图标 @(x+0.181,y+0.194)
      ＋标题 15pt b @(x+0.583,y+0.167)＋分割线 @(x+0.181,y+0.597)＋正文 12pt #333333 ls1.35 @y+0.62
KPI 卡：左 0.042 红条＋12pt 蓝标签 @y+0.125＋25pt 红数值 @y+0.431＋10.5pt #666666 注脚 @y+1.195
收口条：0.50in #F0F4FF @y6.28＋13pt b #213B92 @x+0.25（无描边，对齐原件 p6/p12/p16）
引言条：0.417in #FDECEA @y1.25＋左 0.042 红条＋13pt（首段红 b）@x+0.25

双红分工：#CC0000 用于节行/红线；#C8102E 用于卡片色条/KPI/强调。
字体：微软雅黑。正文主力 12pt，次级 10.5/11pt，卡片标题 15pt，KPI 25pt。

用法：
  python dhi_build.py <spec.json> --out <deck.pptx>

spec.json 版式（layout）：
  cover     封面：深蓝渐变＋菱形＋白主标 44pt＋通栏红条＋白底居中锁定标志
  agenda    目录：竖排「汇报目录」40pt＋红竖线＋浅灰卡列（20pt/12pt）
  section   幕封：深蓝带＋白斜切＋红框＋白圆红数字＋PART
  stack     分层卡列：左列按内容自适高卡（间隙自动分配），右列 2×2 KPI 或说明卡
  tri       三栏体系卡：满宽蓝横幅 18pt＋三卡（角标 chip＋底部载体 chip）＋左宽卡＋右三小卡＋收口条
  grid      网格卡：cols 列 × N 行，正文顶对齐、bullets 底部对齐
  kpi       KPI 大字卡行（34pt 红数）
  cards     四栏要点卡
  steps     流程步骤卡（序号＋箭头）
  compare   左右对照（蓝/红）
  table     表格（铺满内容区）
  layers    泳道条（左标签＋右盒子）
  rows      标签＋色行阶梯（原件 p16 变革管理框架）
  statement 大字收束
  closing   封底：深蓝渐变＋金线＋「感谢聆听　敬请指导」＋★三行
"""
import sys
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8")
    except Exception:
        pass
import argparse
import json
import math
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.oxml.ns import qn
from lxml import etree
from dhi_icons import ICONS, ALIASES

HERE = Path(__file__).resolve().parent
ASSETS = HERE.parent / "assets"
BG_IMG = ASSETS / "bg-lowpoly.png"
LOGO_IMG = ASSETS / "logo-dhie.png"
LOGO_W_IMG = ASSETS / "logo-dhie-white.png"
LOCKUP_IMG = ASSETS / "logo-lockup.png"

# ---------------------------------------------------------------- 品牌常量（实测）
BLUE = RGBColor(0x21, 0x3B, 0x92)      # 重工蓝（主）
BLUE_D = RGBColor(0x1F, 0x38, 0x64)    # 深蓝
BLUE_M = RGBColor(0x35, 0x5B, 0xBE)    # 中蓝
RED = RGBColor(0xD6, 0x15, 0x18)       # 中国红（标志）
RED2 = RGBColor(0xC8, 0x10, 0x2E)      # 卡片红条 / KPI 红
RED3 = RGBColor(0xCC, 0x00, 0x00)      # 节行 / 红线
GOLD = RGBColor(0xFF, 0xD9, 0x66)
INK = RGBColor(0x33, 0x33, 0x33)
INK2 = RGBColor(0x44, 0x44, 0x44)
MUTE = RGBColor(0x66, 0x66, 0x66)
MUTE2 = RGBColor(0x99, 0x99, 0x99)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
CARD = RGBColor(0xF3, 0xF4, 0xF6)
PALE = RGBColor(0xFD, 0xEC, 0xEA)      # 浅红底
PALEBLUE = RGBColor(0xEE, 0xF2, 0xFB)  # chip 浅蓝底
BANNER = RGBColor(0xF0, 0xF4, 0xFF)    # 收口条 / 引言条浅蓝底
CARD_LINE = RGBColor(0xD0, 0xD5, 0xDD)
CARD_LINE2 = RGBColor(0xE2, 0xE6, 0xEE)
FONT = "微软雅黑"

W, H = 13.333, 7.5
X0, XW = 0.361, 12.667        # 内容区左界与宽度（原件实测）
Y_TOP = 1.28                  # 正文区上界
Y_TAKE = 6.28                 # 收口条 y
Y_BOT_T = 6.16                # 有收口条时的正文下界
Y_BOT = 6.86                  # 无收口条时的正文下界


# ---------------------------------------------------------------- 度量工具
def est_h(text, w, size, line=1.35, pad=0.0):
    """按 CJK 全宽估算文本块高度（inch）。"""
    if not text:
        return 0.0
    cpl = max(1, int((w * 72.0) / max(size, 1)))
    lines = 0
    for seg in str(text).split("\n"):
        lines += max(1, math.ceil(len(seg) / cpl))
    return lines * size * line / 72.0 + pad


def est_paras(paras, w):
    """估算 txt() 段落组高度。"""
    tot = 0.0
    for p in paras:
        size = p.get("size") or max((s[1].get("size", 12) if isinstance(s, tuple) else 12) for s in p["segs"])
        txt_ = "".join(s[0] if isinstance(s, tuple) else s for s in p["segs"])
        tot += est_h(txt_, w, size, p.get("line", 1.35)) + (p.get("space_after") or 0) / 72.0
    return tot


# ---------------------------------------------------------------- 基础绘制
def set_run(run, text, size=12, bold=False, color=INK, font=FONT):
    run.text = text
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    latin = rPr.find(qn("a:latin"))
    if latin is None:
        latin = rPr.makeelement(qn("a:latin"), {})
        rPr.append(latin)
    latin.set("typeface", font)
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        latin.addnext(ea)
    ea.set("typeface", font)


ALIGN = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}
ANCHOR = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}


def txt(slide, x, y, w, h, paras, align="l", anchor="t", wrap=True, autofit=False):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = wrap
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = ANCHOR[anchor]
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = ALIGN[p.get("align", align)]
        if p.get("space_after") is not None:
            para.space_after = Pt(p["space_after"])
        if p.get("space_before") is not None:
            para.space_before = Pt(p["space_before"])
        para.line_spacing = p.get("line", 1.35)
        for seg in p["segs"]:
            t, o = seg if isinstance(seg, tuple) else (seg, {})
            r = para.add_run()
            set_run(r, t, o.get("size", p.get("size", 12)), o.get("bold", p.get("bold", False)),
                    o.get("color", p.get("color", INK)))
    return box


def _strip_style(sp):
    style = sp._element.find(qn("p:style"))
    if style is not None:
        sp._element.remove(style)


def rect(slide, x, y, w, h, fill=None, line=None, lw=1.0, shape=MSO_SHAPE.RECTANGLE, shadow=False):
    sp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(lw)
    if not shadow:
        sp.shadow.inherit = False
        _strip_style(sp)
    sp.text_frame.word_wrap = True
    return sp


def shape_text(sp, paras, align="c", anchor="m"):
    tf = sp.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.04)
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = ANCHOR[anchor]
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = ALIGN[p.get("align", align)]
        para.line_spacing = p.get("line", 1.2)
        if p.get("space_after") is not None:
            para.space_after = Pt(p["space_after"])
        for seg in p["segs"]:
            t, o = seg if isinstance(seg, tuple) else (seg, {})
            r = para.add_run()
            set_run(r, t, o.get("size", p.get("size", 12)), o.get("bold", p.get("bold", False)),
                    o.get("color", p.get("color", WHITE)))


def bg_picture(slide, img=BG_IMG):
    """内容页底色 = 纯白。
    依据：34 页原件里仅封面/幕封用满幅底图（fullbleed≤2），内容页均为白底。
    早期版本把 lowpoly 铺满每一页，会让卡片看起来脏、与原稿不符。"""
    return rect(slide, 0, 0, W, H, WHITE)


def bg_texture(slide, img=BG_IMG):
    """可选：满幅浅色多边形底纹（仅在明确要“海报感”时给 statement 页用）。"""
    if not img.exists():
        return bg_picture(slide)
    pic = slide.shapes.add_picture(str(img), 0, 0, Inches(W), Inches(H))
    slide.shapes._spTree.remove(pic._element)
    slide.shapes._spTree.insert(2, pic._element)
    return pic


def gradient_bg(slide, c1, c2, angle=45):
    sp = rect(slide, 0, 0, W, H, fill=c1)
    sp.fill.gradient()
    st = sp.fill.gradient_stops
    st[0].color.rgb = c1
    st[0].position = 0.0
    st[1].color.rgb = c2
    st[1].position = 1.0
    try:
        sp.fill.gradient_angle = angle
    except Exception:
        pass
    return sp


def logo(slide, x=11.389, y=0.292, w=1.528, h=0.542, white=False):
    """页眉右上 DHiE 字标：按原件被压扁的 1.528×0.542 落位（不是等比）。"""
    img = LOGO_W_IMG if white else LOGO_IMG
    if not img.exists():
        img = LOGO_IMG
    if not img.exists():
        return None
    return slide.shapes.add_picture(str(img), Inches(x), Inches(y), Inches(w), Inches(h))


def logo_lockup(slide, cx=6.62, y=6.20, w=5.11):
    """封面/尾页居中「DHiE + 大连重工装备集团」横排锁定标志（保持原始比例）。"""
    img = LOCKUP_IMG if LOCKUP_IMG.exists() else LOGO_IMG
    if not img.exists():
        return None
    h = w * 69.0 / 645.0
    return slide.shapes.add_picture(str(img), Inches(cx - w / 2.0), Inches(y), Inches(w), Inches(h))


def chrome(slide, page=None, total=None, chapter=None, section=None, show_logo=True, footer=None):
    """内容页公共骨架：左蓝竖条＋右上字标＋章行 20pt＋节行 19pt＋红线＋页码。"""
    rect(slide, 0, 0, 0.131, H, BLUE)
    if show_logo:
        logo(slide)
    if chapter:
        txt(slide, 0.458, 0.194, 9.72, 0.375,
            [{"segs": [(chapter, {"size": 20, "bold": True, "color": BLUE})], "line": 1.25}], "l", "m")
    if section:
        txt(slide, 0.361, 0.625, 11.944, 0.389,
            [{"segs": [(section, {"size": 19, "bold": True, "color": RED3})], "line": 1.25}], "l", "m")
        rect(slide, 0.361, 1.097, 12.667, 0.019, RED3)
    if page is not None and total:
        txt(slide, 5.278, 7.167, 2.778, 0.194,
            [{"segs": [(f"第 {page} 页 共 {total} 页", {"size": 10, "color": INK})], "line": 1.25}], "c", "m")
    if footer:
        txt(slide, 0.42, 7.167, 4.6, 0.194,
            [{"segs": [(footer, {"size": 9, "color": MUTE2})], "line": 1.25}], "l", "m")


def takeaway(slide, text, source=None):
    """收口条：0.50in 浅蓝底（无描边）＋13pt 蓝粗（原件 p6/p12/p16 三处实测归并）。"""
    rect(slide, X0, Y_TAKE, XW, 0.50, BANNER)
    txt(slide, X0 + 0.25, Y_TAKE, XW - 0.50, 0.50,
        [{"segs": [(text, {"size": 13, "bold": True, "color": BLUE})], "line": 1.3}], "l", "m")
    if source:
        txt(slide, X0, 6.86, 9.0, 0.20,
            [{"segs": [(source, {"size": 9, "color": MUTE2})], "line": 1.2}], "l", "m")


def body_lead(slide, text, y=1.25, size=13, tone="red"):
    """引言条：0.417in 浅红/浅蓝底＋左 0.042 竖条＋13pt（首段加粗彩色）。"""
    if tone == "red":
        rect(slide, X0, y, XW, 0.417, PALE)
        rect(slide, X0, y, 0.042, 0.417, RED2)
        col, bold_col = MUTE, RED2
    else:
        rect(slide, X0, y, XW, 0.417, BANNER, BLUE, 0.75)
        col = bold_col = BLUE
    txt(slide, X0 + 0.25, y, XW - 0.50, 0.417,
        [{"segs": [(text, {"size": size, "bold": True, "color": bold_col if tone == "blue" else col})],
          "line": 1.25}], "l", "m")


# ---------------------------------------------------------------- 图标
def _custgeom_sp(slide, x, y, s, kind, color):
    """用原件提取的 custGeom 路径绘制真图标（24 枚，互不相同）。"""
    key = ALIASES.get(kind, kind)
    path = ICONS.get(key) or ICONS.get("grid")
    sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(s), Inches(s))
    sp.fill.solid()
    sp.fill.fore_color.rgb = color
    sp.line.fill.background()
    sp.shadow.inherit = False
    _strip_style(sp)
    spPr = sp._element.spPr
    old = spPr.find(qn("a:prstGeom"))
    cg = etree.SubElement(spPr, qn("a:custGeom"))
    for tag in ("a:avLst", "a:gdLst", "a:ahLst", "a:cxnLst"):
        etree.SubElement(cg, qn(tag))
    r_ = etree.SubElement(cg, qn("a:rect"))
    r_.set("l", "l"); r_.set("t", "t"); r_.set("r", "r"); r_.set("b", "b")
    cg.append(etree.fromstring(path))
    if old is not None:
        old.addprevious(cg)
        spPr.remove(old)
    else:
        spPr.append(cg)
    return sp


def icon(slide, x, y, s, kind, color):
    """0.278in 见方矢量图标：优先使用原件 custGeom 真图标。"""
    return _custgeom_sp(slide, x, y, s, kind, color)


# ---------------------------------------------------------------- 标准元件
def card(slide, x, y, w, h, bar=BLUE, kind=None, title="", icon_s=0.278, title_size=15,
         title_x=None, divider=True, line=CARD_LINE, corner=None, corner_size=11.5):
    """标准白卡（原件 p12/p15/p16 实测几何）。返回正文起点 y。"""
    rect(slide, x, y, w, h, WHITE, line, 0.75)
    if bar is not None:
        rect(slide, x, y, w, 0.042, bar)
    if kind:
        icon(slide, x + 0.181, y + 0.194, icon_s, kind, bar)
    tx = x + (0.583 if kind else 0.181) if title_x is None else x + title_x
    if title:
        txt(slide, tx, y + 0.167, w - (tx - x) - 0.14, 0.333,
            [{"segs": [(title, {"size": title_size, "bold": True, "color": bar})], "line": 1.25}], "l", "m")
    if corner:
        cwid = min(w - 1.4, 0.30 * len(corner) + 0.22)
        c = rect(slide, x + w - cwid - 0.16, y + 0.167, cwid, 0.333, PALE, RED2, 0.75)
        shape_text(c, [{"segs": [(corner, {"size": corner_size, "bold": True, "color": RED2})], "line": 1.25}])
    if divider:
        rect(slide, x + 0.181, y + 0.597, w - 0.362, 0.014, line)
        return y + 0.62
    return y + 0.50


def kv_card(slide, x, y, w, h, label, value, unit="", note="", bar_side=RED2):
    """KPI 小卡（原件 p15 实测）：左 0.042 红条＋12pt 蓝标签＋25pt 红数值＋10.5pt 注脚。"""
    rect(slide, x, y, w, h, WHITE, CARD_LINE, 0.75)
    if bar_side is not None:
        rect(slide, x, y, 0.042, h, bar_side)
    txt(slide, x + 0.166, y + 0.125, w - 0.30, 0.278,
        [{"segs": [(label, {"size": 12, "bold": True, "color": BLUE})], "line": 1.25}], "l", "m")
    v = str(value)
    vs = 27 if len(v) <= 2 else (25 if len(v) <= 4 else 22)
    segs = [(v, {"size": vs, "bold": True, "color": RED2})]
    if unit:
        segs.append((" " + unit, {"size": 14, "color": INK}))
    txt(slide, x + 0.166, y + 0.431, w - 0.30, 0.542, [{"segs": segs, "line": 1.25}], "l", "m")
    if note:
        txt(slide, x + 0.166, y + 1.195 if h >= 1.5 else y + h - 0.42, w - 0.30, 0.30,
            [{"segs": [(note, {"size": 10.5, "color": MUTE})], "line": 1.3}], "l", "t")


def chips(slide, x, y, items, w_max, tone=0, h=0.278, size=10.5, gap=0.06):
    """浅底 chip 行（原件 p12 实测：h 0.278 / 10.5pt / 底 #EEF2FB 或 #FDECEA）。"""
    fill = PALEBLUE if tone == 0 else PALE
    col = BLUE if tone == 0 else RED2
    cx = x
    for it in items:
        w = min(w_max, 0.145 * len(it) + 0.20)
        c = rect(slide, cx, y, w, h, fill, None)
        shape_text(c, [{"segs": [(it, {"size": size, "color": col})], "line": 1.2}])
        cx += w + gap


# ---------------------------------------------------------------- 版式原型
def L_cover(slide, sp, ctx):
    """封面（原件 p2 实测）：深蓝渐变＋菱形＋白主标 44pt＋通栏红条＋白底居中锁定标志。"""
    gradient_bg(slide, RGBColor(0x0E, 0x1A, 0x40), RGBColor(0x2F, 0x5E, 0xB0), 230)
    for (x, y, d, c) in [(0.00, 1.194, 1.000, 0x95B3D7), (0.472, 1.903, 0.667, 0x95B3D7),
                         (0.00, 2.639, 1.278, 0x95B3D7), (0.917, 0.764, 0.444, 0x95B3D7),
                         (12.333, 0.833, 1.000, 0x95B3D7), (11.806, 1.667, 0.556, 0x95B3D7),
                         (12.444, 5.944, 0.889, 0x95B3D7), (11.917, 6.639, 0.500, 0x95B3D7)]:
        rect(slide, x, y, d, d, RGBColor((c >> 16) & 0xFF, (c >> 8) & 0xFF, c & 0xFF),
             shape=MSO_SHAPE.DIAMOND)
    if sp.get("kicker"):
        txt(slide, 1.615, 1.62, 10.0, 0.34,
            [{"segs": [(sp["kicker"], {"size": 15, "color": RGBColor(0xD6, 0xDE, 0xF2)})], "line": 1.25}], "c", "m")
    lines = sp.get("title_lines") or [sp.get("title", "")]
    tsz = sp.get("title_size", 44)
    ty = 2.306 if not sp.get("kicker") else 2.10
    th = len(lines) * tsz * 1.25 / 72.0 + 0.10          # 按行数自适应高度，避免压住副题
    txt(slide, 1.615, ty, 10.0, th,
        [{"segs": [(ln, {"size": tsz, "bold": True, "color": WHITE})],
          "line": 1.25, "space_after": 0} for ln in lines], "c", "t")
    sy = ty + th + 0.26
    if sp.get("subtitle"):
        txt(slide, 1.389, sy, 10.556, 0.50,
            [{"segs": [(sp["subtitle"], {"size": 26, "bold": True, "color": WHITE})], "line": 1.25}], "c", "m")
        sy += 0.62
    if sp.get("meta"):
        txt(slide, 3.472, sy, 6.389, 0.417,
            [{"segs": [(sp["meta"], {"size": 19, "color": WHITE})], "line": 1.25}], "c", "m")
    rect(slide, 0, 5.417, W, 0.167, RED2)
    rect(slide, 0, 5.583, W, H - 5.583, WHITE)
    logo_lockup(slide, 6.62, 6.14, 5.11)


def L_cover_reception(slide, sp, ctx):
    """接待封面（原件 p1 实测）：红渐变＋金欢迎语 64pt＋金线＋白副题 36pt。"""
    gradient_bg(slide, RGBColor(0xD4, 0x13, 0x2F), RGBColor(0x9E, 0x0C, 0x22), 230)
    for (x, y, d) in [(0.00, 1.194, 1.000), (0.472, 1.903, 0.667), (0.00, 2.639, 1.278),
                      (0.917, 0.764, 0.444), (12.333, 0.833, 1.000), (11.806, 1.667, 0.556),
                      (12.444, 5.944, 0.889), (11.917, 6.639, 0.500)]:
        rect(slide, x, y, d, d, RGBColor(0xE8, 0x6A, 0x78), shape=MSO_SHAPE.DIAMOND)
    txt(slide, 1.806, 2.333, 9.722, 1.167,
        [{"segs": [(sp.get("welcome", "热烈欢迎"), {"size": 64, "bold": True, "color": GOLD})], "line": 1.25}], "c", "m")
    rect(slide, 5.278, 3.75, 2.778, 0.042, GOLD)
    lines = sp.get("title_lines") or [sp.get("title", "")]
    txt(slide, 1.389, 4.111, 10.556, 0.75,
        [{"segs": [(ln, {"size": sp.get("title_size", 36), "bold": True, "color": WHITE})],
          "line": 1.25} for ln in lines], "c", "m")
    if sp.get("meta"):
        txt(slide, 3.472, 5.472, 6.389, 0.417,
            [{"segs": [(sp["meta"], {"size": 19, "color": RGBColor(0xFF, 0xE1, 0xB8)})], "line": 1.25}], "c", "m")


def L_agenda(slide, sp, ctx):
    """目录（原件 p3 实测）：竖排 40pt 蓝题＋红竖线＋浅灰卡 1.222in（20pt/12pt）。"""
    bg_picture(slide)
    logo(slide)
    txt(slide, 0.861, 1.806, 0.972, 3.472,
        [{"segs": [(ch, {"size": 40, "bold": True, "color": BLUE})], "line": 1.0} for ch in "汇报目录"],
        "c", "t", wrap=False)
    rect(slide, 2.556, 0.625, 0.069, 6.25, RED)
    items = sp.get("items", [])[:4]
    n = max(1, len(items))
    top, bot, gap = 1.30, 6.74, 0.22
    ch_ = min(1.222, max(0.90, (bot - top - gap * (n - 1)) / n))
    total = ch_ * n + gap * (n - 1)
    ys = [top + (bot - top - total) / 2.0 + i * (ch_ + gap) for i in range(n)]
    for i, it in enumerate(items):
        y = ys[i]
        rect(slide, 3.611, y, 8.472, ch_, CARD, CARD_LINE2, 0.75)
        rect(slide, 3.611, y, 0.069, ch_, BLUE if i % 2 == 0 else RED2)
        txt(slide, 4.028, y + 0.181, 7.222, 0.417,
            [{"segs": [(it.get("title", ""), {"size": 20, "bold": True, "color": BLUE})], "line": 1.25}], "l", "m")
        if it.get("desc"):
            txt(slide, 4.028, y + 0.681, 7.222, 0.278,
                [{"segs": [(it["desc"], {"size": 12, "color": MUTE})], "line": 1.25}], "l", "m")
    chrome(slide, ctx["page"], ctx["total"])


def L_section(slide, sp, ctx):
    """幕封（原件 p4 实测）：红框 → 深蓝带 → 白梯形斜切（右缘外扩）→ 白圆红边 + 红数字 + 红 PART。"""
    bg_picture(slide)
    logo(slide)
    # 1) 红框（在蓝带之下、底图之上）
    rect(slide, 9.431, 1.764, 2.736, 4.167, None, RED2, 1.25)
    # 2) 深蓝横带
    rect(slide, 0, 2.389, W, 2.986, BLUE)
    # 3) 白梯形：右缘自 0.375+7.514*(487/541) 斜到 0.375+7.514
    b = slide.shapes.build_freeform(Inches(0.375), Inches(2.389), scale=1.0)
    b.add_line_segments([(Inches(0.375 + 7.514 * 487 / 541), Inches(2.389)),
                         (Inches(0.375 + 7.514), Inches(5.375)),
                         (Inches(0.375), Inches(5.375))], close=True)
    cut = b.convert_to_shape()
    cut.fill.solid()
    cut.fill.fore_color.rgb = WHITE
    cut.line.fill.background()
    cut.shadow.inherit = False
    _strip_style(cut)
    # 4) 白圆 + 红描边 + 红数字
    txt(slide, 0.833, 3.444, 6.389, 0.889,
        [{"segs": [(sp.get("title", ""), {"size": 36, "bold": True, "color": BLUE})], "line": 1.05}], "c", "m")
    circ = rect(slide, 8.569, 2.861, 1.667, 1.667, WHITE, RED2, 1.5, shape=MSO_SHAPE.OVAL)
    shape_text(circ, [{"segs": [(str(sp.get("no", "01")), {"size": 44, "bold": True, "color": RED2})], "line": 1.0}])
    txt(slide, 10.722, 3.306, 2.361, 0.778,
        [{"segs": [("PART", {"size": 40, "bold": True, "color": RED2})], "line": 1.25}], "l", "m")


def L_stack(slide, sp, ctx):
    """分层卡列（原件 p15 实测）：左列按内容自适高、间隙自动分配；右列 2×2 KPI＋说明卡。"""
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"), footer=ctx.get("footer"))
    items = sp.get("items", [])[:5]
    n = max(1, len(items))
    has_right = bool(sp.get("kpi") or sp.get("note"))
    lw = 7.167 if has_right else XW
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    tw = lw - 0.40
    need = []
    for it in items:
        hh = 0.62
        if it.get("body"):
            hh += est_h(it["body"], tw, 12, 1.4)
        if it.get("sub"):
            hh += est_h(it["sub"], tw, 11.5, 1.4) + 0.05
        need.append(max(float(it.get("h") or 0), hh + 0.16))
    total = sum(need)
    avail = y_bot - Y_TOP
    gap = 0.18
    if n > 1:
        gap = max(0.06, min(0.24, (avail - total) / (n - 1)))
        if total + gap * (n - 1) > avail:
            k = (avail - 0.06 * (n - 1)) / total
            need = [h * k for h in need]
            gap = 0.06
    y = Y_TOP
    for i, it in enumerate(items):
        bar = RED2 if it.get("tone") == "red" else BLUE
        by = card(slide, X0, y, lw, need[i], bar, it.get("icon"), it.get("title", ""),
                  title_size=it.get("title_size", 15))
        paras = []
        if it.get("body"):
            paras.append({"segs": [(it["body"], {"size": 12, "color": INK})], "line": 1.4,
                          "space_after": 3 if it.get("sub") else 0})
        if it.get("sub"):
            paras.append({"segs": [(it["sub"], {"size": 11.5, "bold": True, "color": RED2})], "line": 1.4})
        if paras:
            txt(slide, X0 + 0.181, by, tw, need[i] - 0.62 - 0.10, paras, "l", "t")
        y += need[i] + gap
    if has_right:
        rx, rw = 7.778, 5.25
        kpi = sp.get("kpi") or []
        rows = 0
        if kpi:
            cw2, gap2 = 2.5, 0.25
            for k, it in enumerate(kpi[:4]):
                cx = rx + (k % 2) * (cw2 + gap2)
                cy = Y_TOP + 0.039 + (k // 2) * 1.764
                kv_card(slide, cx, cy, cw2, 1.542, it.get("label", ""), it.get("value", ""),
                        it.get("unit", ""), it.get("note", ""))
            rows = (min(len(kpi), 4) + 1) // 2
        note = sp.get("note")
        if note:
            ny = Y_TOP + 0.039 + rows * 1.764
            nh = max(1.20, y_bot - ny)
            by = card(slide, rx, ny, rw, nh, BLUE, note.get("icon", "check"), note.get("title", ""))
            if note.get("body"):
                txt(slide, rx + 0.181, by, rw - 0.36, nh - 0.62 - 0.12,
                    [{"segs": [(note["body"], {"size": 10.5, "color": INK})], "line": 1.4}], "l", "t")
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_tri(slide, sp, ctx):
    """三栏体系卡（原件 p12 实测）：蓝横幅 18pt＋三卡（正文顶/载体底）＋左宽卡＋右三小卡＋收口条。"""
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"), footer=ctx.get("footer"))
    y0 = Y_TOP
    if sp.get("banner"):
        rect(slide, X0, 1.306, XW, 0.611, BLUE)
        txt(slide, 0.625, 1.389, 12.139, 0.444,
            [{"segs": [(sp["banner"], {"size": 18, "bold": True, "color": WHITE})], "line": 1.25}], "l", "m")
        y0 = 2.139
    items = (sp.get("items") or [])[:3]
    n = max(1, len(items))
    cw = (XW - 0.25 * (n - 1)) / n
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    has_lower = bool(sp.get("wide") or sp.get("small"))
    # 上排卡按内容自适高（原件 p12/p41 均随内容变高，不硬撑）
    need = 0.0
    for it in items:
        hh = 0.62 + 0.10
        if it.get("body"):
            hh += est_h(it["body"], cw - 0.362, 12, 1.35)
        if it.get("carrier_label"):
            hh += 0.30
        if it.get("carriers"):
            hh += 0.36
        need = max(need, hh + 0.14)
    if has_lower:
        ch = min(max(need, 1.70), y_bot - y0 - 1.403 - 0.22)
        ly = y0 + ch + 0.22
        lh = y_bot - ly
    else:
        ch = max(need, y_bot - y0)
        lh = 0.0
    for i, it in enumerate(items):
        x = X0 + i * (cw + 0.25)
        bar = RED2 if it.get("tone") == "red" else BLUE
        by = card(slide, x, y0, cw, ch, bar, it.get("icon"), it.get("title", ""),
                  title_size=15, corner=it.get("corner"))
        bh = 0.0
        if it.get("body"):
            bh = est_h(it["body"], cw - 0.362, 12, 1.35)
            txt(slide, x + 0.181, by + 0.10, cw - 0.362, bh + 0.12,
                [{"segs": [(it["body"], {"size": 12, "color": INK})], "line": 1.35}], "l", "t")
        ly2 = by + 0.10 + bh + 0.16
        if it.get("carrier_label"):
            txt(slide, x + 0.181, ly2, cw - 0.362, 0.194,
                [{"segs": [(it["carrier_label"], {"size": 10, "color": MUTE2})], "line": 1.25}], "l", "m")
            ly2 += 0.236
        if it.get("carriers"):
            chips(slide, x + 0.181, ly2, it["carriers"], cw - 0.362,
                  0 if bar is BLUE else 1)
    if has_lower:
        wd = sp.get("wide")
        if wd:
            by = card(slide, X0, ly, 7.639, lh, BLUE, wd.get("icon"), wd.get("title", ""))
            if wd.get("body"):
                txt(slide, X0 + 0.181, by + 0.08, 7.639 - 0.36, lh - 0.72,
                    [{"segs": [(wd["body"], {"size": 11, "color": INK})], "line": 1.35}], "l", "t")
        small = sp.get("small") or []
        widths = sp.get("small_w") or [1.444] * len(small)
        cx = 8.25
        for i, it in enumerate(small[:3]):
            w = widths[i] if i < len(widths) else 1.444
            kv_card(slide, cx, ly, w, lh, it.get("label", ""), it.get("value", ""),
                    it.get("unit", ""), it.get("note", ""))
            cx += w + 0.195
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_grid(slide, sp, ctx):
    """网格卡（原件 p12/p16 实测）：cols 列 × N 行，正文顶对齐、bullets 底部对齐。"""
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"), footer=ctx.get("footer"))
    if sp.get("lead"):
        body_lead(slide, sp["lead"])
    items = sp.get("items", [])
    cols = max(1, int(sp.get("cols", 3)))
    rows = (len(items) + cols - 1) // cols
    gap = sp.get("gap", 0.25)
    y_top = sp.get("y") or (1.92 if sp.get("lead") else Y_TOP)
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    cw = (XW - gap * (cols - 1)) / cols
    ch = (y_bot - y_top - gap * (rows - 1)) / max(1, rows)
    for i, it in enumerate(items):
        x = X0 + (i % cols) * (cw + gap)
        y = y_top + (i // cols) * (ch + gap)
        bar = RED2 if it.get("tone") == "red" else BLUE
        by = card(slide, x, y, cw, ch, bar, it.get("icon"), it.get("title", ""),
                  title_size=it.get("title_size", 15))
        if it.get("body"):
            txt(slide, x + 0.181, by + 0.06, cw - 0.362, ch - 0.70,
                [{"segs": [(it["body"], {"size": 12, "color": INK})], "line": 1.4}], "l", "t")
        bls = it.get("bullets") or []
        if bls:
            bh = len(bls) * 0.26
            paras = [{"segs": [("· ", {"size": 11, "bold": True, "color": bar}),
                               (bl, {"size": 11, "color": INK})], "line": 1.35, "space_after": 2}
                     for bl in bls]
            txt(slide, x + 0.181, y + ch - bh - 0.20, cw - 0.362, bh, paras, "l", "t")
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_kpi(slide, sp, ctx):
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"), footer=ctx.get("footer"))
    if sp.get("lead"):
        body_lead(slide, sp["lead"])
    items = sp.get("items", [])[:5]
    n = max(1, len(items))
    gap = 0.25
    cw = (XW - gap * (n - 1)) / n
    y_top = 1.94 if sp.get("lead") else Y_TOP
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    has_note = any(it.get("note") for it in items)
    ch = min(3.34, 2.30 + (0.55 if has_note else 0.0))
    y_top = y_top + max(0.0, (y_bot - y_top - ch) * 0.5)   # 卡片少时垂直居中
    for i, it in enumerate(items):
        x = X0 + i * (cw + gap)
        rect(slide, x, y_top, cw, ch, WHITE, CARD_LINE, 0.75)
        rect(slide, x, y_top, cw, 0.042, BLUE if i % 2 == 0 else RED2)
        txt(slide, x + 0.22, y_top + 0.24, cw - 0.44, 0.40,
            [{"segs": [(it.get("label", ""), {"size": 12.5, "bold": True, "color": BLUE})], "line": 1.25}], "l", "m")
        txt(slide, x + 0.22, y_top + 0.78, cw - 0.44, 1.05,
            [{"segs": [(str(it.get("value", "")), {"size": 34, "bold": True, "color": RED2})], "line": 1.25}], "l", "m")
        if it.get("unit"):
            txt(slide, x + 0.24, y_top + 1.86, cw - 0.48, 0.34,
                [{"segs": [(it["unit"], {"size": 13, "color": INK2})], "line": 1.25}], "l", "m")
        if it.get("note"):
            txt(slide, x + 0.24, y_top + 2.30, cw - 0.48, ch - 2.42,
                [{"segs": [(it["note"], {"size": 11, "color": MUTE})], "line": 1.35}], "l", "t")
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_cards(slide, sp, ctx):
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"), footer=ctx.get("footer"))
    if sp.get("lead"):
        body_lead(slide, sp["lead"])
    items = sp.get("items", [])[:4]
    n = max(1, len(items))
    gap = 0.25
    cw = (XW - gap * (n - 1)) / n
    y_top = 1.94 if sp.get("lead") else Y_TOP
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    # 卡片满高铺满正文区（原件 p12/p15/p16 做法），内容顶对齐
    ch = y_bot - y_top
    for i, it in enumerate(items):
        x = X0 + i * (cw + gap)
        bar = RED2 if it.get("tone") == "red" else BLUE
        by = card(slide, x, y_top, cw, ch, bar, it.get("icon"), it.get("title", ""),
                  title_size=it.get("title_size", 15), corner=it.get("tag"))
        paras = []
        if it.get("body"):
            paras.append({"segs": [(it["body"], {"size": 12, "color": INK})], "line": 1.4, "space_after": 6})
        for bl in it.get("bullets", []):
            paras.append({"segs": [("· ", {"size": 11, "bold": True, "color": bar}),
                                   (bl, {"size": 11, "color": INK})], "line": 1.35, "space_after": 4})
        if paras:
            txt(slide, x + 0.181, by + 0.08, cw - 0.362, ch - 0.70, paras, "l", "t")
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_steps(slide, sp, ctx):
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"), footer=ctx.get("footer"))
    if sp.get("lead"):
        body_lead(slide, sp["lead"])
    items = sp.get("items", [])[:5]
    n = max(1, len(items))
    gap = 0.42
    cw = (XW - gap * (n - 1)) / n
    y_top = 1.94 if sp.get("lead") else Y_TOP
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    ch = min(3.30, y_bot - y_top)
    for i, it in enumerate(items):
        x = X0 + i * (cw + gap)
        col = BLUE if i % 2 == 0 else RED2
        rect(slide, x, y_top, cw, ch, WHITE, CARD_LINE, 0.75)
        rect(slide, x, y_top, cw, 0.042, col)
        txt(slide, x + 0.22, y_top + 0.24, cw - 0.44, 0.62,
            [{"segs": [(it.get("tag") or f"{i + 1:02d}", {"size": 30, "bold": True, "color": RED2})], "line": 1.2}], "l", "m")
        txt(slide, x + 0.22, y_top + 0.94, cw - 0.44, 0.40,
            [{"segs": [(it.get("title", ""), {"size": 15, "bold": True, "color": col})], "line": 1.25}], "l", "m")
        rect(slide, x + 0.22, y_top + 1.40, cw - 0.44, 0.014, CARD_LINE)
        if it.get("body"):
            txt(slide, x + 0.22, y_top + 1.52, cw - 0.44, ch - 1.66,
                [{"segs": [(it["body"], {"size": 12, "color": INK})], "line": 1.4}], "l", "t")
        if i < n - 1:
            rect(slide, x + cw + 0.08, y_top + ch / 2 - 0.13, 0.26, 0.26, RED2, shape=MSO_SHAPE.RIGHT_ARROW)
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_compare(slide, sp, ctx):
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"), footer=ctx.get("footer"))
    if sp.get("lead"):
        body_lead(slide, sp["lead"])
    items = (sp.get("items") or [])[:2]
    y_top = 1.94 if sp.get("lead") else Y_TOP
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    ch = y_bot - y_top
    gap = 0.30
    cw = (XW - gap) / 2
    for i, it in enumerate(items):
        x = X0 + i * (cw + gap)
        col = BLUE if i == 0 else RED2
        rect(slide, x, y_top, cw, ch, WHITE, CARD_LINE, 0.75)
        head = rect(slide, x, y_top, cw, 0.50, col)
        shape_text(head, [{"segs": [(it.get("title", ""), {"size": 15, "bold": True, "color": WHITE})], "line": 1.25}])
        yy = y_top + 0.66
        if it.get("lead"):
            txt(slide, x + 0.25, yy, cw - 0.50, 0.36,
                [{"segs": [(it["lead"], {"size": 13, "bold": True, "color": INK})], "line": 1.25}], "l", "m")
            yy += 0.46
        paras = [{"segs": [("· ", {"size": 12, "bold": True, "color": col}),
                           (bl, {"size": 12, "color": INK})], "line": 1.5, "space_after": 7}
                 for bl in it.get("bullets", [])]
        if paras:
            txt(slide, x + 0.25, yy, cw - 0.50, y_top + ch - yy - 0.16, paras, "l", "t")
    if len(items) == 2:
        rect(slide, X0 + cw + gap / 2 - 0.13, y_top + ch / 2 - 0.13, 0.26, 0.26, RED2,
             shape=MSO_SHAPE.RIGHT_ARROW)
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_table(slide, sp, ctx):
    """表格（铺满内容区）：表头蓝底白字 12.5pt，隔行浅灰，首列加粗左对齐。"""
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"), footer=ctx.get("footer"))
    cols = sp.get("columns", [])
    rows = sp.get("rows", [])
    ncol = max(1, len(cols))
    y_top = Y_TOP + 0.04
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    nrow = len(rows) + 1
    rh = min(0.78, (y_bot - y_top) / nrow)   # 行高上限 0.78in，避免少行时被撑满整页
    widths = sp.get("col_w")
    if not widths:
        widths = [1.9] + [(XW - 1.9) / (ncol - 1)] * (ncol - 1) if ncol > 1 else [XW]
    xs, cx = [], X0
    for w in widths:
        xs.append(cx)
        cx += w
    for j, c in enumerate(cols):
        head = rect(slide, xs[j], y_top, widths[j], rh, BLUE, WHITE, 0.5)
        shape_text(head, [{"segs": [(c, {"size": 12.5, "bold": True, "color": WHITE})], "line": 1.25}],
                   "c" if j else "l")
    for i, row in enumerate(rows):
        yy = y_top + rh * (i + 1)
        for j, cell in enumerate(row[:ncol]):
            c = rect(slide, xs[j], yy, widths[j], rh, WHITE if i % 2 == 0 else CARD, CARD_LINE, 0.5)
            shape_text(c, [{"segs": [(str(cell), {"size": 12, "color": BLUE if j == 0 else INK,
                                                 "bold": j == 0})], "line": 1.3}],
                       "c" if j else "l")
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_layers(slide, sp, ctx):
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"), footer=ctx.get("footer"))
    if sp.get("lead"):
        body_lead(slide, sp["lead"])
    items = sp.get("items", [])[:5]
    n = max(1, len(items))
    y = 1.94 if sp.get("lead") else Y_TOP
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    hh = min(0.86, (y_bot - y - 0.12 * (n - 1)) / n)
    for i, it in enumerate(items):
        yy = y + i * (hh + 0.12)
        col = BLUE if i % 2 == 0 else BLUE_M
        lab = rect(slide, X0, yy, 2.30, hh, col)
        shape_text(lab, [{"segs": [(it.get("title", ""), {"size": 13, "bold": True, "color": WHITE})], "line": 1.25}])
        boxes = it.get("boxes", [])
        m = max(1, len(boxes))
        bw = (XW - 2.30 - 0.14 - 0.10 * (m - 1)) / m
        for k, bx in enumerate(boxes):
            x = X0 + 2.30 + 0.14 + k * (bw + 0.10)
            c = rect(slide, x, yy, bw, hh, PALEBLUE if i % 2 == 0 else CARD, CARD_LINE, 0.5)
            shape_text(c, [{"segs": [(bx, {"size": 10.5, "color": INK})], "line": 1.3}])
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_rows(slide, sp, ctx):
    """标签＋色行阶梯（原件 p16 实测）：左 11.5pt 蓝标签，右色行/白行/浅蓝行。
    rows 少时按可用高度均摊行高，避免正文悬在上三分之一。"""
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"), footer=ctx.get("footer"))
    items = sp.get("items", [])[:6]
    y = Y_TOP
    if sp.get("lead"):
        body_lead(slide, sp["lead"], Y_TOP)
        y = Y_TOP + 0.417 + 0.14
    bottom = Y_BOT_T if sp.get("takeaway") else Y_BOT
    gap = float(sp.get("gap", 0.08))
    n = max(len(items), 1)
    avail = max(0.0, bottom - y)
    fill_h = (avail - gap * (n - 1)) / n if avail else 0.39
    heights = [float(it.get("h") or min(0.72, max(0.39, fill_h))) for it in items]
    used = sum(heights) + gap * max(len(items) - 1, 0)
    if items and used < avail:
        if len(items) > 1:                  # 行少时先摊到行距（留白均匀）
            gap = min(0.42, gap + (avail - used) / (len(items) - 1))
            used = sum(heights) + gap * (len(items) - 1)
        y += max(0.0, (avail - used) / 2.0)
    for it, h in zip(items, heights):
        txt(slide, X0 - 0.028, y, 1.14, h,
            [{"segs": [(it.get("label", ""), {"size": 11.5, "bold": True, "color": BLUE})], "line": 1.25}], "l", "m")
        tone = it.get("tone", "blue")
        fill = {"red": PALE, "blue": BANNER, "grey": CARD, "solid": BLUE, "none": None}.get(tone)
        if fill is not None:
            rect(slide, 1.472, y, 8.417, h, fill)
        col = WHITE if tone == "solid" else (RED2 if tone == "red" else BLUE)
        if it.get("text"):
            txt(slide, 1.472 + (0.22 if tone != "solid" else 0.22), y, 8.417 - 0.44, h,
                [{"segs": [(it["text"], {"size": it.get("size", 13 if h >= 0.38 else 12),
                                         "bold": True, "color": col})], "line": 1.25}], "l", "m")
        if it.get("note"):
            txt(slide, 10.139, y, 2.889, h, 
                [{"segs": [(it["note"], {"size": 10.5, "color": INK})], "line": 1.35}], "l", "m")
        y += h + float(it.get("gap") or gap)
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_statement(slide, sp, ctx):
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"), footer=ctx.get("footer"))
    if sp.get("kicker"):
        txt(slide, X0, 2.10, XW, 0.36,
            [{"segs": [(sp["kicker"], {"size": 14, "bold": True, "color": RED2})], "line": 1.25}], "l", "m")
    txt(slide, X0, 2.60, XW, 1.30,
        [{"segs": [(sp.get("title", ""), {"size": 40, "bold": True, "color": BLUE})], "line": 1.25}], "l", "t")
    rect(slide, X0, 4.16, 1.60, 0.056, RED3)
    if sp.get("subtitle"):
        txt(slide, X0, 4.44, XW - 0.5, 1.40,
            [{"segs": [(sp["subtitle"], {"size": 15, "color": INK2})], "line": 1.6}], "l", "t")


def L_closing(slide, sp, ctx):
    """封底（原件 p51 实测）：深蓝渐变＋金线＋46pt 金主字＋★三行。"""
    gradient_bg(slide, RGBColor(0x24, 0x40, 0x9E), RGBColor(0x0B, 0x15, 0x33), 230)
    for (x, y, d, c) in [(0.000, 0.000, 1.528, 0x2C4A9E), (0.417, 0.833, 0.833, 0x2C4A9E),
                         (11.944, 5.972, 1.389, 0x2C4A9E), (11.250, 5.278, 0.778, 0x2C4A9E),
                         (1.667, 5.278, 2.222, 0xFFD966), (8.611, 0.556, 4.167, 0x24409E)]:
        rect(slide, x, y, d, d, RGBColor((c >> 16) & 0xFF, (c >> 8) & 0xFF, c & 0xFF), shape=MSO_SHAPE.DIAMOND)
    rect(slide, 4.583, 2.583, 4.167, 0.028, GOLD)
    txt(slide, 3.194, 2.922, 6.944, 1.111,
        [{"segs": [(sp.get("title", "感谢聆听　敬请指导"), {"size": 46, "bold": True, "color": GOLD})], "line": 1.25}], "c", "m")
    rect(slide, 4.583, 4.472, 4.167, 0.028, GOLD)
    sub = sp.get("subtitle", "")
    if sub:
        paras = []
        for seg in sub.split("★"):
            seg = seg.strip()
            if not seg:
                continue
            if "：" in seg:
                k, v = seg.split("：", 1)
                paras.append({"segs": [("★ " + k + "：", {"size": 12.5, "bold": True, "color": WHITE}),
                                   (v, {"size": 12.5, "bold": True, "color": GOLD})],
                              "line": 1.35, "space_after": 6})
            else:
                paras.append({"segs": [(seg, {"size": 12.5, "color": GOLD})], "line": 1.35, "space_after": 6})
        txt(slide, 1.77, 4.86, 9.80, 1.75, paras, "c", "t")
    logo(slide, 11.389, 0.292, 1.528, 0.542, white=True)
    if ctx.get("page"):
        txt(slide, 5.278, 7.167, 2.778, 0.194,
            [{"segs": [(f"第 {ctx['page']} 页 共 {ctx['total']} 页", {"size": 10, "color": WHITE})], "line": 1.25}], "c", "m")


# ---------------------------------------------------------------- 图形化版式（v1.2）
# 原件里的架构图/拓扑图/角色图/矩阵图不是“几个框”，而是有层次、色带、连线与编号的图形。
# 这里把 6 份原件反复出现的 6 类图形固化成版式：arch / bridge / topo / stake / flow / matrix / pillars。


def grad_rect(slide, x, y, w, h, c1, c2, angle=90, line=None, lw=0.75,
              shape=MSO_SHAPE.RECTANGLE):
    """渐变块（封面/幕封同款质感，用于架构图顶带与中心枢纽）。"""
    sp = rect(slide, x, y, w, h, fill=c1, line=line, lw=lw, shape=shape)
    try:
        sp.fill.gradient()
        st = sp.fill.gradient_stops
        st[0].color.rgb = c1
        st[0].position = 0.0
        st[1].color.rgb = c2
        st[1].position = 1.0
        sp.fill.gradient_angle = angle
    except Exception:
        pass
    return sp


def conn(slide, x1, y1, x2, y2, color=BLUE_M, w=1.25, arrow=True):
    """直线连接件；arrow=True 时在终点画实心箭头（系统集成方向）。"""
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                   Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = color
    c.line.width = Pt(w)
    ln = c.line._get_or_add_ln()
    if arrow:
        te = etree.SubElement(ln, qn("a:tailEnd"))
        te.set("type", "triangle")
        te.set("w", "med")
        te.set("len", "med")
    return c


def _band_label(slide, x, y, w, h, label, sub, col):
    lab = rect(slide, x, y, w, h, col)
    paras = [{"segs": [(label, {"size": 11, "bold": True, "color": WHITE})], "line": 1.18}]
    if sub:
        paras.append({"segs": [(sub, {"size": 9, "color": RGBColor(0xDD, 0xE4, 0xF5)})], "line": 1.2})
    shape_text(lab, paras)
    return lab


def _tile(slide, x, y, w, h, it, accent, fill=WHITE, title_size=11, body_size=9.5):
    """架构图里的一个能力块：左侧色条＋标题＋说明（不是光秃秃的框）。"""
    rect(slide, x, y, w, h, fill, CARD_LINE, 0.5)
    rect(slide, x, y, 0.042, h, accent)
    paras = [{"segs": [(it.get("title", ""), {"size": title_size, "bold": True, "color": BLUE})], "line": 1.2}]
    body = it.get("body") or ""
    if body and h >= 0.58:
        cpl = max(6, int((w - 0.28) * 72 / (body_size * 1.02)))     # 每行可容纳的汉字数
        lines = max(1, int((h - 0.30) * 72 / (body_size * 1.30)))   # 可用行数
        room = max(8, cpl * lines)
        paras.append({"segs": [(body[:room] + ("…" if len(body) > room else ""),
                                {"size": body_size, "color": MUTE})], "line": 1.25,
                      "space_before": 1})
    txt(slide, x + 0.14, y + 0.06, w - 0.24, h - 0.10, paras, "l", "m")


def L_arch(slide, sp, ctx):
    """分层架构（原件“目标—投入—三大业务域—AI+—路线”整页图形）。
    bands 自上而下堆叠；label 列＋能力块；可选 crest 顶带、base 底座。"""
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"),
           footer=ctx.get("footer"))
    y = Y_TOP
    if sp.get("lead"):
        body_lead(slide, sp["lead"], Y_TOP)
        y = Y_TOP + 0.417 + 0.14
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    crest, base = sp.get("crest"), sp.get("base")
    bands = sp.get("bands") or []
    gap = 0.10
    crest_h = 0.70 if crest else 0.0
    base_h = 0.56 if base else 0.0
    n = max(1, len(bands))
    extra = gap * ((1 if crest else 0) + (1 if base else 0) + max(0, n - 1))
    bh = max(0.58, (y_bot - y - crest_h - base_h - extra) / n)
    if crest:
        if isinstance(crest, str):
            crest = {"text": crest}
        c = grad_rect(slide, X0, y, XW, crest_h, RGBColor(0x1B, 0x2A, 0x6B), BLUE, 0)
        paras = [{"segs": [(crest.get("text", ""), {"size": 14.5, "bold": True, "color": WHITE})],
                  "line": 1.2}]
        if crest.get("sub"):
            paras.append({"segs": [(crest["sub"], {"size": 9, "color": RGBColor(0xD6, 0xDE, 0xF2)})],
                          "line": 1.2})
        shape_text(c, paras)
        y += crest_h + gap
    lab_w = float(sp.get("label_w", 1.88))
    for bi, band in enumerate(bands):
        col = {"blue": BLUE, "mid": BLUE_M, "red": RED, "dark": BLUE_D}.get(band.get("tone", "blue"), BLUE)
        _band_label(slide, X0, y, lab_w, bh, band.get("label", ""), band.get("sub"), col)
        items = band.get("items", [])
        m = max(1, len(items))
        tw = (XW - lab_w - 0.10 - 0.08 * (m - 1)) / m
        for k, it in enumerate(items):
            x = X0 + lab_w + 0.10 + k * (tw + 0.08)
            fill = WHITE if bi % 2 == 0 else PALEBLUE
            _tile(slide, x, y, tw, bh, it, RED2 if it.get("key") else (BLUE if bi % 2 == 0 else BLUE_M),
                  fill)
        y += bh + gap
    if base:
        b = grad_rect(slide, X0, y, XW, base_h, BLUE_D, RGBColor(0x0E, 0x1A, 0x40))
        btext = base if isinstance(base, str) else base.get("text", "")
        shape_text(b, [{"segs": [(btext, {"size": 12, "bold": True, "color": WHITE})], "line": 1.2}])
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_bridge(slide, sp, ctx):
    """三段桥接（原件“设计阶段 — CAPP 核心桥梁 — 加工制造阶段”）：两侧白卡＋中间渐变枢纽＋双箭头。"""
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"),
           footer=ctx.get("footer"))
    y = Y_TOP
    if sp.get("lead"):
        body_lead(slide, sp["lead"], Y_TOP)
        y = Y_TOP + 0.417 + 0.14
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    wide = sp.get("wide")
    wide_h = 0.86 if wide else 0.0
    h = min(4.36, y_bot - y - wide_h - 0.18)
    items = list(sp.get("items") or [])[:3]
    while len(items) < 3:
        items.append({})
    lw, mw, aw = 3.46, 4.30, 0.52
    total = lw * 2 + mw + aw * 2 + 0.16
    x = X0 + (XW - total) / 2
    cy = y + h / 2

    def side_card(xx, it):
        rect(slide, xx, y, lw, h, WHITE, CARD_LINE, 0.75)
        rect(slide, xx, y, lw, 0.058, BLUE)
        if it.get("icon"):
            icon(slide, xx + 0.28, y + 0.28, 0.36, it["icon"], BLUE)
        txt(slide, xx + (0.80 if it.get("icon") else 0.28), y + 0.24, lw - 0.95, 0.40,
            [{"segs": [(it.get("title", ""), {"size": 14.5, "bold": True, "color": BLUE})], "line": 1.2}], "l", "m")
        if it.get("body"):
            txt(slide, xx + 0.28, y + 0.86, lw - 0.56, h - 1.95,
                [{"segs": [(it["body"], {"size": 10.5, "color": INK})], "line": 1.4}], "l", "t")
        carriers = it.get("carriers") or []
        if carriers:
            txt(slide, xx + 0.28, y + h - 1.02, lw - 0.56, 0.22,
                [{"segs": [(it.get("carrier_label", "要素"), {"size": 9.5, "bold": True, "color": RED2})],
                  "line": 1.1}], "l", "m")
            cx0 = xx + 0.28
            for c in carriers[:3]:
                wch = min(lw - 0.56, 0.152 * len(c) + 0.26)
                ch = rect(slide, cx0, y + h - 0.72, wch, 0.32, PALEBLUE, None)
                shape_text(ch, [{"segs": [(c, {"size": 9.5, "color": BLUE})], "line": 1.15}])
                cx0 += wch + 0.08
        if it.get("corner"):
            cc = rect(slide, xx + lw - 0.62, y + 0.20, 0.46, 0.30, PALE, RED2, 0.75)
            shape_text(cc, [{"segs": [(it["corner"], {"size": 10, "bold": True, "color": RED2})], "line": 1.1}])

    side_card(x, items[0])
    side_card(x + lw + aw + 0.08 + mw + 0.08 + aw, items[2])
    mx = x + lw + aw + 0.08
    mid = grad_rect(slide, mx, y + 0.18, mw, h - 0.36, BLUE, RGBColor(0x12, 0x22, 0x5C), 115,
                    shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    mp = [{"segs": [(items[1].get("title", ""), {"size": 19, "bold": True, "color": WHITE})], "line": 1.2}]
    if items[1].get("body"):
        mp.append({"segs": [(items[1]["body"], {"size": 10, "color": RGBColor(0xDD, 0xE4, 0xF5)})],
                   "line": 1.35, "space_before": 4})
    shape_text(mid, mp)
    for ax in (x + lw + 0.04, mx + mw + 0.04):
        ar = rect(slide, ax, cy - 0.20, aw - 0.02, 0.40, RED2, shape=MSO_SHAPE.RIGHT_ARROW)
        ar.text_frame.word_wrap = False
    if wide:
        wy = y + h + 0.18
        rect(slide, X0, wy, XW, wide_h, BANNER)
        rect(slide, X0, wy, 0.042, wide_h, RED2)
        if wide.get("icon"):
            icon(slide, X0 + 0.22, wy + (wide_h - 0.30) / 2, 0.30, wide["icon"], RED2)
        txt(slide, X0 + 0.66, wy + 0.06, 2.0, wide_h - 0.12,
            [{"segs": [(wide.get("title", ""), {"size": 12, "bold": True, "color": BLUE})], "line": 1.2}],
            "l", "m")
        txt(slide, X0 + 2.62, wy + 0.06, XW - 2.86, wide_h - 0.12,
            [{"segs": [(wide.get("body", ""), {"size": 10.5, "color": INK})], "line": 1.35}], "l", "m")
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_topo(slide, sp, ctx):
    """系统集成拓扑：中心枢纽＋两侧系统节点＋带箭头连线（原件 OA/PLM/ERP/MOM 集成页）。"""
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"),
           footer=ctx.get("footer"))
    y = Y_TOP
    if sp.get("lead"):
        body_lead(slide, sp["lead"], Y_TOP)
        y = Y_TOP + 0.417 + 0.14
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    hub = sp.get("hub") or {"title": "CAPP"}
    nodes = [n for n in (sp.get("nodes") or []) if isinstance(n, dict)]
    left = [n for n in nodes if n.get("side", "l") == "l"]
    right = [n for n in nodes if n.get("side") == "r"]
    if not right and not any(n.get("side") for n in nodes):
        half = (len(nodes) + 1) // 2
        left, right = nodes[:half], nodes[half:]

    hw, hh = float(sp.get("hub_w", 3.20)), float(sp.get("hub_h", 1.18))
    cx, cy = X0 + XW / 2, y + (y_bot - y) / 2
    nw, nh = 2.52, 0.64
    lx, rx = X0 + 0.02, X0 + XW - nw - 0.02
    span = y_bot - y - 0.30

    def node_y(i, n):
        if n == 1:
            return cy - nh / 2
        top = y + 0.10
        step = (span - nh) / (n - 1)
        return top + i * step

    # 先画连线（在卡片下层）；dir="in" 为上游→枢纽，默认枢纽→下游
    for side, arr, nx in (("l", left, lx + nw), ("r", right, rx)):
        for i, nd in enumerate(arr):
            ny = node_y(i, len(arr)) + nh / 2
            hx = cx - hw / 2 if side == "l" else cx + hw / 2
            if nd.get("dir") == "in":
                conn(slide, nx, ny, hx, cy, BLUE_M, 1.25, True)
            else:
                conn(slide, hx, cy, nx, ny, BLUE_M, 1.25, True)

    for side, arr, nx in (("l", left, lx), ("r", right, rx)):
        for i, nd in enumerate(arr):
            ny = node_y(i, len(arr))
            rect(slide, nx, ny, nw, nh, WHITE, CARD_LINE, 0.75)
            rect(slide, nx, ny, 0.05, nh, RED2 if nd.get("tone") == "red" else BLUE)
            if nd.get("icon"):
                icon(slide, nx + 0.16, ny + (nh - 0.26) / 2, 0.26, nd["icon"], BLUE)
            txt(slide, nx + 0.50, ny + 0.05, nw - 0.60, nh - 0.10,
                [{"segs": [(nd.get("title", ""), {"size": 11, "bold": True, "color": BLUE})], "line": 1.15},
                 {"segs": [(nd.get("note", ""), {"size": 8.5, "color": MUTE})], "line": 1.15}][:2 if nd.get("note") else 1],
                "l", "m")

    hp = [{"segs": [(hub.get("title", ""), {"size": 17, "bold": True, "color": WHITE})], "line": 1.15}]
    if hub.get("sub"):
        hp.append({"segs": [(hub["sub"], {"size": 9.5, "color": RGBColor(0xDD, 0xE4, 0xF5)})],
                   "line": 1.2, "space_before": 2})
    hb = grad_rect(slide, cx - hw / 2, cy - hh / 2, hw, hh, BLUE, RGBColor(0x12, 0x22, 0x5C), 115,
                   shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    shape_text(hb, hp)
    legend = sp.get("legend")
    if legend:
        txt(slide, X0, y_bot - 0.06, XW, 0.22,
            [{"segs": [(legend, {"size": 9, "color": MUTE2})], "line": 1.2}], "r", "m")
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_stake(slide, sp, ctx):
    """角色/干系人矩阵（原件“六类用户”页）：圆形图标徽章＋角色＋职责，3×2 阵列。"""
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"),
           footer=ctx.get("footer"))
    y = Y_TOP
    if sp.get("lead"):
        body_lead(slide, sp["lead"], Y_TOP)
        y = Y_TOP + 0.417 + 0.14
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    items = [it for it in (sp.get("items") or []) if isinstance(it, dict)][:6]
    n = max(1, len(items))
    cols = int(sp.get("cols") or (3 if n > 2 else n))
    cols = max(1, min(cols, n))
    rows = math.ceil(n / cols)
    gap = 0.16
    cw = (XW - gap * (cols - 1)) / cols
    chh = (y_bot - y - gap * (rows - 1)) / rows
    for i, it in enumerate(items):
        r, c = divmod(i, cols)
        x = X0 + c * (cw + gap)
        yy = y + r * (chh + gap)
        rect(slide, x, yy, cw, chh, WHITE, CARD_LINE, 0.75)
        tone = RED if it.get("tone") == "red" else BLUE
        d = 0.62
        circ = rect(slide, x + 0.22, yy + 0.22, d, d, tone, shape=MSO_SHAPE.OVAL)
        circ.text_frame.word_wrap = False
        if it.get("icon"):
            icon(slide, x + 0.22 + (d - 0.30) / 2, yy + 0.22 + (d - 0.30) / 2, 0.30, it["icon"], WHITE)
        txt(slide, x + 1.00, yy + 0.24, cw - 1.55, 0.34,
            [{"segs": [(it.get("title", ""), {"size": 13.5, "bold": True, "color": tone})], "line": 1.15}], "l", "m")
        if it.get("tag"):
            tg = rect(slide, x + cw - 0.96, yy + 0.26, 0.78, 0.28, PALE, None)
            shape_text(tg, [{"segs": [(it["tag"], {"size": 8.5, "color": RED2})], "line": 1.1}])
        bparas = []
        if it.get("body"):
            bparas.append({"segs": [(it["body"], {"size": 10.5, "color": INK})], "line": 1.35})
        for b in (it.get("points") or [])[:3]:
            bparas.append({"segs": [("▪ " + str(b), {"size": 9.5, "color": MUTE})], "line": 1.3,
                           "space_before": 3})
        if bparas:
            txt(slide, x + 0.24, yy + 0.98, cw - 0.48, chh - 1.08, bparas, "l", "t")
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_flow(slide, sp, ctx):
    """横向流程箭头（原件“立项—设计—工艺—制造—交付”类）：楔形步骤＋下方说明。"""
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"),
           footer=ctx.get("footer"))
    y = Y_TOP
    if sp.get("lead"):
        body_lead(slide, sp["lead"], Y_TOP)
        y = Y_TOP + 0.417 + 0.14
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    items = [it for it in (sp.get("items") or []) if isinstance(it, dict)][:6]
    n = max(1, len(items))
    ch_h = 0.80
    sw = XW / n
    foot = sp.get("foot")
    foot_h = 0.50 if foot else 0.0
    avail = y_bot - y
    card_h = max(1.2, avail - ch_h - 0.42 - 0.10 - (foot_h + 0.10 if foot else 0))
    group_h = ch_h + 0.42 + card_h + (foot_h + 0.10 if foot else 0)
    if group_h < avail:
        y += (avail - group_h) / 2
    card_y = y + ch_h + 0.42
    for i, it in enumerate(items):
        x = X0 + i * sw
        tone = RED2 if (i == n - 1 and n > 2) else (BLUE if i % 2 == 0 else BLUE_M)
        ar = rect(slide, x, y, sw + (0.22 if i else 0.0), ch_h, tone,
                  shape=MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON)
        shape_text(ar, [{"segs": [(f"{i + 1:02d}  {it.get('title', '')}",
                                   {"size": 10.5, "bold": True, "color": WHITE})], "line": 1.15}])
        cx0 = x + 0.06
        cw0 = sw - 0.14
        rect(slide, cx0, card_y, cw0, card_h, WHITE, CARD_LINE, 0.6)
        rect(slide, cx0, card_y, cw0, 0.045, tone)
        paras = []
        if it.get("body"):
            paras.append({"segs": [(it["body"], {"size": 9.5, "color": INK})], "line": 1.35})
        for b in (it.get("bullets") or [])[:4]:
            paras.append({"segs": [("▪ " + str(b), {"size": 9, "color": MUTE})], "line": 1.3,
                          "space_before": 2})
        if paras:
            txt(slide, cx0 + 0.12, card_y + 0.12, cw0 - 0.24, card_h - 0.24, paras, "l", "m")
    if foot:
        fy = card_y + card_h + 0.10
        rect(slide, X0, fy, XW, foot_h, BANNER)
        rect(slide, X0, fy, 0.042, foot_h, RED2)
        txt(slide, X0 + 0.24, fy, XW - 0.48, foot_h,
            [{"segs": [(foot, {"size": 10.5, "bold": True, "color": BLUE})], "line": 1.2}], "l", "m")
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_matrix(slide, sp, ctx):
    """权限/功能矩阵：表头深蓝＋行标签浅蓝＋●/○/— 三态（原件“四维权限”页）。"""
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"),
           footer=ctx.get("footer"))
    y = Y_TOP
    if sp.get("lead"):
        body_lead(slide, sp["lead"], Y_TOP)
        y = Y_TOP + 0.417 + 0.14
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    cols = [c for c in (sp.get("columns") or [])]
    rows = [r for r in (sp.get("rows") or []) if isinstance(r, dict)]
    if not cols:
        cols = ["维度", "说明"]
    lab_w = float(sp.get("label_w", 2.55))
    ncol = max(1, len(cols) - 1)
    cw = (XW - lab_w) / ncol
    hh = 0.52
    rh = min(1.00, max(0.40, (y_bot - y - hh) / max(1, len(rows))))
    used = hh + rh * len(rows)
    if used < y_bot - y - 0.30:
        y += (y_bot - y - used) / 2
    hd = rect(slide, X0, y, lab_w, hh, BLUE)
    shape_text(hd, [{"segs": [(cols[0], {"size": 10.5, "bold": True, "color": WHITE})], "line": 1.15}])
    for k, c in enumerate(cols[1:]):
        hc = rect(slide, X0 + lab_w + k * cw, y, cw, hh, BLUE_M)
        shape_text(hc, [{"segs": [(c, {"size": 10.5, "bold": True, "color": WHITE})], "line": 1.15}])
    yy = y + hh
    for i, r in enumerate(rows):
        fill = WHITE if i % 2 == 0 else RGBColor(0xF7, 0xF9, 0xFD)
        lb = rect(slide, X0, yy, lab_w, rh, PALEBLUE, CARD_LINE2, 0.5)
        shape_text(lb, [{"segs": [(r.get("label", ""), {"size": 10.5, "bold": True, "color": BLUE})], "line": 1.15}],
                   "l")
        for k in range(ncol):
            cell = (r.get("cells") or [""] * ncol)
            v = str(cell[k]) if k < len(cell) else ""
            cx0 = X0 + lab_w + k * cw
            rect(slide, cx0, yy, cw, rh, fill, CARD_LINE2, 0.5)
            color = BLUE if v in ("●", "√") else (MUTE2 if v in ("○", "—", "") else (RED2 if v in ("×", "✕") else INK))
            size = 15 if v in ("●", "○", "√", "×", "✕") else 9.5
            txt(slide, cx0 + 0.05, yy, cw - 0.10, rh,
                [{"segs": [(v, {"size": size, "bold": v in ("●", "√"), "color": color})], "line": 1.15}], "c", "m")
        yy += rh
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))


def L_pillars(slide, sp, ctx):
    """并列支柱（原件“四维权限/四条主线”类）：顶条＋圆形徽章＋支柱标题＋说明＋底部标签。"""
    bg_picture(slide)
    chrome(slide, ctx["page"], ctx["total"], sp.get("chapter"), sp.get("section"),
           footer=ctx.get("footer"))
    y = Y_TOP
    if sp.get("lead"):
        body_lead(slide, sp["lead"], Y_TOP)
        y = Y_TOP + 0.417 + 0.14
    y_bot = Y_BOT_T if sp.get("takeaway") else Y_BOT
    base_h = 0.12 if sp.get("base", True) else 0.0
    items = [it for it in (sp.get("items") or []) if isinstance(it, dict)][:5]
    n = max(1, len(items))
    gap = 0.16
    cw = (XW - gap * (n - 1)) / n
    h = y_bot - y - base_h - 0.10
    for i, it in enumerate(items):
        x = X0 + i * (cw + gap)
        rect(slide, x, y, cw, h, WHITE, CARD_LINE, 0.75)
        tone = RED if it.get("tone") == "red" else BLUE
        rect(slide, x, y, cw, 0.075, tone)
        d = 0.64
        rect(slide, x + cw / 2 - d / 2, y + 0.26, d, d, PALEBLUE, shape=MSO_SHAPE.OVAL)
        if it.get("icon"):
            icon(slide, x + cw / 2 - 0.15, y + 0.26 + (d - 0.30) / 2, 0.30, it["icon"], tone)
        txt(slide, x + 0.12, y + 1.02, cw - 0.24, 0.42,
            [{"segs": [(it.get("title", ""), {"size": 13, "bold": True, "color": tone})], "line": 1.15}], "c", "m")
        rect(slide, x + 0.30, y + 1.50, cw - 0.60, 0.014, CARD_LINE)
        if it.get("body") or it.get("points"):
            paras = []
            if it.get("body"):
                paras.append({"segs": [(it["body"], {"size": 10.5, "color": INK})], "line": 1.4})
            for b in (it.get("points") or [])[:4]:
                paras.append({"segs": [("▪ " + str(b), {"size": 9.5, "color": MUTE})], "line": 1.35,
                              "space_before": 3})
            txt(slide, x + 0.24, y + 1.66, cw - 0.48, h - 2.40, paras, "l", "t")
        if it.get("sub"):
            sc = rect(slide, x + 0.20, y + h - 0.56, cw - 0.40, 0.34, PALE, None)
            shape_text(sc, [{"segs": [(it["sub"], {"size": 9.5, "bold": True, "color": RED2})], "line": 1.15}])
    if base_h:
        rect(slide, X0, y_bot - base_h, XW, base_h, BLUE)
    if sp.get("takeaway"):
        takeaway(slide, sp["takeaway"], sp.get("source"))
LAYOUTS = {
    "cover": L_cover,
    "cover_reception": L_cover_reception,
    "agenda": L_agenda,
    "section": L_section,
    "stack": L_stack,
    "tri": L_tri,
    "grid": L_grid,
    "kpi": L_kpi,
    "cards": L_cards,
    "steps": L_steps,
    "process": L_steps,
    "compare": L_compare,
    "table": L_table,
    "layers": L_layers,
    "architecture": L_layers,
    "arch": L_arch,
    "bridge": L_bridge,
    "topo": L_topo,
    "stake": L_stake,
    "flow": L_flow,
    "matrix": L_matrix,
    "pillars": L_pillars,
    "rows": L_rows,
    "statement": L_statement,
    "closing": L_closing,
}


def build(spec, out_path):
    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    blank = prs.slide_layouts[6]
    slides = spec.get("slides") or spec.get("pages") or []
    total = len(slides)
    brand = spec.get("brand") or {}
    footer = brand.get("footer") or spec.get("footer")
    # 页面级 chapter/section 缺省时回落到顶层默认值（pages 写法更顺手）
    d_chapter, d_section = spec.get("chapter"), spec.get("section")
    for i, sp in enumerate(slides, 1):
        if (d_chapter or d_section) and isinstance(sp, dict):
            sp = dict(sp)
            if d_chapter and not sp.get("chapter"):
                sp["chapter"] = d_chapter
            if d_section and not sp.get("section"):
                sp["section"] = d_section
        slide = prs.slides.add_slide(blank)
        layout = sp.get("layout", "cards")
        fn = LAYOUTS.get(layout)
        if fn is None:
            raise SystemExit(f"未知 layout: {layout}（可用：{', '.join(sorted(LAYOUTS))}）")
        ctx = {"page": i, "total": total, "footer": footer}
        fn(slide, sp, ctx)
    prs.save(str(out_path))
    return total


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("spec")
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    spec = json.loads(Path(a.spec).read_text(encoding="utf-8-sig"))
    out = Path(a.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    n = build(spec, out)
    print(json.dumps({"ok": True, "slides": n, "out": str(out)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
