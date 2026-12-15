# -*- coding: utf-8 -*-
"""DHI 校色后置脚本（dhi-ppt-style 插件）。

dsh-ppt 引擎把 KPI 大数字硬编码为「首卡主色、其余正文色」，内容页标题为正文深色，
封底标题/★行也非原件落位。本脚本在最终 PPTX 上按大连重工原件做一次确定性校色：

  * KPI Value *      -> 中国红 #D61518（原件 KPI 大数字全红）
  * 内容页 Title      -> 中国红 #D61518（原件章节论点句红）
  * 目录页 Title      -> 重工蓝 #213B92
  * 幕封 Title/Kicker -> 章题蓝 / PART 红（原件蓝带幕封的简化落位）
  * 封面 Title        -> 重工蓝 #213B92
  * 封底 Title        -> 中国红 #D61518
  * 封底 Subtitle     -> ★标签黑 + 值红（按「★…：」切分重建 run）
  * Takeaway box 加粗 run -> 中国红（原件成效条数字红粗）

用法：
  python dhi_finish.py <deck.pptx> [--deck <deck.json>] [--out <out.pptx>]
      [--blue 213B92] [--red D61518]

--deck 缺省取同目录同名 .json；--out 缺省原地覆盖。
每次 ppt_edit / ppt_create 重新生成 PPTX 后需重跑本脚本（HTML 播放器不受影响）。
"""
import argparse
import json
import re
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor

CONTENT_LAYOUTS = {
    "kpi", "cards", "gantt", "table", "chart", "chart-split", "process", "bullets",
    "comparison", "architecture", "matrix", "quadrant", "radar", "waterfall",
    "timeline", "steps", "layers", "funnel", "chevron", "swot", "org", "team",
    "pricing", "gauge", "treemap", "heatmap", "mermaid", "flowchart", "statement",
    "quote", "callout", "image", "image-left", "image-right", "gallery", "bento",
    "pillars", "exec-summary", "takeaways", "roadmap", "swimlane", "scorecard",
    "kpi-grid", "formula-callout", "before-after", "issue-action", "value-chain",
}


def hex_rgb(s):
    s = s.lstrip("#")
    return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def layouts_of(deck_path):
    data = json.loads(Path(deck_path).read_text(encoding="utf-8"))
    slides = data.get("slides") or data.get("project", {}).get("slides") or []
    return [s.get("layout", "") for s in slides]


def paint_runs(shape, rgb):
    n = 0
    if not shape.has_text_frame:
        return 0
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            r.font.color.rgb = rgb
            n += 1
    return n


def paint_fill(shape, rgb):
    """实色填充（Gantt 条形/里程碑：引擎按 status 出绿/橙，违反红蓝纪律）。"""
    try:
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb
        return 1
    except Exception:
        return 0


def rebuild_star_subtitle(shape, blue_black, red):
    """★ 核心价值观：值 ★ 使命：值 … -> 标签黑粗、值红粗。"""
    if not shape.has_text_frame:
        return 0
    total = 0
    for p in shape.text_frame.paragraphs:
        text = "".join(r.text for r in p.runs)
        if "★" not in text:
            continue
        size = None
        for r in p.runs:
            if r.font.size:
                size = r.font.size
                break
        # 清空现有 run
        for r in list(p.runs):
            r._r.getparent().remove(r._r)
        for seg in re.split(r"(?=★)", text):
            if not seg:
                continue
            m = re.match(r"(★[^：:]*[：:])(.*)", seg, re.S)
            parts = [(m.group(1), blue_black), (m.group(2), red)] if m else [(seg, red)]
            for txt, col in parts:
                if not txt:
                    continue
                run = p.add_run()
                run.text = txt
                run.font.bold = True
                run.font.color.rgb = col
                if size:
                    run.font.size = size
                total += 1
    return total


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--deck", default=None)
    ap.add_argument("--out", default=None)
    ap.add_argument("--blue", default="213B92")
    ap.add_argument("--red", default="D61518")
    a = ap.parse_args()

    pptx_path = Path(a.pptx)
    deck_path = Path(a.deck) if a.deck else pptx_path.with_suffix(".json")
    layouts = layouts_of(deck_path) if deck_path.exists() else []
    blue, red = hex_rgb(a.blue), hex_rgb(a.red)
    black = hex_rgb("333333")
    bar_shades = [hex_rgb(a.blue), hex_rgb("2A4B9B"), hex_rgb("1E4D8B")]

    prs = Presentation(str(pptx_path))
    changes = []
    for i, slide in enumerate(prs.slides):
        layout = layouts[i] if i < len(layouts) else ""
        for shape in slide.shapes:
            name = shape.name or ""
            if name.startswith("KPI Value"):
                changes.append((i + 1, name, paint_runs(shape, red)))
            elif name == "Title":
                if layout == "cover":
                    changes.append((i + 1, name, paint_runs(shape, blue)))
                elif layout == "closing":
                    changes.append((i + 1, name, paint_runs(shape, red)))
                elif layout == "agenda":
                    changes.append((i + 1, name, paint_runs(shape, blue)))
                elif layout == "section":
                    changes.append((i + 1, name, paint_runs(shape, blue)))
                elif layout in CONTENT_LAYOUTS:
                    changes.append((i + 1, name, paint_runs(shape, red)))
            elif name == "Kicker" and layout == "section":
                changes.append((i + 1, name, paint_runs(shape, red)))
            elif name == "Subtitle" and layout == "closing":
                changes.append((i + 1, name, rebuild_star_subtitle(shape, black, red)))
            elif name == "Takeaway box" and shape.has_text_frame:
                n = 0
                for p in shape.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.bold:
                            r.font.color.rgb = red
                            n += 1
                if n:
                    changes.append((i + 1, name + " (bold runs)", n))
            elif re.match(r"^Gantt (Bar|Milestone) \d+$", name):
                bi = int(re.search(r"(\d+)$", name).group(1)) - 1
                changes.append((i + 1, name, paint_fill(shape, bar_shades[bi % len(bar_shades)])))

    out = Path(a.out) if a.out else pptx_path
    prs.save(str(out))
    touched = sum(1 for c in changes if c[2])
    runs = sum(c[2] for c in changes)
    print(f"[dhi_finish] slides={len(prs.slides._sldIdLst)} painted_shapes={touched} runs={runs} -> {out}")
    for pg, nm, n in changes:
        if n:
            print(f"  p{pg:02d} {nm}: {n} runs")
    if not layouts:
        print("[dhi_finish] WARN: deck json not found; only KPI/Takeaway rules applied", file=sys.stderr)


if __name__ == "__main__":
    main()