# -*- coding: utf-8 -*-
"""任意 .pptx → 可读文案大纲（文本 dump）。

用途：把"别人的 PPT"改成大连重工风格时，最慢的一步是逐页看清原文。
逐页渲染看图太贵；这个脚本把每页文字按位置和字号 dump 成紧凑大纲，
一次读完 40 页只要 0.5 秒。

用法：
  python dhi_extract.py 源文件.pptx                      # 打印大纲
  python dhi_extract.py 源文件.pptx --out outline.txt    # 存文件
  python dhi_extract.py 源文件.pptx --spec draft.json    # 顺便吐 spec 草稿
  python dhi_extract.py 源文件.pptx --pages 3-8          # 只取指定页

输出格式（每页）：
  === p3  shapes=25 ===
  [28pt] AI 在个人与工作中的应用分享      <- 字号越大越靠前，方便认标题
  [15pt] 一、个人价值
  [12pt] 三个台阶：从省力，到便利，到验证
  [11pt] 本地电脑小程序：计算、推理、辅助判断。
"""
import argparse
import json
import re
import sys
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8")
    except Exception:
        pass

from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

EMU = 914400.0


def _is_group(sh):
    """容错判组：匿名/未知 shape 直接取 shape_type 会抛 NotImplementedError。"""
    try:
        return sh.shape_type == MSO_SHAPE_TYPE.GROUP
    except Exception:
        return hasattr(sh, "shapes") and sh.shape_type is None


def _flat(shapes):
    """递归展开组合形状——政务 PPT 的文字几乎全在 group 里。"""
    for sh in shapes:
        if _is_group(sh):
            try:
                subs = list(sh.shapes)
            except Exception:
                subs = []
            if subs:
                for sub in _flat(subs):
                    yield sub
                continue
        yield sh


def _clean(s):
    return re.sub(r"\s+", " ", s).strip()


def page_texts(slide):
    """一页里所有非空文本：文字、字号、位置。"""
    out = []
    for sh in _flat(slide.shapes):
        if not sh.has_text_frame:
            continue
        lines, size = [], 0.0
        for p in sh.text_frame.paragraphs:
            seg = "".join(r.text for r in p.runs).strip()
            if not seg:
                continue
            lines.append(seg)
            for r in p.runs:
                if r.font.size:
                    size = max(size, r.font.size.pt)
        if not lines:
            continue
        try:
            x, y = sh.left / EMU, sh.top / EMU
            w = sh.width / EMU
        except TypeError:
            x = y = w = 0.0
        out.append({"lines": lines, "size": size or 12.0,
                    "x": round(x, 2), "y": round(y, 2), "w": round(w, 2)})
    out.sort(key=lambda d: (round(d["y"], 1), d["x"]))
    return out


def _is_pageno(s):
    t = s.strip()
    return bool(re.fullmatch(r"[第\s]*\d+\s*[页]?\s*共?\s*\d*\s*页?|\d+\s*/\s*\d+", t))


def outline(src, pages=None, max_slides=None):
    prs = Presentation(str(src))
    lines = []
    for i, s in enumerate(prs.slides, 1):
        if pages and i not in pages:
            continue
        if max_slides and i > max_slides:
            break
        ts = page_texts(s)
        lines.append(f"=== p{i}  shapes={len(list(_flat(s.shapes)))} ===")
        if not ts:
            lines.append("  (无文字)")
        for t in ts:
            txt = " / ".join(_clean(x) for x in t["lines"] if _clean(x))
            if not txt or _is_pageno(txt):
                continue
            lines.append(f"  [{t['size']:.0f}pt] {txt}")
        lines.append("")
    return "\n".join(lines)


def _chapter_of(title):
    m = re.match(r"^([一二三四五六七八九十]+)[、.\s]\s*(.+)$", title.strip())
    return m.group(2).strip() if m else ""


def guess_spec(src, max_slides=None):
    """粗推断 spec 草稿：大字→标题，其余→要点。仅供起步，需人工修 layout。"""
    prs = Presentation(str(src))
    slides = []
    for i, s in enumerate(prs.slides):
        if max_slides and i >= max_slides:
            break
        ts = [t for t in page_texts(s)
              if not _is_pageno(" ".join(t["lines"]))]
        if not ts:
            continue
        ts.sort(key=lambda d: -d["size"])
        head = ts[0]
        hl = [_clean(x) for x in head["lines"] if _clean(x)]
        if head["size"] >= 26:
            slides.append({
                "layout": "cover" if i == 0 else "section",
                "kicker": _chapter_of(hl[0]) if len(hl) > 1 else "",
                "title": hl[-1],
            })
            continue
        kicker = hl[0]
        title = hl[-1] if len(hl) > 1 else kicker
        rest = sorted(ts[1:], key=lambda d: (d["y"], d["x"]))
        body = []
        for t in rest:
            for ln in t["lines"]:
                ln = _clean(ln)
                if ln and len(ln) > 2:
                    body.append(ln[:60])
        slides.append({"layout": "bullets", "chapter": _chapter_of(kicker),
                       "section": title, "lead": "", "bullets": body[:6]})
    return {"title": Path(src).stem, "slides": slides}


def main():
    ap = argparse.ArgumentParser(description="pptx → 文案大纲 / spec 草稿")
    ap.add_argument("src")
    ap.add_argument("--out", default=None, help="大纲输出文件（.txt）")
    ap.add_argument("--spec", default=None, help="同时输出 spec 草稿（.json）")
    ap.add_argument("--pages", default=None, help="如 3-8 或 3,5,9")
    ap.add_argument("--max", type=int, default=None)
    a = ap.parse_args()

    pages = None
    if a.pages:
        pages = set()
        for part in a.pages.split(","):
            if "-" in part:
                lo, hi = part.split("-")
                pages.update(range(int(lo), int(hi) + 1))
            else:
                pages.add(int(part))

    txt = outline(a.src, pages, a.max)
    if a.out:
        Path(a.out).write_text(txt, encoding="utf-8")
        print(json.dumps({"out": a.out, "chars": len(txt)}, ensure_ascii=False))
    else:
        print(txt)
    if a.spec:
        sp = guess_spec(a.src, a.max)
        Path(a.spec).write_text(json.dumps(sp, ensure_ascii=False, indent=1),
                                encoding="utf-8")
        print(json.dumps({"spec": a.spec, "slides": len(sp["slides"])},
                         ensure_ascii=False))


if __name__ == "__main__":
    main()
