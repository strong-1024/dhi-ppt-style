# -*- coding: utf-8 -*-
"""一条命令出稿：spec.json → pptx → 逐页 PNG → 联系表 → 溢出体检。

用法：
  python dhi_make.py spec.json                      # 只出稿 + 体检（约 0.7 秒）
  python dhi_make.py spec.json --render             # 再渲染（增量：只渲改动页）
  python dhi_make.py spec.json --render --pages 5,8 # 只渲指定页
  python dhi_make.py --warm                         # 预热渲染守护进程（4.8 秒，一次就够）
  python dhi_make.py --stop                         # 关闭渲染守护进程

性能（12 页实测）：
  出稿            0.6 s
  体检            0.1 s
  渲染全部        1.4 s（守护进程热态）／ 4.8 s（冷启动）
  渲染单页        0.4 s
  文案未改再跑    0.6 s（PNG 缓存命中，零渲染）

设计目的：把"改一版—看一版"的往返压到一次工具调用、1~2 秒。
"""
import argparse
import hashlib
import json
import re
import sys
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8")
    except Exception:
        pass

import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import dhi_build as B  # noqa: E402
import dhi_render as R  # noqa: E402


def check(spec_path, pptx):
    """静态体检：文本溢出、越界、字号过小。不依赖 PowerPoint。"""
    from pptx import Presentation
    prs = Presentation(str(pptx))
    W, H = 13.333, 7.5
    issues = []
    for pi, s in enumerate(prs.slides, 1):
        for sh in s.shapes:
            if not sh.has_text_frame:
                continue
            text = sh.text_frame.text.strip()
            if not text:
                continue
            x, y = sh.left / 914400, sh.top / 914400
            w, h = sh.width / 914400, sh.height / 914400
            if x < -0.02 or y < -0.02 or x + w > W + 0.02 or y + h > H + 0.02:
                issues.append([pi, "越界", f"{x:.2f},{y:.2f} {w:.2f}x{h:.2f}", text[:24]])
            size = 12.0
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if r.font.size:
                        size = r.font.size.pt
                        break
                if size != 12.0:
                    break
            # 纯数值/数值+单位（KPI）按设计单行，几何估算必误报，直接跳过溢出判定
            if re.match(r"^[\d.,]+\s*(%|[万亿]?元|亿|万|个|项|人|倍|家|台|套|天|吨|米|GB|TB|[A-Za-z]{1,3})?$",
                        text.replace("\n", "")):
                continue
            need = B.est_h(text, max(0.3, w), size, 1.35) if w > 0 else 0
            if h > 0 and need > h * 1.06 + 0.05:
                issues.append([pi, "疑似溢出", f"需{need:.2f}>框{h:.2f}", text[:24]])
            if size < 9 and len(text) > 12:
                issues.append([pi, "字号偏小", f"{size}pt", text[:24]])
    return issues


def sheet(pngs, out, cols=3, cw=700):
    from PIL import Image
    if not pngs:
        return None
    ch = int(cw * 9 / 16)
    rows = (len(pngs) + cols - 1) // cols
    s = Image.new("RGB", (cols * cw, rows * ch), "white")
    for k, p in enumerate(pngs):
        s.paste(Image.open(p).resize((cw, ch)), ((k % cols) * cw, (k // cols) * ch))
    s.save(out)
    return out


def _dirty(slides, pngdir, old):
    """按 spec 每页内容哈希判断哪些页需要重渲。"""
    dirty = []
    for i, sp in enumerate(slides, 1):
        h = hashlib.md5(
            json.dumps(sp, ensure_ascii=False, sort_keys=True).encode()
        ).hexdigest()
        if old.get(str(i)) != h or not (pngdir / f"p{i:02d}.png").exists():
            dirty.append(i)
        old[str(i)] = h
    return dirty


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("spec", nargs="?")
    ap.add_argument("--out", default=None)
    ap.add_argument("--render", action="store_true")
    ap.add_argument("--pngdir", default=None)
    ap.add_argument("--width", type=int, default=1500)
    ap.add_argument("--pages", default=None, help="只渲染指定页，如 5 或 5,8,12")
    ap.add_argument("--force", action="store_true", help="忽略 PNG 缓存，强制重渲")
    ap.add_argument("--warm", action="store_true", help="预热渲染守护进程")
    ap.add_argument("--stop", action="store_true", help="关闭渲染守护进程")
    a = ap.parse_args()

    if a.stop:
        print(json.dumps({"daemon": "stopped" if R.stop() else "not running"}))
        return
    if a.warm:
        print(json.dumps({"daemon": f"ready in {R.warm():.2f}s"}))
        return
    if not a.spec:
        ap.error("需要 spec.json")

    t0 = time.time()
    spec = json.load(open(a.spec, encoding="utf-8"))
    out = Path(a.out) if a.out else Path(a.spec).with_suffix(".pptx")
    res = B.build(spec, str(out))
    t_build = time.time()
    issues = check(a.spec, out)
    t_check = time.time()

    rep = {
        "build": res,
        "issues": issues,
        "t_build": round(t_build - t0, 2),
        "t_check": round(t_check - t_build, 2),
    }

    if a.render:
        pngdir = Path(a.pngdir) if a.pngdir else out.with_suffix("").parent / (out.stem + "_png")
        pngdir.mkdir(parents=True, exist_ok=True)
        cache_f = pngdir / ".cache.json"
        old = json.load(open(cache_f, encoding="utf-8")) if cache_f.exists() else {}
        slides = spec.get("slides") or spec.get("pages") or []
        dirty = _dirty(slides, pngdir, old)
        if a.force:
            todo = list(range(1, len(slides) + 1))
        elif a.pages:
            want = [int(x) for x in a.pages.split(",")]
            todo = [i for i in want if i in dirty or not (pngdir / f"p{i:02d}.png").exists()]
        else:
            todo = dirty
        if todo:
            R.render(out, pngdir, a.width, todo)
        cache_f.write_text(json.dumps(old), encoding="utf-8")
        pngs = sorted(pngdir.glob("p*.png"))
        rep["rendered"] = todo
        rep["reused"] = [i for i in range(1, len(slides) + 1) if i not in todo]
        rep["pngs"] = len(pngs)
        rep["sheet"] = str(sheet(pngs, out.with_suffix("").parent / (out.stem + "_sheet.png")))
        rep["t_total"] = round(time.time() - t0, 2)

    print(json.dumps(rep, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
