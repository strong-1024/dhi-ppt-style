# -*- coding: utf-8 -*-
"""页级大纲体检：把 spec.json 打印成「页序表」，并按 DHI 汇报体规则挑错。

用法：
  python dhi_plan.py spec.json                # 打印大纲表 + 问题清单
  python dhi_plan.py spec.json --md out.md    # 另存 Markdown 大纲（可直接贴进汇报方案）
  python dhi_plan.py spec.json --json         # 机器可读
  python dhi_plan.py spec.json --strict       # 警告也算失败（交付前用）

只读 spec，不生成 pptx；出稿仍用 dhi_make.py。
"""
import sys
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8")
    except Exception:
        pass
import argparse
import json
import re
from pathlib import Path

# ---------------------------------------------------------------- 规则
VISUAL = {"kpi", "compare", "steps", "process", "layers", "architecture", "tri", "table", "grid", "stack",
          "arch", "bridge", "topo", "stake", "flow", "matrix", "pillars"}
FRAME = {"cover", "cover_reception", "agenda", "section", "closing"}
TEXTY = {"statement", "rows"}
CHROME_LAYOUTS = VISUAL | {"cards", "rows", "statement"}

EMPTY_WORDS = ["进一步提升", "有效赋能", "全面加强", "持续深化", "不断加强", "大力推进",
               "切实增强", "不断优化", "全面提升", "有效提升"]

COLUMN_NAMES = ("情况", "工作", "简介", "建设", "实践", "规划", "进展", "成效", "汇报", "思路", "举措")

LIMITS = {"section": 30, "lead": 45, "body": 80, "bullet": 18, "takeaway": 60, "kpi_note": 40}

MAX_RUN = 2          # 同版式/纯文字页连续上限
FRAME_RATIO = 0.25   # 封面/目录/幕封/封底 占比上限
VISUAL_RATIO = 0.45  # 视觉页（图表/流程/对比/KPI）占比下限


def pages_of(spec):
    return spec.get("slides") or spec.get("pages") or []


def texts_of(sp):
    """收集一页里所有“要念出来”的文字，用于字数与空话检查。"""
    out = []
    for k in ("lead", "banner", "takeaway", "subtitle"):
        if sp.get(k):
            out.append((k, str(sp[k])))
    for k in ("items", "kpi", "small"):
        for it in sp.get(k) or []:
            if not isinstance(it, dict):
                continue
            for kk in ("title", "label", "body", "text", "note", "unit", "tag", "value"):
                if it.get(kk):
                    out.append((kk, str(it[kk])))
            for b in it.get("bullets") or []:
                out.append(("bullet", str(b)))
            for b in it.get("boxes") or []:
                out.append(("body", str(b)))
            for b in it.get("carriers") or []:
                out.append(("body", str(b)))
    for row in sp.get("rows") or []:
        for c in row:
            out.append(("cell", str(c)))
    for c in sp.get("columns") or []:
        out.append(("cell", str(c)))
    return out


def has_digit(sp):
    return bool(re.search(r"[0-9０-９]", " ".join(t for _, t in texts_of(sp))))


def outline(spec):
    rows, issues = [], []
    pages = pages_of(spec)
    n = len(pages)
    for i, sp in enumerate(pages, 1):
        lay = sp.get("layout", "cards")
        ch = sp.get("chapter") or ""
        sec = sp.get("section") or ""
        tk = sp.get("takeaway") or sp.get("subtitle") or ""
        body = " ".join(t for k, t in texts_of(sp) if k in ("body", "text", "bullet", "title", "label"))
        nchar = len(re.sub(r"\s", "", body))
        rows.append({"page": i, "layout": lay, "chapter": ch, "section": sec,
                     "takeaway": tk, "chars": nchar})
        # ---- 逐页硬规则
        if lay not in (VISUAL | FRAME | {"cards", "rows", "statement"}):
            issues.append(("ERROR", i, "未知版式", lay))
        if lay in CHROME_LAYOUTS:
            if not ch:
                issues.append(("WARN", i, "缺章行", "补 chapter（如「二、顶层设计与落地实践」）"))
            if not sec:
                issues.append(("ERROR", i, "缺节行", "节行是本页论点，必须写"))
            elif len(sec) > LIMITS["section"]:
                issues.append(("WARN", i, "节行超字", f"{len(sec)}>{LIMITS['section']}：{sec[:18]}…"))
            elif len(sec) <= 8 and sec.endswith(COLUMN_NAMES):
                issues.append(("WARN", i, "节行像栏目名", f"改成论点句：{sec}"))
        lead = sp.get("lead") or ""
        if len(lead) > LIMITS["lead"]:
            issues.append(("WARN", i, "引言超字", f"{len(lead)}>{LIMITS['lead']}"))
        tkv = sp.get("takeaway") or ""
        if len(tkv) > LIMITS["takeaway"]:
            issues.append(("WARN", i, "收口超字", f"{len(tkv)}>{LIMITS['takeaway']}"))
        for k, t in texts_of(sp):
            if k == "body" and len(t) > LIMITS["body"]:
                issues.append(("WARN", i, "正文超字", f"{len(t)}>{LIMITS['body']}：{t[:16]}…"))
            if k == "bullet" and len(t) > LIMITS["bullet"]:
                issues.append(("WARN", i, "要点超字", f"{len(t)}>{LIMITS['bullet']}：{t}"))
        joined = " ".join(t for _, t in texts_of(sp))
        hit = [w for w in EMPTY_WORDS if w in joined]
        if hit:
            issues.append(("WARN", i, "空话", "、".join(hit)))
        if lay in (VISUAL | CHROME_LAYOUTS) and not has_digit(sp):
            issues.append(("WARN", i, "无数字", "这一页没有可核数字或事实"))
        if not tkv and lay in CHROME_LAYOUTS:
            issues.append(("WARN", i, "缺收口条", "用一句话写清本页成效"))
    # ---- 跨页规则
    for i in range(2, n + 1):
        if pages[i - 1].get("layout") == pages[i - 2].get("layout") and i >= 2:
            run = 2
            j = i - 2
            while j > 0 and pages[j - 1].get("layout") == pages[i - 1].get("layout"):
                run += 1
                j -= 1
            if run == MAX_RUN + 1:
                issues.append(("WARN", i, "同版式连续", f"{pages[i-1].get('layout')} 连续 {run} 页"))
    for i in range(3, n + 1):
        if pages[i - 1].get("layout") in TEXTY and pages[i - 2].get("layout") in TEXTY \
                and pages[i - 3].get("layout") in TEXTY:
            issues.append(("WARN", i, "纯文字连续", "连续 3 页 statement/rows，插一页图表"))
    frame = sum(1 for p in pages if p.get("layout") in FRAME)
    visual = sum(1 for p in pages if p.get("layout") in VISUAL)
    if n:
        if frame / n > FRAME_RATIO:
            issues.append(("WARN", 0, "框架页占比高", f"{frame}/{n}={frame/n:.0%}>{FRAME_RATIO:.0%}"))
        if visual / n < VISUAL_RATIO:
            issues.append(("WARN", 0, "视觉页不足", f"{visual}/{n}={visual/n:.0%}<{VISUAL_RATIO:.0%}"))
    # 章页数
    by_ch = {}
    for p in pages:
        c = p.get("chapter") or "-"
        by_ch[c] = by_ch.get(c, 0) + 1
    for c, k in by_ch.items():
        if c != "-" and k > 10 and k > n * 0.5:
            issues.append(("WARN", 0, "单章过长", f"{c} {k} 页（占 {k/n:.0%}），建议加小节幕封或拆章"))
    stat = {"pages": n, "frame": frame, "visual": visual,
            "chapters": {k: v for k, v in by_ch.items() if k != "-"}}
    return rows, issues, stat


def md_table(rows):
    out = ["| 页 | 版式 | 章 | 节行（论点） | 收口条 | 正文字数 |",
           "|---|---|---|---|---|---|"]
    for r in rows:
        out.append(f"| {r['page']} | {r['layout']} | {r['chapter']} | {r['section']} | {r['takeaway']} | {r['chars']} |")
    return "\n".join(out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("spec")
    ap.add_argument("--md", default=None)
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--strict", action="store_true")
    a = ap.parse_args()
    spec = json.loads(Path(a.spec).read_text(encoding="utf-8-sig"))
    rows, issues, stat = outline(spec)
    errs = [x for x in issues if x[0] == "ERROR"]
    warns = [x for x in issues if x[0] == "WARN"]
    if a.json:
        print(json.dumps({"stat": stat, "rows": rows, "issues": issues}, ensure_ascii=False, indent=1))
    else:
        print(md_table(rows))
        print()
        for lv, pg, kind, msg in issues:
            print(f"[{lv}] p{pg:>2} {kind}：{msg}")
        if not issues:
            print("✅ 页级大纲通过：节行是论点、每页有数字、配比合规。")
        print(f"\n共 {stat['pages']} 页｜框架页 {stat['frame']}｜视觉页 {stat['visual']}"
              f"｜章 {len(stat['chapters'])}｜错误 {len(errs)}｜警告 {len(warns)}")
    if a.md:
        Path(a.md).write_text(md_table(rows) + "\n", encoding="utf-8")
    raise SystemExit(1 if (errs or (a.strict and warns)) else 0)


if __name__ == "__main__":
    main()