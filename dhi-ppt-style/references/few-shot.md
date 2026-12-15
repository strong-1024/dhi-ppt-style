# Few-shot：dhi-gov-report 槽位 → ppt_create slides 映射

> 引擎原生 layout 与原件原型的对应关系＋可直接改写的 JSON 片段。色/字体由 brand-kit 锁提供，片段不重复写色。

## 槽位节奏（20 槽范本压缩到任意页数时的优先序）
cover → agenda → section(PART) → 论点节页×N（kpi / cards / process泳道 / architecture / table / image 交替）→ section → 恳请支持(cards) → closing。
≥6 页至少 4 种原型；连续等宽卡 ≤3 页；幕封间隔 4–6 页。

## 1) KPI 卡排（原件 d2p6 型）
```json
{ "layout": "kpi", "variant": "grid",
  "title": "（一）经营底盘：规模与结构双稳健（1/2）",
  "kicker": "二、集团数智化转型基础",
  "items": [
    { "label": "营业收入", "value": "120%", "delta": "同比完成率", "tone": "accent" },
    { "label": "新增订货", "value": "102%", "delta": "同比完成率", "tone": "accent" },
    { "label": "研发投入强度", "value": "6.2%", "delta": "占营收比", "tone": "neutral" },
    { "label": "数控化率", "value": "80%", "delta": "关键工序", "tone": "neutral" }
  ],
  "takeaway": "◆ 规模指标全面超序时进度，为数字化投入提供现金流底盘。",
  "source": "集团2026年10月经营快报（用户素材）" }
```
要点：value 只放数字＋单位；口径放 delta/小注；红数字由 brand secondary 自动承载。

## 2) 三栏举措卡（原件 d6p5 型）
```json
{ "layout": "cards", "variant": "pillars",
  "title": "（二）业务管理数智化落地实践（2/3）",
  "items": [
    { "title": "设计数字化", "tag": "DESIGN", "body": "三维全覆盖：结构件 **100%** 三维出图；仿真驱动减重 **8%**。" },
    { "title": "采购数字化", "tag": "PROCUREMENT", "body": "阳光采购平台上线率 **100%**；采购周期缩短 **20%**。" },
    { "title": "制造数字化", "tag": "MANUFACTURING", "body": "MES 覆盖 **6** 大车间；关键工序数控化率 **80%**。" }
  ],
  "takeaway": "变革成效：设计效率提升10%｜采购周期缩短20%｜库存资金占用降低15亿元" }
```
要点：body 内关键数字用 **bold**（引擎按强调色渲染）；tag 用英文大写小字模拟原件双语卡头。

## 3) 流程泳道（原件 d2p11 型 → gantt swimlane 近似）
```json
{ "layout": "gantt", "variant": "swimlane",
  "title": "（三）端到端流程贯通：一条主线·三大方面",
  "columns": ["已完成", "推进中", "规划"],
  "items": [
    { "title": "LTC 线索到回款", "start": 0, "span": 2, "status": "accent" },
    { "title": "IPD 集成研发", "start": 0, "span": 1, "status": "positive" },
    { "title": "ITR 问题到解决", "start": 1, "span": 2, "status": "warning" }
  ],
  "takeaway": "变革成效：流程线上化率92%｜跨部门协同工时下降35%｜合同交付周期缩短18%" }
```
要点：主价值流 status accent（蓝）、使能/风险流 warning（红）近似原件蓝/红 chevron；百分比收口进 takeaway。

## 4) 章节幕封（原件 d2p2 型）
```json
{ "layout": "section", "variant": "agenda",
  "kicker": "PART 02", "title": "集团数智化转型顶层设计及落地实践",
  "subtitle": "一条主线 · 三大方面 · 端到端贯通" }
```

## 5) 恳请支持（原件结尾型）
```json
{ "layout": "cards", "variant": "pillars",
  "title": "四、恳请支持",
  "items": [
    { "title": "壹", "body": "恳请将集团高质量数据集项目纳入省级试点，给予专项引导资金。" },
    { "title": "贰", "body": "恳请协调跨行业数据共享机制，支持离散重工语料互通。" },
    { "title": "叁", "body": "恳请支持首台套智能装备保险补偿政策扩面。" },
    { "title": "肆", "body": "恳请指导集团参与行业标准与评测基准制定。" }
  ] }
```

## 6) 封底（mandatoryClosing 自动追加；手写时同文）
```json
{ "layout": "closing", "title": "感谢聆听　敬请指导",
  "subtitle": "★ 核心价值观：成就客户、务实创新、团队合作、至诚守信　★ 使命：聚焦客户需求，提供具有国际竞争力的重工装备解决方案，为客户创造最大价值　★ 愿景：创建国际一流重工企业集团" }
```

## 欢迎封面（接待场景）
```json
{ "layout": "cover", "variant": "architectural",
  "title": "热烈欢迎", "subtitle": "工信部信息技术发展司李丽副司长一行\n莅临大连重工调研指导",
  "kicker": "2026年11月19日" }
```
＋ brand `coverMode:"inverted-accent"`、`coverBg:"#B01526"`（整副仅封面反色）。
偏差说明：原件金"热烈欢迎"＋四角白菱形为矢量手工件，引擎以红底白字近似；如需 1:1 复刻，交付后在 PowerPoint 内改标题色 #FFD966 并加旋转方块（style-spec §4.1 几何）。
