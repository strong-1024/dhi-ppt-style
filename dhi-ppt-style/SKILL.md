---
name: dhi-ppt-style
description: 大连重工（DHI）政务汇报 PPT 风格包。当用户要求"大连重工风格/重工风格/DHI 风格/政府接待汇报风格"PPT，或要求沿用大连重工数智化汇报、AI+赋能路径汇报、高质量数据集汇报等原件风格出稿时使用。含两层能力：① 视觉（重工蓝#213B92＋中国红#D61518＋微软雅黑＋DHiE 标志＋23 种原件版式的 python-pptx 直出引擎（含 7 种架构/拓扑/角色/流程图形版式））；② 内容（5 套汇报剧本、页序表、论证链、页级大纲体检）。默认走 dhi_build 快路径，25 页约 5 秒出稿并保持原件风格。
---

# 大连重工（DHI）政务汇报风格包

来源：6 份 2026 年 10—11 月真实汇报稿（智改数转 / 市长调研 / 西岗区接待 34 页 / 高质量数据集申报 /
工信部李丽 36 页 / 董事长接待 AI+）。视觉与文字规律已固化成脚本与规范，**不靠模型临场发挥**。

## 0. 先做选择：走哪条路

| 用户要什么 | 走哪条 | 为什么 |
|---|---|---|
| DHI 风格 PPTX（默认，99% 场景） | **A. 快路径 `dhi_build.py`** | 纯 python-pptx，23 种原件版式写死，速度与风格都稳 |
| 要 HTML 网页版 / 引擎的交互图表 | B. `ppt_create` + 本包 brand-kit | 只能近似，几何不 1:1，必须事后校色 |
| 改一份现成 DHI PPT | A 或 `office-pptx` | 先 `dhi_extract.py` 读大纲再重排 |

**铁律：要“像大连重工”，就别用 `ppt_create` 出稿。** 引擎的通用版式与原件几何不同，
以前“越快越不像”的根因就是绕过了 `dhi_build.py`。

## 1. 五步工作流（每次出稿都走完，不许跳）

**Step 1 定场景**：听众（政府/董事会/客户）、时长（8/20/40 分钟）、目的（进展/要资源/评审/交流）。
没说就按“政府 20 分钟、争取支持”默认。

**Step 2 选剧本**：读 `references/content-planning.md` 第二节，五选一：
S1 政务汇报 20–24 页｜S2 领导短时调研 6–8 页｜S3 项目申报 18–24 页｜S4 专题穿透 12–16 页｜S5 接待交流 12–18 页。
剧本给的是**逐页页序表**（页码→版式→这页回答什么问题→素材从哪来），照表填。

**Step 3 写 spec**：复制 `assets/spec-template.json`（S1 的 25 页可填空骨架），按页序表替换所有 `【】`。
字段字典见 `references/spec-schema.md`；先读它再写 JSON，否则会重复踩“字段名猜错”的坑。
素材是 Word/讲话稿时，按 content-planning 第四节“素材→页”的切法先切论点，再落页。

**Step 4 大纲体检**（不出稿，1 秒）：
```bash
python "<SKILL>/scripts/dhi_plan.py" spec.json          # 页序表 + 规则告警
python "<SKILL>/scripts/dhi_plan.py" spec.json --strict # 交付前：警告也算失败
```
它替你查：节行是不是论点句、每页有没有数字、字数超没超、版式连续、框架页/视觉页配比。
**ERROR 必须改；WARN 里的“无数字”几乎总是真问题。**
（自带模板有意留 5 条 WARN：4 页占位还没填数、二章 14 页偏长——正好演示填空与拆章；真实稿应清零后再 `--strict`。）

**Step 5 出稿 + 目视验收**：
```bash
python "<SKILL>/scripts/dhi_make.py" spec.json --render
```
一条命令完成：pptx → 静态体检（越界/溢出/<9pt）→ 增量渲染 → `*_sheet.png` 联系表。
看三样：① 体检 issues；② 联系表整体（同排卡片等高、表格不压收口条、页码不压内容）；
③ 抽 2 页看 `*_png/` 大图（节行是论点句、数字是红的、封底★三行完整）。
定稿前**不要逐页 read_image**，7 秒的联系表足够定位问题。

## 2. 最小可用 spec（复制即跑）

```json
{
  "title": "数智化工作汇报",
  "footer": "大连重工装备集团有限公司",
  "pages": [
    {"layout":"cover","kicker":"贯彻落实习近平总书记关于东北、辽宁振兴发展的重要讲话精神",
     "title_lines":["大连重工数智化转型","思考与实践"],"subtitle":"——以 AI+ 赋能重工装备制造全流程",
     "meta":"大连重工装备集团有限公司　2026 年 11 月"},
    {"layout":"agenda","items":[
      {"title":"企业简介","desc":"改革基因与经营底盘"},
      {"title":"顶层设计与落地实践","desc":"大脑、躯干、四肢、神经四层推进"},
      {"title":"未来谋划","desc":"2027 年布局与总体架构"},
      {"title":"恳请支持","desc":"试点、数据、首台套、标准四件事"}]},
    {"layout":"section","chapter":"一、企业简介","section":"应改革而生、因改革而兴，五年再造一个新重工","no":"01","title":"企业简介"},
    {"layout":"stack","chapter":"一、企业简介","section":"应改革而生、因改革而兴，五年再造一个新重工",
     "items":[{"icon":"org","title":"应改革而生","body":"【一句话带数字】","sub":"破机制","tone":"red"},
              {"icon":"gear","title":"因改革而兴","body":"【一句话带数字】","sub":"强能力","tone":"red"},
              {"icon":"factory","title":"今天的底盘","body":"【一句话带数字】","sub":"稳增长","tone":"red"}],
     "kpi":[{"label":"营业收入","value":"216.8","unit":"亿元"},{"label":"利润总额","value":"3.6","unit":"亿元"}],
     "takeaway":"变革成效：营收五年翻番｜智能产品占比 40%"},
    {"layout":"closing","title":"感谢聆听　敬请指导",
     "subtitle":"★核心价值观：成就客户、务实创新、团队合作、至诚守信\n★使命：聚焦客户需求，提供具有国际竞争力的重工装备解决方案\n★愿景：创建国际一流重工装备集团"}
  ]
}
```

## 3. 内容纪律（原件的共同点，不是我的偏好）

1. **一页一论断**：`section` 是论点句（≤30 字，带数字或判断），不是栏目名。“项目建设情况”不合格，
   “251 项指标、308 张报表，让决策有据可依”合格。
2. **每页一个数字**：没有数字就写事实链（时间＋主体＋动作）。全篇无数字的汇报在原件里不存在。
3. **实践页四件套**：为什么做 → 怎么做（链条/分层/泳道）→ 做到什么程度（对比数字）→ 变革成效（收口条）。
4. **收口条写成效不写标题**：`变革成效：A +10%｜B +20%｜C 降本 15 亿元`，四个分句、竖线分隔。
5. **配比**：框架页（封面/目录/幕封/封底）≤25%；kpi/compare/steps/layers/tri 等视觉页 ≥45%；
   纯文字页连续 ≤2。
6. **诉求页**：壹贰叁肆，每条＝动作＋对象＋理由；收口条把诉求换回报（“四件事落地，可复制到 12 家用户”）。
7. **术语统一**：全篇只用“数智化”，不混用数字化/智能化。
8. **禁空话**：进一步提升、有效赋能、全面加强、持续深化——`dhi_plan.py` 会点名。
9. **数字都有口径**：（合并口径）（2025 年 1—10 月）（同比）（较改造前）。
10. **封底三行**：核心价值观 / 使命 / 愿景，缺一不可（政务版）。

## 4. 视觉纪律（脚本已写死，别手动改）

- 色：重工蓝 #213B92、中国红 #D61518（卡片红条 #C8102E、节行红 #CC0000）、金 #FFD966 仅欢迎封面/封底；
  正文 #333，注释 #666。**不引入第三色系。**
- 字：微软雅黑；封面题 44pt、章行 20pt、节行 19pt、卡题 15pt、正文 11–13pt、页码 10pt、下限 9pt。
- 骨架：左 0.131in 蓝竖条＋右上 DHiE 字标＋章行（蓝）＋节行（红）＋红线 y=1.097＋页码“第 X 页 共 Y 页”。
- 内容页底色**纯白**（原件 34 页仅封面/幕封用满幅底图）；封面/封底深蓝渐变＋菱形；幕封全幅蓝带＋白梯形＋红框 PART。
- 23 种版式：cover / cover_reception / agenda / section / stack / tri / grid / kpi / cards / steps /
  compare / table / layers / rows / statement / closing +
  **arch（分层架构）/ bridge（三段桥接）/ topo（集成拓扑）/ stake（角色矩阵）/ flow（横向流程）/
  matrix（权限矩阵）/ pillars（并列支柱）**。用法见 `references/spec-schema.md` 第 1—2 节。
- 架构类页面优先用图形版式，不要再用 stack/grid 拼框：总体架构→`arch`，设计—工艺—制造→`bridge`，
  系统集成/数据流向→`topo`，多角色协同→`stake`，阶段推进→`flow`，权限/职责矩阵→`matrix`，四条主线并列→`pillars`。

## 5. 性能（为什么要一条命令）

| 动作 | 耗时 | 说明 |
|---|---|---|
| 大纲体检 | ~0.1 s | 纯文本规则 |
| 出稿 | 0.6–1.2 s（25 页） | python-pptx 直写 |
| 静态体检 | ~0.3 s | 越界/溢出/字号 |
| 渲染 25 页 | 4–13 s | 常驻 PowerPoint COM 守护进程，热态更快 |
| 只渲改动页 | 0.4 s/页 | 按 spec 每页 md5 增量 |
| 再跑同稿 | 0.6 s | PNG 缓存命中，零渲染 |

`dhi_render.py` 用 loopback TCP 守护进程（空闲 900 s 退出，`--stop` 关），冷启动只付一次。
`dhi_extract.py` 0.9 s 把任何源 pptx 逐页 dump 成大纲（自动展开 group）。

## 6. 路径 B（只有需要 HTML/引擎特性时才用）

1. `node "<SKILL>/scripts/seed.mjs"` 安装 brand-kit / taste dhi-corporate / exemplar dhi-gov-report 到工作区 `.dsh-ppt/`。
2. `ppt_create` 传 `exemplar:"dhi-gov-report"`、`taste:"dhi-corporate"`。
3. 出稿后跑 `python "<SKILL>/scripts/dhi_finish.py" deck.pptx` 校色（KPI 全红、节行红、封底★、成效条数字红）。
4. 任何再次 `ppt_edit/ppt_create` 都会重写 PPTX，须重跑校色。
5. 已知偏差要主动告诉用户：引擎版封面/幕封是简化近似，几何不等于原件；要 1:1 就用路径 A。

## 7. 资产与脚本

| 路径 | 作用 |
|---|---|
| `assets/spec-template.json` | S1 25 页可填空骨架（先复制它，别从零写） |
| `assets/brand-kit.json` / `taste-recipes.json` / `exemplars.json` | 引擎路径的品牌锁/品味/范本 |
| `assets/logo-dhie.png`、`logo-dhie-white.png`、`logo-lockup.png` | 页眉字标、封底白标、封面横排锁定 |
| `references/content-planning.md` | **内容总纲**：5 套剧本＋页序表＋论证链＋素材切法＋配比＋自检 |
| `references/spec-schema.md` | **字段字典**：23 版式逐字段、容量、自适应行为、图标名 |
| `references/style-spec.md` | 视觉几何/色板/字号实测 |
| `references/writing-style.md` | 语域、编号、句式、禁则 |
| `references/few-shot.md` | 引擎路径的槽位映射（路径 A 不需要） |
| `scripts/dhi_build.py` | 23 版式直出引擎（接受 `pages` 或 `slides`） |
| `scripts/dhi_plan.py` | 页级大纲体检（13 条规则） |
| `scripts/dhi_make.py` | 一条命令：出稿＋体检＋渲染＋联系表 |
| `scripts/dhi_render.py` | PowerPoint COM 守护进程渲染 |
| `scripts/dhi_extract.py` | 源 pptx → 大纲/spec 草稿 |
| `scripts/dhi_finish.py` | 仅路径 B：PPTX 校色后置 |

## 8. 常见错误（都真实发生过）

| 症状 | 原因 | 处方 |
|---|---|---|
| 出稿飞快但“不像 DHI” | 用了 `ppt_create` | 回路径 A，`dhi_build.py` 直出 |
| `slides: 0` 或空白 | spec 用了 `pages` 但脚本旧版/字段拼错 | 现版本两者都支持；先跑 `dhi_plan.py` 看能否读出页 |
| 卡片发灰、页面脏 | 早期版本把 lowpoly 铺满内容页 | 已改纯白；不要手动加底纹 |
| 页脚页码压住卡片 | agenda/rows 条目超界 | 现版本自适应；仍超就减条目或改 `h` |
| 整本节行一样 | 只写了顶层 `section` 默认值 | 每页写自己的 `section` |
| 表格挤爆 | 把报表整页搬上屏 | 只留 4 行 5 列，其余进附录 |
| 文字溢出报警 | KPI 值太长 | `value` ≤5 字符，单位放 `unit` |

## 9. 交付

`present` PPTX（必要时附 `*_sheet.png` 联系表）。提醒接收机安装微软雅黑。
若用户只要“看看效果”，给联系表即可，不必逐页发图。