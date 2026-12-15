# spec.json 字段字典（dhi_build.py 唯一入口）

`dhi_build.py` 是纯 python-pptx 直出，不经过 dsh-ppt 引擎。**只要 spec 合规，出来的就是 DHI 原件风格**；
换成 `ppt_create` 那条路，风格必然掉——所以本文件是快路径的合同。

```
python scripts/dhi_plan.py spec.json               # 先看页序表与规则告警（不出稿）
python scripts/dhi_build.py spec.json --out out.pptx   # 单文件直出
python scripts/dhi_make.py spec.json --render      # 出稿 + 体检 + 渲染 + 联系表（推荐）
```

---

## 0. 顶层结构与全局纪律

```json
{
  "title": "deck 名（仅用于文件命名与日志）",
  "footer": "大连重工装备集团",
  "chapter": "一、企业简介",
  "section": "（可选）页级默认论点",
  "pages": [ { "layout": "cover", ... }, ... ],
  "slides": "与 pages 等价；两者都给时优先 slides（兼容 dsh-ppt 引擎导出的 spec）"
}
```

| 键 | 作用 | 必须 |
|---|---|---|
| `pages[]` / `slides[]` | 页面数组，顺序即页序；第 1 页通常是 `cover` | ✅ |
| `chapter` / `section` | 页面级默认值：某页没写就继承；**建议每页自己写 section**（否则整本同一句） | 建议 |
| `footer` / `brand.footer` | 左下角 9pt 灰字，一般写单位名或密级 | 可选 |
| `title` | 仅日志/文件名 | 可选 |

**三条硬纪律**
1. `section` 必须是**论点句**（≤30 字，带数字或判断），不是栏目名。反例「项目建设情况」；正例「11600 张四级标注数据，让模型看得懂钢板瑕斑」。
2. 每页正文区上界 `Y_TOP=1.28in`、下界 6.16in（有收口条）/ 6.86in（无收口条）；正文宽度 `X0=0.361 → 12.667in`。超界即翻页错位。
3. 字号下限 9pt；正文 11–13pt；卡标题 15pt；节行 19pt；章行 20pt；封面大标题 44pt。

---

## 1. 版式总表（23 个键，含别名）

| layout | 用途 | 容量 | 读音 |
|---|---|---|---|
| `cover` | 汇报封面（深蓝渐变＋菱形＋红条＋横排锁定标志） | — | 政务/集团汇报首选 |
| `cover_reception` | 接待封面（红渐变＋金线＋「热烈欢迎」64pt 金） | — | 领导来访、兄弟单位交流 |
| `agenda` | 目录（左「汇报目录」40pt＋红竖线＋4 张浅卡） | 4 项 | 章数 4 时最稳 |
| `section` | 幕封（全幅蓝带＋白梯形＋红框＋PART 编号） | — | 每章 1 页 |
| `stack` | 左竖列论述＋右 KPI 簇（论述页主力） | 5 项 + 4 KPI + 1 note | 顶层设计、路线图 |
| `tri` | 3 竖条/横条＋可选底部宽带 | 3 项 | 三大内涵、三阶段 |
| `grid` | 等高卡阵（cols=2/3/4） | 建议 ≤6 | 场景簇、能力簇 |
| `kpi` | 大数字页（34pt 红数字） | 5 个 | 经营数据、成效 |
| `cards` | 圆角卡（带 tag 角标，可带 bullets） | 4 个 | 解决方案、支撑体系 |
| `steps` | 顺序步骤（红箭头连接，红 30pt 序号） | 5 步 | 流程、演进、工序链 |
| `process` | 同 `steps`（别名） | 5 步 | — |
| `compare` | 左右对照（过去/现在、改造前/后） | 2 栏 | 变革前后、对标 |
| `table` | 表格（蓝底表头＋隔行浅灰） | 行数不限，行高 ≤0.78in | 指标表、清单 |
| `layers` | 分层架构（左 2.30in 蓝标签＋右层内盒） | ≤5 层 | 平台架构、总体架构 |
| `architecture` | 同 `layers`（别名） | ≤5 层 | — |
| `rows` | 通栏条（红/蓝/灰/实心），label 左、正文中、note 右 | ≤6 条 | 恳请支持、要点罗列 |
| `statement` | 大字断言（40pt 蓝标题＋15pt 副文） | — | 转折、金句、章节过渡 |
| `arch` | 分层架构（顶部愿景带＋左标签列＋右能力块＋底部结论带） | ≤5 层，每层 ≤5 块 | 总体架构、战略框架、四层推进 |
| `bridge` | 三段桥接（左白卡→中间渐变枢纽→右白卡，红色箭头） | 3 段 | 设计—工艺—制造、输入—转化—输出 |
| `topo` | 集成拓扑（中心枢纽＋左右系统节点＋带箭头连线） | 1 枢纽＋≤6 节点 | 系统集成、数据流向、平台定位 |
| `stake` | 角色矩阵（圆形徽章＋角色＋标签＋职责，3×2） | ≤6 角色 | 六类用户、干系人协同 |
| `flow` | 横向流程（楔形/箭头步骤＋说明卡＋交付物条） | 3–6 步 | 工序链、阶段推进、闭环流程 |
| `matrix` | 权限矩阵（蓝表头＋行标签＋●/○/× 三态） | 行数不限，≤6 列 | 权限维度、职责分工、功能对照 |
| `pillars` | 并列支柱（顶条＋圆徽章＋标题＋说明＋底部标签＋蓝色基座） | 3–5 根 | 四条主线、四项原则、总结页 |
| `closing` | 封底（「感谢聆听　敬请指导」46pt 金＋★分段） | — | 必收尾 |

> 未知 layout 会 `SystemExit` 并列出全部可用名——先查本表。

---

## 2. 逐版式字段

### cover
```json
{"layout":"cover","kicker":"贯彻落实习近平总书记关于东北、辽宁振兴发展的重要讲话精神",
 "title_lines":["大连重工数智化转型","思考与实践"], "subtitle":"——以 AI+ 赋能重工装备制造全流程",
 "meta":"大连重工装备集团有限公司　2026 年 11 月"}
```
`kicker` 14pt 金（顶部寄语行）｜`title_lines[]` 或 `title`（`\n` 分行）44pt 白粗｜`subtitle` 26pt 浅金｜`meta` 19pt 浅金。`title_lines` 每行 ≤12 字，2 行最佳。

### cover_reception
```json
{"layout":"cover_reception","welcome":"热烈欢迎","title_lines":["各位领导莅临大连重工","调研指导"],
 "meta":"大连重工装备集团有限公司　2026 年 11 月"}
```
`welcome` 64pt 金（固定文案，可改「诚挚欢迎」）。

### agenda
```json
{"layout":"agenda","items":[
 {"title":"企业简介","desc":"百年重工的改革基因与经营底盘"},
 {"title":"顶层设计与落地实践","desc":"大脑、躯干、四肢、神经四层推进"},
 {"title":"未来谋划","desc":"2027 年项目布局与总体架构"},
 {"title":"恳请支持","desc":"试点、数据、首台套、标准四件事"}]}
```
`items` ≤4；`title` 20pt 蓝粗，`desc` 12pt 灰。**desc 必须是判断句，不是关键词堆**。

### section
```json
{"layout":"section","no":"01","title":"企业简介"}
```
`no` 两位数（"01"…"05"），`title` ≤12 字，36pt 蓝。

### stack（论述页主力）
```json
{"layout":"stack",
 "items":[
  {"icon":"target","title":"战略牵引","body":"2024 年首个五年规划明确「数字重工」目标，五年投资 200 亿元。","sub":"规划先行","tone":"red","h":1.16},
  {"icon":"layers","title":"架构落地","body":"5 个业务领域架构蓝图起步，2025—26 年扩至 10 个领域、290 项能力。","sub":"蓝图到能力","tone":"red","h":1.16},
  {"icon":"people","title":"组织保障","body":"成立数智化转型委员会，41 个 L3 能力逐项挂账到人。","sub":"一号工程","tone":"red","h":1.16}],
 "kpi":[{"label":"五年投资","value":"200","unit":"亿元"},{"label":"业务能力","value":"290","unit":"项"}],
 "note":{"icon":"check","title":"对标结论","body":"管理成熟度约 1.5 分，仍处「流程已通、数据未通」阶段。"},
 "takeaway":"变革成效：大客户订货同比增长 10%｜产品研制效率提升 20%｜集采降本 15 亿元",
 "source":"数据来源：集团数智化转型委员会 2026 年 10 月统计"}
```
- `items` ≤5，`h` 缺省按文长自适应；`sub` 是 11.5pt 红粗小标（可省）。
- `kpi` ≤4，右侧 2×2；`value` 用字符串便于带小数与符号。
- `note` 只在 items≤3 时用，否则挤压。
- `takeaway` 13pt 蓝粗 0.50in 浅蓝条，**必带一个数字**。

### tri
```json
{"layout":"tri","banner":"三大内涵：让重工装备具备大脑、躯干、四肢与神经",
 "items":[
  {"icon":"brain","title":"业务管理（大脑）","body":"端到端流程贯通 9 大领域。","carrier_label":"承载平台","carriers":["ERP","MES","数据中台"],"tone":"red","corner":"01"},
  {"icon":"factory","title":"生产制造（躯干）","body":"42 亿元五大技改重塑产线。","carriers":["智能产线","AGV","视觉检测"],"corner":"02"},
  {"icon":"robot","title":"产品与服务（四肢）","body":"124 亿元智能产品收入。","carriers":["智能焦炉机械","智能卸船机"],"corner":"03"}],
 "wide":{"icon":"ai","title":"人工智能（神经）","body":"156 个场景、16 个灯塔场景，35P 算力支撑。"},
 "small":[{"label":"场景总数","value":"156","unit":"个"},{"label":"灯塔场景","value":"16","unit":"个"},{"label":"算力","value":"35","unit":"P"}],
 "takeaway":"三大内涵＋一条神经：装备会思考、产线会自省、产品会服务"}
```
`items` 固定 3；`wide` 可省；`small` ≤3（需与 `small_w[]` 配宽，或用默认均分）。

### grid
```json
{"layout":"grid","cols":3,"gap":0.25,"y":2.28,
 "lead":"围绕「看得见、算得准、控得住」筛选 20 个灯塔场景",
 "items":[{"icon":"data","title":"视觉质检","body":"钢板瑕斑识别准确率 95%。","tone":"blue"},
          {"icon":"route","title":"智能排产","body":"套料 30 分钟压到分钟级。","tone":"red"}],
 "takeaway":"先做能被验证的场景，再做能复制的能力"}
```
`cols` 2/3/4；卡片高度自适应，但**同一页 body 字数要拉平**（差 1 行就会参差）。`bullets[]` 可替代 body。

### kpi
```json
{"layout":"kpi","lead":"2025 年主要经营指标（合并口径）",
 "items":[{"label":"营业收入","value":"216.8","unit":"亿元"},{"label":"利润总额","value":"3.6","unit":"亿元", "note":"同比 +12.4%"},
          {"label":"订货额","value":"34.6","unit":"亿元"}],
 "takeaway":"营收五年翻番，智能产品收入占比由 18% 提升到 40%"}
```
`items` ≤5；`value` ≤5 个字符最稳（34pt）。

### cards
```json
{"layout":"cards","lead":"四条支撑体系保证「建得成、用得起、管得住」",
 "items":[{"icon":"shield","title":"组织机制","tag":"保障","body":"一把手工程，双周调度。","bullets":["委员会月例会","41 个 L3 挂账"]},
          {"icon":"server","title":"算力底座","tag":"底座","body":"35P 智算＋国产化 95%。"}],
 "takeaway":"机制先行，算力后置，场景验证"}
```
`items` ≤4；`bullets` ≤3 条，每条 ≤18 字。

### steps
```json
{"layout":"steps","lead":"下料工序是全流程数字化的第一仗",
 "items":[{"tag":"01","title":"钢板入库","body":"扫码建档，一板一码。"},
          {"tag":"02","title":"工艺转化","body":"三维模型自动出工艺。"}],
 "takeaway":"八道工序贯通后，人均效率从 391 吨提升到 833 吨"}
```
`items` ≤5；`tag` 缺省自动两位序号；`title` 交替蓝/红。

### compare
```json
{"layout":"compare","lead":"同样的活，过去 32 人，现在 8 人",
 "items":[{"title":"改造前","lead":"人海战术","bullets":["32 人/班","手工火焰坡口","±7° 精度"]},
          {"title":"改造后","lead":"机器换人","bullets":["8 人/班","机器人全封闭坡口","±1.5° 精度"]}],
 "takeaway":"单工序减员 75%，精度提升 4 倍"}
```
`items` 固定 2；`bullets` ≤5。

### table
```json
{"layout":"table","columns":["指标","2021 年","2025 年","变化"],
 "rows":[["营业收入（亿元）","108.5","216.8","+100%"],["智能产品占比","18%","40%","+22pt"]],
 "col_w":[3.6,2.4,2.4,2.2],
 "takeaway":"五年再造一个新重工"}
```
`col_w` 单位 inch，总宽 ≤12.6；单元格 ≤28 字；行高上限 0.78in，超了改 `compare` 或拆页。

### layers
```json
{"layout":"layers","lead":"「1+3+100+X」总体架构",
 "items":[{"title":"智能应用层","boxes":["灯塔场景 20 个","智能体 12 个","行业用户 12 家"]},
          {"title":"模型层","boxes":["垂域大模型","4 类高质量数据集","小模型 4 个"]},
          {"title":"数据层（DaaS）","boxes":["数据中台","指标 251 项","外部数据 12 类"]},
          {"title":"设施层（IaaS）","boxes":["35P 智算","国产化 95%","边缘节点"]}],
 "takeaway":"一层一责：应用见效、模型可训、数据可用、算力可控"}
```
`items` ≤5；`boxes` ≤3，每盒 ≤12 字。

### rows
```json
{"layout":"rows","lead":"恳请支持四件事",
 "items":[{"label":"壹","tone":"red","text":"将大连重工列入国家「人工智能+制造」试点，给予专项资金支持。"},
          {"label":"贰","tone":"blue","text":"推动行业数据共享，开放船舶、风电、冶金三类外部数据接口。","note":"2027 年前"},
          {"label":"叁","tone":"grey","text":"将智能焦炉机械、智能卸船机纳入首台（套）保险补偿目录。"}],
 "takeaway":"四件事落地，2027 年可复制到 12 家行业用户"}
```
`items` ≤6；`tone` ∈ red/blue/grey/solid/none；`h` 默认 0.39，长文给 0.6。

### statement
```json
{"layout":"statement","kicker":"从「机器换人」到「数据换脑」","title":"数智化不是 IT 项目，是一把手工程","subtitle":"——组织、流程、数据三件事缺一不可"}
```
用于章节转折、金句页，一页只放一句。

### arch / bridge / topo / stake / flow / matrix / pillars（图形版式，v1.2 新增）
```json
{"layout":"arch","lead":"「1+3+100+X」总体架构",
 "crest":{"text":"数智重工 2030","sub":"以 AI+ 重塑重工装备制造全流程"},
 "bands":[{"label":"智能装备","sub":"产品层","tone":"blue","items":[{"title":"智能焦炉机械","body":"无人操作、智能炼焦","key":"40%"},{"title":"智能卸船机","body":"远程操控、自动抓取","key":"25%"}]},
          {"label":"制造运营","sub":"执行层","tone":"red","items":[{"title":"智能工厂","body":"MOM＋APS＋WMS 一体化","key":"6 个"},{"title":"质量追溯","body":"一物一码、全流程追溯","key":"100%"}]}],
 "base":"三层架构、一个数据底座，2027 年覆盖 10 个业务领域",
 "takeaway":"变革成效：5 层架构落地，订单交付周期缩短 20%"}

{"layout":"bridge","items":[
  {"icon":"doc","title":"设计阶段（CAD）","body":"绘制产品图纸，确定结构与技术要求。","carrier_label":"输入","carriers":["产品图纸","结构","技术要求"],"corner":"01"},
  {"icon":"route","title":"CAPP：核心桥梁","body":"连接设计意图与制造现实，制定工艺规划。","carrier_label":"转化","carriers":["工艺路线","工序","检验项"],"corner":"02"},
  {"icon":"factory","title":"加工制造阶段","body":"把图纸转化为物理实体产品。","carrier_label":"输出","carriers":["车床","铣床","钻孔"],"corner":"03"}],
 "wide":{"icon":"brain","title":"关键价值","body":"工艺规划决定产品如何被制造。"},
 "takeaway":"变革成效：1 个桥梁连接 2 端"}

{"layout":"topo","lead":"PLM 接上游、ERP 与 MOM 接下游",
 "hub":{"title":"CAPP 工艺平台","sub":"工艺路线·工序·工艺 BOM"},
 "nodes":[{"icon":"cloud","title":"PLM 系统","note":"物料信息 / 设计 BOM 下发","side":"l","dir":"in"},
          {"icon":"server","title":"ERP 系统","note":"采购库存 / 生产计划","side":"r"},
          {"icon":"factory","title":"MOM 系统","note":"车间调度 / 检验清单","side":"r"}],
 "legend":"实线箭头＝接口调用与数据流向；PLM 上传、ERP/MOM 下发"}

{"layout":"stake","lead":"6 类角色各取所需、同源查看","items":[
  {"icon":"doc","title":"设计","tag":"内部","body":"产品设计、图纸导入。","points":["图纸导入 / 结构变更"]},
  {"icon":"route","title":"工艺","tag":"核心","body":"制定工艺路线和工序。","points":["路线编制 / 工序维护"],"tone":"red"}]}

{"layout":"flow","lead":"3 类集成场景","items":[
  {"title":"待办集成","body":"CAPP 审批任务推送到 OA 待办。","bullets":["CAPP 发起 → OA 待办"]},
  {"title":"待办转已办","body":"OA 处理完成后状态回写 CAPP。","bullets":["OA 审批 → 状态回写"]},
  {"title":"不合格品闭环","body":"不合格品处理流程集成到 OA。","bullets":["CAPP 发起 → OA 闭环"]}],
 "foot":"关键交付物：待办推送 → 状态回写 → 不合格品闭环"}

{"layout":"matrix","columns":["维度","事业部","科室","角色","用户"],"rows":[
  {"label":"数据范围","cells":["本事业部","本科室","按角色","个人"]},
  {"label":"操作权限","cells":["●","●","○","○"]}]}

{"layout":"pillars","items":[
  {"icon":"org","title":"事业部维度","body":"跨部门数据隔离。","points":["配置粒度：事业部"],"sub":"跨部门数据隔离","tone":"red"},
  {"icon":"team","title":"科室维度","body":"业务单元权限划分。","points":["配置粒度：科室"],"sub":"业务单元权限划分","tone":"red"}]}
```
要点：`arch.bands[].items[].key` 是右侧红色关键值；`topo.nodes[].dir="in"` 表示上游→枢纽（默认枢纽→下游）；
`stake.items[].tag` 显示右上角标签；`flow.foot` 显示交付物横条；`pillars.items[].sub` 显示底部浅红标签；
`matrix` 的 `●/√` 为蓝、`○/—` 为灰、`×` 为红，符号自动放大到 15pt。7 个版式的 `takeaway` 均走统一收口条。

### closing
```json
{"layout":"closing","title":"感谢聆听　敬请指导",
 "subtitle":"★核心价值观：成就客户、务实创新、团队合作、至诚守信\n★使命：聚焦客户需求，提供具有国际竞争力的重工装备解决方案\n★愿景：创建国际一流重工装备集团"}
```
`★` 分段，每段「标签：值」自动拆成白粗标签＋金粗值。

---

## 3. 常用段落写法（`stack.note`/`cards.body` 里的富文本不开放，但 `rows.text` 支持 `\n`）

正文一律短句＋数字；**禁用**：「进一步提升」「有效赋能」「全面加强」这类无主语空话。
量化必须带口径：`（合并口径）`、`（2025 年 1—10 月）`、`同比/环比`、`较改造前`。

## 4. 图标名（`dhi_icons.py`，47 键，未知自动降级为 grid）

`target/pie` `check/clipboard` `eco/network` `doc/doc_list` `gear/gears` `cloud` `data/database`
`team/people` `org` `ai/robot` `book` `shield` `flow/refresh` `factory` `edu/education` `tag`
`case/briefcase` `brain` `srv/server` `hand/handshake` `route` `grid` `layers` `pg/people_gear` `list`

选图标的规矩：一个 deck 里同一语义只用一个图标；`brain`=管理与决策、`factory`=制造现场、
`robot`=AI/智能体、`layers`=架构/分层、`shield`=安全/保障、`route`=流程/路径、`data`=数据、`cloud`=云与算力。

## 5. 版式的自适应行为（不用手调坐标）

| 版式 | 自动行为 | 你要做的 |
|---|---|---|
| `agenda` | 2–4 项按可用高度均分，整体垂直居中，不会压页码 | 只写 title/desc |
| `kpi` | 卡片高度 2.30in（有 note 则 2.85in），整排垂直居中 | value ≤5 字符，别塞长句 |
| `rows` | 行数 <6 时先摊行距（上限 0.42）再摊行高（上限 0.72），整体居中 | 4 条最稳；长文给 `h` |
| `table` | 行高上限 0.78in，超长自动缩排 | 单元格 ≤28 字 |
| `stack` | 左侧条目按 `h` 或文长自适应，最多 5 条 | 条目 body 字数拉平 |
| `grid` | 卡片等高，列数 `cols` 决定宽度 | 同排 body 字数拉平，差 1 行就参差 |
| `arch` | 层高按可用空间均分，能力块横向均分 | 每层 ≤5 块，块内标题 ≤8 字 |
| `topo` | 节点在左右两侧按数量均布，枢纽垂直居中 | 3–6 节点最稳，长备注会压 8.5pt |
| `stake` | 3×2 等高卡，正文与要点顶部对齐 | 每卡 1 句 body＋≤2 条 points |
| `flow` | 楔形箭头等宽铺满，卡片高度随页高自适应 | 3–5 步；每步 body ≤40 字＋≤2 条 bullets |
| `pillars` | 柱宽按数量均分，底部标签贴底 | 3–5 根，每根 1 句＋≤2 条 points |
| 内容页底色 | **纯白**（原件 34 页里仅封面/幕封用满幅底图） | 别再加纹理 |

## 6. 页级大纲体检（先跑它，再出稿）

```
python scripts/dhi_plan.py spec.json            # 打印页序表 + 规则告警
python scripts/dhi_plan.py spec.json --md plan.md
python scripts/dhi_plan.py spec.json --strict   # 交付前：警告也算失败
```

它查 13 条：未知版式、缺章/节行、节行超 30 字、节行像栏目名、引言超 45 字、正文超 80 字、
要点超 18 字、收口超 60 字、空话词、**整页无数字**、缺收口条、同版式连续 >2 页、纯文字连续 3 页、
框架页占比 >25%、视觉页占比 <45%、单章 >10 页且占一半以上。

`ERROR` 必须改；`WARN` 逐条判断——**“无数字”几乎总是真问题**（模板里的【】占位也会被点出来，属正常）。

## 7. 出稿后必做

```
python scripts/dhi_make.py spec.json --render
```
看三样：① 静态体检有没有「越界/溢出/<9pt」；② `*_sheet.png` 联系表版式是否整齐（同排卡片等高、
表格不压收口条）；③ 抽 2 页看 `*_png/` 大图，确认节行是论点句、数字是红的。