# dhi-ppt-style — 大连重工（DHI）政务汇报 PPT 风格包

把 6 份大连重工真实政务汇报稿（2026-10/11 月：智改数转、王小强副市长调研、西岗区接待、
高质量数据集申报、工信部李丽司长董事长接待、AI+ 赋能路径）的**视觉与文字规律**固化成 DSH 插件。
不是“让模型尽量像”，而是**版式写死在代码里、页序写死在剧本里**。

## 两层能力

**视觉层（原生直出）**
`scripts/dhi_build.py` 用 python-pptx 逐形状复刻原件：重工蓝 #213B92 / 中国红 #D61518 / 微软雅黑 /
DHiE 字标 / 左蓝竖条＋章行＋节行＋红线＋“第 X 页 共 Y 页”页脚 / 16 种原件版式
（cover、cover_reception、agenda、section、stack、tri、grid、kpi、cards、steps、compare、table、
layers、rows、statement、closing）。

**内容层（汇报剧本）**
`references/content-planning.md` 给出 5 套逐页页序表：S1 政务汇报 20–24 页、S2 领导短时调研 6–8 页、
S3 项目申报 18–24 页、S4 专题穿透 12–16 页、S5 接待交流 12–18 页，含论证链、成效句式、素材切法、页数配比。
`scripts/dhi_plan.py` 按 13 条规则体检：节行是否论点句、每页有无数字、空话词、字数上限、
版式连续、框架页/视觉页配比、单章过长。

## 快速开始

```bash
# 1. 复制骨架，按页序表填空（assets/spec-template.json 是 S1 的 25 页可填空版）
python scripts/dhi_plan.py spec.json            # 大纲体检：页序表 + 规则告警
python scripts/dhi_make.py spec.json --render   # 出稿 + 静态体检 + 渲染 + 联系表（25 页约 5 s）
```

实测：出稿 0.6–1.3 s｜静态体检 0.3 s｜渲染 25 页 4–13 s（PowerPoint COM 守护进程热态，改一页只渲一页 0.4 s）｜
`dhi_extract.py` 0.9 s 把任意源 pptx 逐页 dump 成大纲（自动展开 group）。

## 目录

- `skills/dhi-ppt-style/SKILL.md`：入口与五步工作流（**默认走原生直出，不走 ppt_create**）。
- `references/content-planning.md`：内容总纲（剧本＋页序表＋论证链＋自检）。
- `references/spec-schema.md`：23 版式字段字典、容量、自适应行为、图标名。
- `references/style-spec.md`：测量级视觉规范（v1.1：内容页纯白，底纹只用于封面/幕封）。
- `references/writing-style.md`：句子层面的措辞、编号、收口规矩。
- `references/few-shot.md`：仅引擎路径需要的槽位映射。
- `assets/spec-template.json`：S1 25 页填空骨架；`spec-template.pptx` + `_sheet.png`：样例成稿与联系表。
- `assets/brand-kit.json` / `taste-recipes.json` / `exemplars.json`：引擎路径的品牌锁/品味/范本。
- `scripts/`：`dhi_build`（直出）· `dhi_plan`（体检）· `dhi_make`（一条命令）· `dhi_render`（COM 守护渲染）·
  `dhi_extract`（源稿转大纲）· `dhi_finish`（仅引擎路径的 PPTX 校色）· `seed.mjs`（引擎路径种子安装）。
- `lib/index.js` + `cordis.patch.yml`：向 DSH 注册技能。

## 与 dsh-ppt 引擎的关系

| | 原生直出（默认） | dsh-ppt 引擎（路径 B） |
|---|---|---|
| 命令 | `dhi_make.py` | `ppt_create` + `ppt_edit` |
| 风格 | 逐形状对齐原件 | 版式近似，需 `dhi_finish.py` 校色 |
| 产物 | PPTX + PNG 联系表 | PPTX + HTML 播放器 + JSON |
| 适用 | 要“像大连重工”的正式汇报 | 需要 HTML 网页版或引擎交互图表 |

需要 HTML 版才走引擎；否则一律原生直出，避免“越快越不像”。

## 安装

```
plugin_manager install_bundle  target=<本目录绝对路径或打包 tgz>
```

## 已知限制

- 原件部分页用 MiSans；本机缺该字体，统一微软雅黑保证跨机一致。
- 欢迎封面（红底金字四角菱形）为矢量手工件，`cover_reception` 已按 style-spec §4.1 复刻，个别装饰位置允许 ±0.1in。
- 幕封为全幅蓝带＋白梯形＋红框 PART 的矢量重绘，与原件照片级纹理有细微差异。
- 数字全部来自用户素材；无来源的量化须标“示意数据”，`dhi_plan.py` 会提示无数字页。

## 来源与许可

风格资产提取自用户自有汇报原件（内部资料）；插件 private / UNLICENSED，仅限用户本机使用。