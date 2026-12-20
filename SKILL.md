---
name: lab-report
description: 课程作业模式：用户只发「作业」「写作业」「作业模式」即触发，先问类型（实验报告/课程设计/论文）、联网搜索、交付形式，再收材料并跑完整流水线。也用于用户直接给出实验指导书、实验数据照片、记录本表格、学院封面模板，或说「写实验报告 / 出报告 PDF / 把几个实验合成一份 / 数据处理并画图 / 排版成学院格式 / 出手写版 / 帮我写课程设计 / 写篇论文」；以及单纯的数据拟合、灵敏度/线性度/不确定度计算与报告排版自检。
agent_created: true
---

# 课程作业流水线（实验报告 / 课程设计 / 论文）

把「指导书 + 原始数据 + 封面模板」变成一份能直接交的报告：
先拆指导书定骨架，再算数据，再写分析，最后排版并自检。**顺序不能乱**，
跳步的代价是返工。

## 入口：关键词「作业」

用户消息只是「作业」，或「写作业」「作业模式」「帮我写个作业」时，**立刻进入作业模式**：

- 不要先索要材料，不要先解释技能，也不要直接开写；
- 按下面三步逐条问，**每步只问一件事，答完再进下一步**，用选项卡而不是长段落；
- 三步答完才说：「材料发我吧：指导书、实验数据/记录照片、封面模板。」

| 步 | 问什么 | 选项 | 兜底 |
|---|---|---|---|
| 1 | 这次写哪种 | 实验报告 / 课程设计 / 论文 | 有指导书时默认实验报告 |
| 2 | 要不要联网搜索 | 开 / 关 | 默认关；只查规范与公式出处，**不影响数据** |
| 3 | 怎么交付 | PDF / DOCX / 手写体 PDF（可多选） | 默认 PDF |

规则：

1. 用户一次说全（「实验报告，要联网，PDF 加手写」）就跳过对应问题，**不要复述重问**。
2. 用户发「作业」的同时贴了材料：材料先收下待用，**仍然按顺序问**——问的是选择，不是材料。
3. 答完第三步，给一句「收到，材料发我吧」，然后等材料；此时不要追问封面信息，
   等材料分类后一并问（≤3 条）。
4. 关键词之外的普通请求（「帮我写个实验报告，指导书在下面」）可直接跳过提问进流水线。

## 跨 agent 宿主（Windows）

普通用户直接从 GitHub Releases 下载 `lab-report-setup.exe` 双击即可（内置全部 skill 文件、
离线、图形向导，选宿主 → 装文件 → 查环境）。命令行走 `install.ps1`：

本 skill 不依赖 WorkBuddy 前端或私有接口，WorkBuddy / Codex / dsh / 任何扫描
`.agents/skills` 的 agent 都能用。装到对应目录即可（只复制文件，不装依赖）：

```powershell
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target workbuddy   # %USERPROFILE%\.workbuddy\skills\lab-report
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target codex       # %USERPROFILE%\.codex\skills\lab-report
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target dsh         # %USERPROFILE%\.dsh\skills\lab-report（项目级加 -ProjectDir）
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target agents      # %USERPROFILE%\.agents\skills\lab-report
```

- **调用目录约定**：本文所有 `python scripts\...` 命令都相对**本 SKILL.md 所在目录**执行；
  宿主不自动切 cwd 时，先 `Set-Location "<技能目录>"` 或用脚本绝对路径。
- **字体**：每个宿主副本放 `<技能目录>\engine\字体`，或设一次 `ZG_FONT_DIR` 共用。
- 查宿主目录/缺什么：`python scripts/doctor.py --host dsh`（可选 `--project-dir`）。
- 宿主差异与排障见 `references/host-adapters.md`。

## 何时使用

- 写/改课程实验报告，尤其物理、电子、自控、传感器、电路类
- 多个实验要合并成一个 PDF，带封面和目录
- 要把手写数据照片、记录本表格变成规范数据表和拟合图
- 要算灵敏度、线性度、回差、不确定度、超调量这类指标
- 要把 Markdown 正文排成学院格式的 docx / PDF（含页码、目录、图注表注）

课程设计、论文走内置骨架（`--mode course-design|paper`）；没有实测数据时只写方法与结构，
结果部分必须注明「无实测数据」，不编数字。

## 五阶段

| 阶段 | 做什么 | 详细 |
|---|---|---|
| 0 定档 | 关键词「作业」触发后，三问（类型/联网/交付）再收料 | 本文「入口」+ `references/agent-panel.md` |
| 0.5 接料 | 材料一股脑丢进来，自动分类；缺关键项才问（≤3 条） | `references/agent-panel.md` |
| 1 拆指导书 | 抽六项要求，逐条落到报告的某一节；没指导书走内置骨架 | `references/workflow.md` |
| 2 算数据 | 照片/CSV → 校验过的表块与曲线块，先算后写 | `datasheet.py` + `references/data-analysis.md` |
| 3 写正文 | 六段式骨架 + DSL 标签插图表 | `references/structure.md` + `dsl.md` |
| 4 排版 | md → docx → PDF（封面/目录/分节页码） | `references/format-spec.md` |
| 5 自检 | 跑 audit，PASS 且 P0 闸门 OPEN 才交 | `scripts/audit.py` |

## 三种作业模式

| 模式 | 有指导书 | 骨架来源 | 说明 |
|---|---|---|---|
| 实验报告 | 通常有 | `outline.py` 拆指导书 | 多实验合并、原始数据附表 |
| 课程设计 | 有时有（任务书） | `--mode course-design` | 需求/总体/详细/实现/测试 |
| 论文 | 无 | `--mode paper` | 引言/相关工作/方法/实验/讨论/结论 |

## 命令

```bash
# 0) 先自检：缺包/缺字体/没装 Word 会直接说清楚，不会自己去装
python scripts/doctor.py

# 1) 一条命令：材料目录 → 自动分类 → 写作骨架 → 接数据算指标 →（写完正文）→ 成品包
python scripts/pipeline.py --materials 材料目录 --out 作业包 --cover cover.json
python scripts/pipeline.py --materials 材料目录 --out 作业包 --body 正文.md \
        --cover cover.json --template 老师的模板.docx --render

# 没有指导书（论文 / 课程设计）
python scripts/pipeline.py --out 论文包 --mode paper --title 题目 --body 正文.md

# 只想先看骨架、不接数据
python scripts/pipeline.py --materials 材料目录 --out 作业包 --no-data

# 2) 只看材料判定与要问的问题
python scripts/intake.py --materials 材料目录 --out 作业包

# 3) 拆指导书：实验清单、每节要回答什么、要插什么图
python scripts/outline.py 指导书.docx --out 作业包
python scripts/outline.py --mode course-design --out 课设包   # 无指导书

# 4) 数据接入：CSV/Excel 直读，手写照片走识图（默认两遍逐格交叉核对），统一校验 + 拟合
python scripts/datasheet.py --dir 数据 --out 作业包 --chart
python scripts/datasheet.py --images 记录/*.jpg --out 作业包 --tag 1-1 --ocr --chart
python scripts/datasheet.py --images 记录/*.jpg --out 作业包 --tag 1-1 --ocr --ocr-passes 2

# 4a) 用户没有数据、明确同意拟合时（生成的表带【拟合数据｜非实测】，图例「拟合数据」，P15 会查）
python scripts/datasheet.py --simulate "0.2*x+0.5" --x-values 0:30:10 \
        --x-label 位移/mm --y-label 电压/mV --out 作业包 --tag 2-1 --chart

# 4b) OCR 两遍读数不一致：把 issues 里的“第 N 行第 M 列=…/另读…”回显给用户，
#     用户对照照片确认后改值重算（行/列从 1 数、不含表头；数据/<编号>.review.png 是复核图）
python scripts/datasheet.py --confirm 作业包/数据/1-1.json --set 3,2=2.06

# 5) 数据处理：拟合/灵敏度/线性度/回差/不确定度
python scripts/analyze.py data.csv --x 0 --y 1 --unit-x mm --unit-y mV

# 6) 写作体检：草稿 vs 语料基线（句长/段长/章节/图表密度/AI 味密度）
python scripts/style_check.py 正文.md

# 7) 插图预处理：裁白边 + 按目标 dpi 整数倍放大 + 统一 PNG（别自己写 PIL 脚本）
python scripts/image_prep.py 图片目录 --out _work/img --dpi 300 --width-cm 14.5

# 8) 排版：正文 md → docx → 打印稿 PDF（--handwrite 另外出手写体）
#    [FORMULA] 默认写原生 Word 公式 OMML（可编辑、字号随正文）；超出子集的复杂结构自动回退图片
python scripts/build.py 正文.md --cover cover.json --handwrite
python scripts/build.py 正文.md --cover cover.json --template 老师的模板.docx

# 9) 自检：P0 硬闸门 + 页码/目录/图注/编号/字号/纸张/dpi + 图文对账
python scripts/audit.py 交付/报告.pdf --markdown 正文.md
python scripts/audit.py 交付/报告.pdf --render      # 逐页出图复核

# 10) 样式外置：解析老师模板 / 把格式套到已有 docx 上
python scripts/template_contract.py 老师的模板.docx --write style.json
python scripts/apply_style.py 报告.docx --style style.json

# 10.5) 已有 docx 一键重导：重套模板 → 更新目录域 → 重导 PDF →（可选）重跑自检
#       在 Word 里手改过正文/封面/表格、不想重跑整条 pipeline 时用；备份进 _work/备份
python scripts/reexport.py 作业包/交付/报告.docx --template 老师的模板.docx
python scripts/reexport.py 作业包/交付/报告.docx --style style.json --markdown 正文.md --render

# 11) 老格式与模型文件：.doc 转文本、.slx 抽传递函数
python scripts/office.py 指导书.doc --out 作业包
python scripts/slx.py 模型目录 --out 作业包 --text

# 12) 联网核规范（可选；不装依赖就直说，不自动安装）
python scripts/web_search.py "GB/T 7713.2 图题 表题 位置" --max 5

# 13) 语料基线（改判据时才需要跑，一年一次足够）
python scripts/collect_corpus.py --resume --target 660 --minutes 11
python scripts/learn_corpus.py

# 14) 出包前自检：改完代码先跑这两个，都过再谈交付
python tests/selftest.py
python scripts/validate_skill.py
```

封面：`python scripts/build.py --init-cover cover.json` 生成模板再填。
正文语法见 `references/dsl.md`（表格/图表/公式/插图/分页/目录六类标签）。
语料基线见 `corpus/style_profile.md`，人读版判据见 `references/style-baseline.md`。

**典型分工**：agent 只做两件机器做不了的事——按 `骨架.md` 写正文、把照片里的数据录成表。
其余（认材料、拆指导书、算指标、排版、套模板、自检、打包）都交给脚本。
对话怎么开、缺料怎么问，见 `references/agent-panel.md`。

## 硬规矩（违反就会扣分或返工）

1. **数据只能来自用户给的实测记录。** 不编数字，不删异常点，不隐瞒偏差；
   用户给的照片是权威，逐格录入后用脚本算。
2. **指导书问什么答什么。** 按「实验报告」小节逐条对应，多写＝跑题。
3. **每个结论都要带数字。** 禁止「符合理论」「效果良好」「人为误差」这类空话。
4. **图题在图下方，表题在表上方，都居中五号；坐标轴写「量/单位」。**
5. **实验标题独占新页**，目录只到二级，目录页码必须与正文一致。
6. **交付前必须 audit PASS，且 P0 闸门为 OPEN。** `toc_entries` 为 0（目录没更新）、
   文本层几乎为空（扫描件）、有残留标记，任一条都算硬闸门没过，不能交。
7. **推断出来的东西要在交付说明里点明**（比如某实验没有素材所以没写、
   封面哪几项空白待填），不要让用户以为是他给的。

### 红线（这几件事一律不许做）

8. **不许自己装环境。** 不 `pip install`、不建 venv、不下字体、不改 PATH。
   缺什么先跑 `python scripts/doctor.py`，把它给的命令**原样交给用户**，等用户点头。
   智能体擅自装包会把机器搞乱，还会掩盖打包缺陷——该补的依赖由开发侧补进
   `requirements.txt`，不是靠现场装。
9. **不许自己造轮子。** 遇到 .doc 读不了、.slx 参数读不出、图 dpi 不够、PDF 被占用……
   先看 `scripts/` 里有没有现成的（`office.py` / `slx.py` / `image_prep.py` /
   `build.py`）。确实缺能力就**停下来报告缺什么**，不要现场写一次性脚本糊过去。
10. **临时文件只进 `_work/`。** 中间产物、调试稿、截图、`dbg.pdf`、`test_hw.pdf`
   一律写 `_work/`（或 `_work/<子目录>/`）；`交付/` 只放要交的成品。
11. **缺材料就停下来问。** 缺指导书、缺某个实验的数据、缺封面信息、照片看不清，
    都要向用户要，**不许编数据、不许留空交付、不许假装做了实验**。
    一次最多问 3 条，每条都要能一句话回答。
12. **封面信息必须问到。** 学院/课程/实验名称/姓名/学号/班级/指导教师/日期，
    缺的当场问；用户可以选「留空打印后手填」，但**不能默认留空**。
13. **指导书有几个实验就写几个。** 用户只给了一部分素材时，先问「其余几个要不要写、
    素材从哪来」，不要悄悄少写一个实验还自称完成。
14. **交付说明要标证据等级。** 每条内容注明是 `provided`（用户给的原文/数据）、
    `executed`（本次脚本实跑出来的）、`static`（从文件里静态解析的）、
    `expected`（理论预期/推算）、还是 `missing`（没素材，未写）。
    没实跑的步骤写「未执行」并给下一条可复现命令，不要写成已完成。

## 环境

- Python 3.10+，依赖见 `requirements.txt`；跑 `python scripts/doctor.py` 会逐项列出
  缺什么、怎么装（**只输出命令，不自己装**）
- 导 PDF 与更新目录依赖 Windows + Word（或 WPS / LibreOffice 兜底）
- 手写体 PDF 需要中文字写体 + 拉丁手写体：放 `engine/字体/`，或设 `ZG_FONT_DIR` 指过去。
  **字体不随仓库分发**（23 MB 且有授权问题），doctor 会提示缺哪个文件
- 引擎默认用本技能自带的 `engine/`；要复用原工具目录时设 `ZG_ENGINE`。
  改过原工具的 `core/` 之后跑 `python scripts/sync_engine.py` 对齐（本技能内的副本是权威版本）

## 目录

```text
lab-report/
├── SKILL.md
├── engine/core/          排版引擎（word_generator / omml / chart_generator / report_builder …）
├── scripts/
│   ├── engine.py         引擎与字体定位（其他脚本共用）
│   ├── doctor.py         环境自检：依赖/字体/Word/config，只诊断不安装
│   ├── pipeline.py       一条命令：材料/指导书 → 骨架 → 数据 → 成品 → 打包
│   ├── intake.py         混装材料分类（指导书/模板/数据/图片/范例）+ 待确认问题
│   ├── outline.py        指导书 → 实验清单 + 骨架.md + 素材.md（--mode 走内置骨架）
│   ├── office.py         .doc/.docx/.pdf → 文本（Word COM / LibreOffice 双引擎）
│   ├── slx.py            .slx → 传递函数/增益/阶跃参数清单
│   ├── datasheet.py      CSV/Excel/手写照片 → 校验过的 [TABLE]/[CHART] 块
│   ├── image_prep.py     插图裁白边 + 按 dpi 整数倍放大 + 统一 PNG
│   ├── build.py          md → docx → PDF（可套模板格式；公式走原生 OMML）
│   ├── reexport.py       已有 docx 重套模板 + 更新目录域 + 重导 PDF
│   ├── apply_style.py    把模板契约套到 docx 上（A4/行距守卫 + 同步 OMML 字号）
│   ├── template_contract.py 解析老师模板成样式契约
│   ├── audit.py          交付自检（P0 闸门 + 图文对账 + --render 逐页出图）
│   ├── analyze.py        拟合与指标计算
│   ├── style_check.py    写作体检（对语料基线）
│   ├── web_search.py     联网核规范（缺依赖时只报命令，不装）
│   ├── validate_skill.py 出包前自检（frontmatter/文件/语法/硬编码路径/依赖）
│   ├── collect_corpus.py 采集公开实验报告语料
│   ├── learn_corpus.py   语料统计成 style_profile
│   └── sync_engine.py    把原工具 core/ 同步进来
├── tests/selftest.py     最小测试集（office/outline/datasheet/audit/style）
├── references/
│   ├── agent-panel.md    对话面板契约（问什么、说什么、状态机）
│   ├── host-adapters.md  跨宿主部署：目录、安装参数、调用规则、差异兜底
│   ├── workflow.md       五阶段详解与判据
│   ├── structure.md      报告骨架 + 评分维度自查
│   ├── format-spec.md    字号行距页码 + 换学校怎么改
│   ├── charts.md         图表规范（GB/T 7713.2 要点）
│   ├── data-analysis.md  拟合/线性度/回差/不确定度/有效数字
│   ├── style-baseline.md 人写报告的量化基线（语料统计结论）
│   ├── related-projects.md 同类项目侦察与可借用经验
│   ├── dsl.md            正文标签语法
│   ├── pitfalls.md       50 条踩坑（症状→原因→处理）
│   └── sources.md        规范出处（各校规范 / 国标 / 讲义链接）
├── corpus/              style_profile.json / .md / texts.jsonl.gz（本地语料，不随技能分发）
└── assets/cover-template.json
```

## 自检与测试

改完脚本不要直接交付，先跑两条：

```bash
python tests/selftest.py          # 11 个用例：.doc/骨架/数据/闸门/拟合/OCR/断点/OMML/重导/跨宿主
python scripts/validate_skill.py  # frontmatter、关键文件、语法、硬编码路径、依赖清单
python tests/verify_all.py        # 交付前全环节验收（23 步，含真材料出稿）
```

`validate_skill.py` 报 FAIL 的项必须修——它查的正是「别人拿到这个包会踩的坑」
（缺文件、语法错、`C:\Users\某人\...` 硬编码、requirements 漏包）。

## 规范依据

学院格式取自用户提供的模板；图表与数字规范参照 GB/T 7713.2—2022 与多家高校
教务处实验报告规范（吉林大学、宁波大学、华侨大学、西安航空学院、海南大学等）中
一致的部分：报告必备小节、图表题位置、有效数字与不确定度表示、
「只罗列不分析」与「选择性展示数据」属扣分项、抄袭与编造数据一票否决。
