# CHANGELOG

## 0.6.0

一键安装向导（Release 资产）+ 安装体验简化。

### 一键安装向导

- 新增 `installer/lab_report_setup.py`：tkinter 图形向导，PyInstaller 打成单文件
  `lab-report-setup.exe`（约 11 MB，内置全部 skill 文件，安装全程离线）。
- 三步向导：① 选宿主（WorkBuddy / Codex / dsh / 通用 agents，可加自定义目录）→
  ② 环境检查（Python ≥ 3.10、缺哪些依赖、Word / WPS / LibreOffice、手写字体、OCR key）→
  ③ 安装并给出下一步。缺必需依赖可点「一键安装缺失依赖（pip）」，确认后才装。
- 升级安装只覆盖代码文件：保留 `engine\字体`、`engine\config.json` 和已有作业包；
  不会把 `installer/`、字体、语料带进技能目录。
- 同一 exe 支持命令行：`--check [--json]`、`--silent --targets ... [--dir ...] [--install-deps]`、`--selftest`。
- 新增 `installer/build_wizard.py`：干净 payload → `lab-report-skill-v0.6.0.zip` →
  `lab-report-setup.exe` → `SHA256SUMS.txt`（产物在 `dist/`）。
- `install.ps1` 排除 `installer/`；README 安装段改为「方式 A 一键向导（推荐）/ 方式 B 命令行」；
  FAQ 补 SmartScreen 误报说明；`SKILL.md` 补一行向导入口。
- 实测：exe 静默安装 59 文件、升级保留字体与 config、`--selftest` 界面构建正常、
  zip 59 项且不含 installer / 字体；源码 `--check` 与 cli 静默安装同结果。

## 0.5.0

批二：原生 Word 公式（OMML）+ 已有 docx 一键重导 + 跨 agent 宿主部署。

### 原生 OMML 公式（批二 ①）

- 新增 `engine/core/omml.py`：确定性 LaTeX → OMML 转换，覆盖实验报告常用子集——
  分式/根式、上下标、求和/积分、希腊字母与运算符、`\left...\right`、重音/上划线、
  `\text/\mathrm/\mathbf`、`cases`/矩阵/`aligned`。不支持的复杂命令抛 `OmmlError`，
  **不静默丢符号**。
- `word_generator.add_formula()` 改为「OMML 优先 → 失败回退 matplotlib 图片 → 再回退 Unicode」；
  公式在 Word 里双击可编辑、可搜索，手写体 PDF 链路保持不变。
- `apply_style.apply_contract()` 新增 `_sync_omml_size()`：套老师模板时把 `m:r` 公式 run
  的 `w:sz/w:szCs` 同步成模板正文字号，不会出现「正文 10.5pt、公式还是 12pt」。
- 实测：Word 导出 PDF 能提取公式里的 `207.6`、`3.8` 等文字，确认不是占位 XML。

### 已有 docx 一键重导（批二 ②）

- 新增 `scripts/reexport.py`：对 Word 里手改过的 docx 重套模板/样式契约 → 更新目录域
  （两遍）→ 重导 PDF → 可选重跑 audit；不重写正文、不重画图。
- 原 docx 备份到 `作业包/_work/备份/`（不污染交付目录），目标 PDF 被占用时自动换名；
  返回 JSON 含 `style_applied` / `backup` / `toc_entries` / `pages` / `gate`。

### 跨 agent 宿主（批二 ③）

- `install.ps1` 重写：`-Target workbuddy|codex|dsh|agents|all`、`-ProjectDir`（dsh/agents
  装进项目 `.dsh/skills` / `.agents/skills`）、`-TargetDir` 自定义目录；仍是只复制+自检，
  **不装依赖**；保持 UTF-8 BOM + CRLF（PowerShell 5.1 中文不乱码）。
- `doctor.py` 新增 `--host` / `--project-dir`：按宿主打印真实技能目录、字体目录、引导文件、
  当前运行副本与安装命令；JSON 增加 `host` 字段。
- 新增 `references/host-adapters.md`：四个宿主目录约定、安装命令、调用目录规则、
  能力差异兜底与排障；`SKILL.md` 增加「跨 agent 宿主」小节。

### 测试与文档

- `tests/selftest.py`：8 → 11 用例（新增 `omml_formula` / `reexport_docx` / `host_targets`）。
- `tests/verify_all.py`：20 → 23 步（新增 20 OMML + Word 导 PDF 文字核对 / 21 已有 docx 重导 /
  22 跨宿主临时安装与目录检查）。
- `validate_skill.py`：关键文件清单加入 `reexport.py`、`omml.py`、`host-adapters.md`。
- 更新 `README.md`、`references/workflow.md`、`references/pitfalls.md`（51–53）。

## 0.4.0

批一：数据来源可追溯 + OCR 逐格确认 + 流水线断点续跑。

### 数据来源（批一 ①）

- `datasheet.py` 新增 `--simulate "0.2*x+0.5" --x-values 0:30:10 --x-label 位移/mm
  --y-label 电压/mV [--noise 0.01 --seed 0 --decimals 2]`：用户没给实测数据、明确同意拟合时使用。
  只允许数字、`x`、四则/乘方和 `sin/cos/tan/exp/log/sqrt/abs`，不 eval 任意代码。
- 拟合数据强制标注：表注 `【拟合数据｜非实测】`、图例 `系列 | 拟合数据`、`provenance=fitted`，
  写入 `数据/<tag>.json` 与 `datasheet.json.provenance/notice`。
- `audit.py` 新增 **P15（P0）**：`provenance=fitted` 的表缺标注、整份全是拟合数据时正文/PDF
  出现“实测/实验测得”（否定说法除外），一律 BLOCKED。检查逻辑抽成 `check_provenance()`
  便于单测。
- `pipeline.py` 返回 JSON 新增 `数据来源` / `data_provenance` / `data_notice`，交付说明必须照写。

### OCR 两遍交叉核对（批一 ②）

- `datasheet.py` 默认 `--ocr-passes 2`：同一张照片用两套独立提示词读两遍，
  `compare_tables()` 逐格比对；不一致或读到 `?` 的格写入 issues
  （“第 N 行「列名」两遍读数不一致：读到 X / 另读 Y…请对照原照片确认”）。
- 每份数据落 `数据/<tag>.json`（表头/行/来源/冲突格/已确认格）与 `数据/<tag>.review.png`
  复核图（左原照片、右转好的表、差异格标黄、底部写改法）。
- 新增 `--confirm 数据/<tag>.json --set 行,列=值`（可重复）：改值后重新拟合、重写 `.md/.json`、
  清除已确认格的低置信状态并刷新复核图；行/列从 1 数、不含表头。

### 流水线断点与进度（批一 ④）

- `pipeline.py` 新增 `pipeline_state.json`：记录每个阶段（intake/outline/data/analyze/build/
  style/pack）的输入指纹与产物。同命令重跑，指纹未变且产物齐全就跳过，stderr 打
  `↷ xxx 未变，跳过`，返回 JSON 的 `skipped` 列出跳过阶段。
- 新增 `--force`（全部重跑）、`--only build,style,pack`（只重跑指定阶段，前置缺失自动补跑）。
- 阶段进度 `[n/total] 阶段名 …` 保留；`build` 结果缓存后二次运行不再重复导 PDF。

### 测试与文档

- `tests/selftest.py`：5 → 8 用例（新增 fit_provenance / ocr_confirm / pipeline_resume）。
- `tests/verify_all.py`：17 → 20 步（新增 17 拟合数据·P15 / 18 OCR 两遍·确认 /
  19 流水线·断点跳过），实测 20 通过 0 失败 0 跳过。
- 更新 `SKILL.md`（红线 15/16、命令示例）、`references/agent-panel.md`（拟合先问后标、
  OCR 回显确认）、`references/workflow.md`、`references/pitfalls.md`（48–50）。

## 0.3.1

交付前全环节验收：真材料走完 7 步流水线 + 两条负例闸门 + 冷启动，一条命令出成绩单。

### 新增

- `tests/verify_all.py` —— 17 步验收：环境 / `.doc` 转换 / 拆指导书 / 材料分类 / 数据块 /
  指标 / 插图预处理 / `.slx` / 流水线备料 / 流水线出稿（模板+手写体）/ 交付目录 /
  audit 与体检口径一致 / 缺图负例 / 脏目录负例 / skill 静态自检 / 最小测试集 / 无材料冷启动。
- verify_all 开头做解释器预检：报出用的是哪个 python、办公引擎、缺哪些硬依赖。
  解释器缺 `reportlab` 时手写体一项转 SKIP，不是红。

### 修复

- `analyze.py` 列名容错：表头是 `位移/mm` 时 `--x 位移` 也能对上（先原样比，再剥单位，
  最后做唯一包含匹配）。对上多列直接报错，不许闷声挑一列算错指标。
- `verify_all.py` 的拆指导书用例原本没带 `--json`，拿不到实验数，稳定误报；
  失败时改为把 rc 和 stderr 打出来，不给「0 个实验」这种没信息量的结论。

## 0.3.0

本轮把「工具链调用不完全」和「智能体造轮子」两类根因修掉，并补上出包前自检。

### 新增脚本

- `scripts/doctor.py` —— 环境自检：Python / 依赖 / 手写字体 / Word·LibreOffice / config / 语料，
  只输出命令，**不安装**。
- `scripts/office.py` —— `.doc` / `.docx` / `.pdf` → 文本，Word COM 优先、LibreOffice 兜底，
  产物校验、不覆盖输入、按 mtime 缓存到 `_work/text/`。
- `scripts/slx.py` —— `.slx` → 传递函数 / 增益 / 阶跃 / 求和参数清单。
  解析 `BlockParameterDefaults`，修掉「分子显示 `?`」。
- `scripts/image_prep.py` —— 插图裁四周白边（墨迹贴边就不裁）+ 按目标宽度整数倍放大 + 写 PNG dpi。
- `scripts/validate_skill.py` —— 出包前 7 项静态自检。
- `scripts/web_search.py` —— 联网核规范的 CLI；缺依赖时只报命令。
- `tests/selftest.py` —— 5 个最小用例。

### pipeline

- 新增「接数据 → 算指标 → 写作体检」三个阶段，从 4 步变 7 步。
- `--materials` 自动认指导书/模板/数据；`--data` / `--no-data` / `--data-tag`。
- 输出增加 `scripts_used`，便于核对有没有绕路。

### audit

- 新增 **P13**：`[IMAGE_x]` 路径是否真实存在（缺图算 P0，卡闸门）+ 计划图表数与实际对账。
- 新增 **P14**：交付目录里是否混进 `dbg*/test*/tmp*/.bak/_图表`。
- P8 插图偏糊时直接给出 `image_prep.py` 的可执行命令。
- 严重度表补 `P13=P0`、`P14=P1`。

### 修复

- `style_check` 图/表计数口径与 `audit` 统一：图 = `[IMAGE_]` ∪ 图题编号（含 `[CHART_..] 图X-X`），
  表 = `[TABLE_]`。实战稿由「4 图 / 9 表」纠正为「18 图 / 8 表」。
- `slx.py` 分子多项式加括号：`(0.055s+1)/(0.005s+1)` 不再被读成 `0.055s + 1/(…)`。
- `sync_engine.py` 默认不覆盖比源更新的目标，加 `--dry-run` / `--force`，避免补丁被冲掉。
- `handwrite_converter.py` 删掉硬编码的 `C:\Users\...` 字体目录（本来就是死代码）。
- 交付目录清理：图表 png → `_work/图表/`，`.bak_style` → `_work/备份/`，逐页图 → `_work/_review/`。

### 文档

- `SKILL.md` 新增 8–14 条红线：禁装环境、禁造轮子、临时文件只进 `_work/`、缺料先问、
  封面必问、实验缺席必问、交付说明标证据等级。
- `references/agent-panel.md` 新增「必须问到的三件事」与证据分级表。
- `references/workflow.md` 补数据/分析/插图/自检细节，改掉「手工写 Word COM」的旧指引。
- `references/pitfalls.md` 新增 39–44 条（`.doc`、`.slx` 默认值、交付目录、缺图静默跳过、
  图表计数、自己装环境）。

## 0.2.0

- 建立 skill 骨架：`engine/core` 引擎复制、`scripts` 流水线、`references` 方法论。
- 关键词「作业」入口 + 三步提问；混装材料分类；模板样式契约；P0 闸门自检。
- 采集 525 份真人报告生成写作基线。

## 0.1.0

- 从桌面 GUI 工具抽出 CLI：报告 DSL、图表、公式、手写体 PDF、Word 目录与分节页码。
