# lab-report 
众所周知，工科生和理科生有一大堆实验报告和课程设计要写，而且大多要求手写，数据整理和画图内容繁琐。这个skill旨在协助大学生完成作业。
**智能体只做两件机器做不了的事**——把题目写成答案、把照片里的数字录成表。

> 入口是一个词：在对话里发「作业」，它先问三件事（写哪种 / 要不要联网 / 怎么交付），
> 再让你把材料一股脑丢进来。

---

## 能力一览

| 环节 | 脚本 | 产出 |
|---|---|---|
| 一键安装向导（Release exe） | `installer/lab_report_setup.py` | 选宿主 → 装文件 → 查环境 → 缺依赖一键装 |
| 环境自检（只诊断不安装） | `scripts/doctor.py` | 缺什么 + 让用户执行的命令 |
| 混装材料分类 | `scripts/intake.py` | `intake.json` + 要问的问题（≤3 条） |
| 一条命令跑全流程 | `scripts/pipeline.py` | 骨架、数据块、分析、成品、zip |
| 指导书 → 写作骨架 | `scripts/outline.py` | `骨架.md` / `素材.md` / `outline.json` |
| `.doc/.docx/.pdf` → 文本 | `scripts/office.py` | Word COM / LibreOffice 双引擎 |
| `.slx` → 传递函数 | `scripts/slx.py` | 模型参数清单（补默认值，不还原拓扑） |
| CSV/Excel/照片 → 表与图 | `scripts/datasheet.py` | `[TABLE_x]` / `[CHART_x]` 块 |
| 拟合/灵敏度/线性度/不确定度 | `scripts/analyze.py` | `分析.md` |
| 插图裁白边 + 整数倍放大 | `scripts/image_prep.py` | 300 dpi PNG |
| md → docx → PDF | `scripts/build.py` | 印刷稿（公式为原生 OMML）+ 可选手写体 |
| 已有 docx 重导 | `scripts/reexport.py` | 重套模板 + 更新目录域 + 重导 PDF |
| 套老师模板 | `scripts/template_contract.py` / `apply_style.py` | 样式契约 → docx（同步 OMML 字号） |
| 交付自检（P0 闸门） | `scripts/audit.py` | `audit.json`（P13 图文对账 / P14 交付目录 / P15 拟合数据标注） |
| 写作体检（对 500 份语料） | `scripts/style_check.py` | 句长/段长/图表密度/AI 味 |
| 联网核规范 | `scripts/web_search.py` | 规范出处（缺依赖只报命令） |
| 出包前静态自检 | `scripts/validate_skill.py` | 7 项检查 |
| 最小测试集 | `tests/selftest.py` | 11 个用例 |

---

## 安装（Windows）

### 方式 A：一键安装向导（推荐，不用碰命令行）

1. 打开 [Releases](../../releases/latest)，下载 **`lab-report-setup.exe`**（约 12 MB，内置全部技能文件，安装过程不联网）
2. 双击运行（SmartScreen 提示时点「更多信息 → 仍要运行」）
3. 勾选要装的宿主（WorkBuddy / Codex / dsh / 通用 agents），需要的话再填一个自定义目录 → 下一步
4. 向导自动检查 Python ≥ 3.10、依赖、Word/WPS、字体、OCR key；缺必需依赖可点「一键安装缺失依赖（pip）」，或照它给的命令自己装
5. 完成后点「打开字体文件夹」放入手写字体（可选）→ 重启 agent → 在对话里发 **「作业」**

> 覆盖升级只更新代码文件，不会动 `engine\字体`、`engine\config.json` 和你自己的作业包。
> 命令行/自动化也可以用同一个 exe：`lab-report-setup.exe --silent --targets workbuddy,agents`、
> `--dir D:\tools\lab-report`、`--check --json`。

### 方式 B：命令行 / zip 包

[Releases](../../releases/latest) 里另有 `lab-report-skill-v0.6.0.zip`（解压即用），或直接 clone 仓库：

```powershell
git clone https://github.com/yanshui233/lab-report-skill.git
cd lab-report-skill

# 装到你要用的宿主（可重复执行，不覆盖字体/语料）
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target workbuddy   # 默认
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target codex
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target dsh
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target agents
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target all         # 四个用户级目录一次装齐

# dsh / agents 也可以装到项目里，随项目目录走
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target dsh -ProjectDir D:\my-project

# 其它宿主/自定义位置
powershell -ExecutionPolicy Bypass -File .\install.ps1 -TargetDir D:\tools\lab-report
```

| 宿主 | 技能目录 |
|---|---|
| WorkBuddy | `%USERPROFILE%\.workbuddy\skills\lab-report` |
| Codex | `%USERPROFILE%\.codex\skills\lab-report` |
| dsh | `%USERPROFILE%\.dsh\skills\lab-report` 或 `<项目>\.dsh\skills\lab-report` |
| 通用 agents | `%USERPROFILE%\.agents\skills\lab-report` 或 `<项目>\.agents\skills\lab-report` |

脚本只复制代码并跑 `doctor.py`，**不装任何东西**：缺依赖会把命令打出来，由你决定装不装。
在宿主里所有 `python scripts\...` 都相对技能目录执行；宿主不切 cwd 时先
`Set-Location "<技能目录>"`。详细差异与排障见 `references/host-adapters.md`。

### 字体（必须你自己准备）

手写体 PDF 需要两个字体，仓库里不带（体积 + 授权）：

```text
<技能目录>\engine\字体\
  李国夫手写体.ttf      中文手写主字体
  手写_拉丁.ttf         拉丁字母（F / V / mV；用中文字体会被画成「千」「√」）
```

`<技能目录>` 是上表里对应宿主的目录（如 `%USERPROFILE%\.workbuddy\skills\lab-report`）。
装了多个宿主时，可以只放一份字体，然后设环境变量共用：`setx ZG_FONT_DIR "D:\fonts"`。
**缺字体只影响 `--handwrite`**，印刷稿 PDF 和 DOCX 照常出。

### 依赖

```bash
python -m pip install -r requirements.txt
```

导 PDF 与更新目录需要 Windows + Word（WPS 同名 ProgID 也能用）；
没有 Word 时装 LibreOffice，`office.py` 会退回去用它转 `.doc`。

---

## 三条命令

```bash
cd %USERPROFILE%\.workbuddy\skills\lab-report

# 1) 这台机器能不能出活
python scripts/doctor.py

# 2) 材料 + 数据 → 骨架、数据块、分析（还不写正文）
python scripts/pipeline.py --materials 材料目录 --out 作业包

# 3) 正文写好后再跑一次 → 成品 + 自检 + 打包
python scripts/pipeline.py --materials 材料目录 --out 作业包 --body 正文.md \
        --cover cover.json --template 老师的模板.docx --render
```

第 3 步输出里 `verdict` / `gate` / `audit_fail` / `scripts_used`：
`gate == "BLOCKED"` 或 `verdict == "FAIL"` 时**不要交**。

在 Word 里手改过正文/封面/表格、或换了老师模板，不想重跑流水线时：

```bash
python scripts/reexport.py 作业包/交付/报告.docx --template 老师的模板.docx --markdown 正文.md
```

它只对现有 docx 重套样式 → 更新目录域 → 重导 PDF（原稿备份进 `作业包/_work/备份`），
不会覆盖你手工改的内容，也不会重画图。

---

## 目录约定

```text
作业包/
├── 骨架.md / 素材.md / outline.json    写作材料
├── 数据/1-1.md                        可直接粘进正文的表块与图块
├── 分析.md                            最小二乘、灵敏度、线性度、残差
├── 写作体检.json                       和 500 份真人报告的量化对比
├── 交付/                               ← 只有 docx / pdf / 手写体 pdf
├── _work/                              ← 图表 png、备份、逐页复核图
└── 作业包.zip
```

`交付/` 里只有成品。中间件一律进 `_work/`，`audit` 的 P14 会检查这件事。

---

## 常见问题

**「No module named reportlab」**
缺依赖。跑 `python scripts/doctor.py`，照它给的命令装。**不要让智能体自己 pip install**——
装错解释器会把环境搞乱，也会掩盖打包问题。

**双击 `lab-report-setup.exe` 被 SmartScreen / 杀软拦了**
exe 是 PyInstaller 打包的 Python 程序（tkinter 界面），未买代码签名证书，偶发误报。
点「更多信息 → 仍要运行」，或用方式 B 的 zip / 源码安装。SHA256 见 Release 的 `SHA256SUMS.txt`。

**PDF 导出失败：Permission denied**
PDF 正被阅读器打开。`build.py` 和 `reexport.py` 会自动另存成带时间戳的文件并在 `warnings` 里说明。

**Word 里公式能不能改 / 为什么不是图片**
`[FORMULA]` 默认生成原生 Word 公式（OMML），双击即可编辑，套模板时字号会同步成正文磅值；
只有超出 OMML 子集的极复杂写法才会自动回退成公式图片（`engine/core/omml.py` 会抛错交由上层回退）。

**装到 Codex / dsh 后怎么确认能用**
跑 `python scripts/doctor.py --host codex` 或 `--host dsh`，会打印该宿主的技能目录、
字体目录和安装命令；在宿主机里先 `Set-Location "<技能目录>"` 再跑脚本即可。

**目录页码是空的 / 目录没更新**
需要 Word 才能更新域。确认 `doctor.py` 里 Word 是 `[ok]`；导 PDF 时脚本会更新两遍。

**手写稿只有标题没有正文**
旧版本的已知 bug（封面「实验二、…」被当成一级标题）。已经修好；如果你改过
`engine/core/handwrite_reportlab.py`，注意别把 `is_l1` 的 `ind_left<=0` 判据删掉。

**图看起来很糊**
先跑 `scripts/image_prep.py 图片目录 --out _work/img --dpi 300`，再用处理后的 PNG
替换正文里的 `[IMAGE_]` 路径。源图分辨率实在不够时，回 Excel/MATLAB 重新导出。

**`.slx` 里的传递函数是 `?`**
旧版本只读实例参数，而 `.slx` 会省略「等于默认值」的参数。现在会先把
`BlockParameterDefaults` 读进来补，7 个模型 68 条传递函数实测 0 个 `?`。

---

## 开发者

```bash
python tests/selftest.py            # 11 个用例（改完代码先跑这个）
python scripts/validate_skill.py    # frontmatter / 关键文件 / 语法 / 硬编码路径 / 依赖
python tests/verify_all.py          # 交付前全环节验收（23 步）
python installer/build_wizard.py    # 打 Releases 资产：dist/lab-report-setup.exe + skill zip + SHA256SUMS.txt
```

打安装向导需要 `PyInstaller` 和 `Pillow`（只用于生成图标），只在构建机装，不是运行时依赖。
`installer/lab_report_setup.py` 本身只用标准库 + tkinter，支持 `--check --json` / `--silent` / `--selftest`。

`validate_skill.py` FAIL 的项必须修——它查的正是别人拿到这个包会踩的坑。

- 手写渲染补丁改完两侧要对齐：`python scripts/sync_engine.py --dry-run` 应为「更新 0」。
- 语料基线不随仓库分发；要重建：`python scripts/collect_corpus.py --resume` + `learn_corpus.py`。

方法论文档在 `references/`：`workflow.md`（五阶段）、`agent-panel.md`（对话契约）、
`host-adapters.md`（跨宿主部署）、`dsl.md`（正文标签）、`pitfalls.md`（53 条踩坑）、
`style-baseline.md`（语料基线）。
