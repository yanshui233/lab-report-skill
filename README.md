# lab-report · 课程作业流水线

把「指导书 + 一堆照片 + 封面模板」变成一份能直接交的实验报告 / 课程设计 / 论文：
自动认材料、拆指导书、接数据、算指标、排版、套学院模板、自检、打包。
**智能体只做两件机器做不了的事**——把题目写成答案、把照片里的数字录成表。

> 入口是一个词：在对话里发「作业」，它先问三件事（写哪种 / 要不要联网 / 怎么交付），
> 再让你把材料一股脑丢进来。

---

## 能力一览

| 环节 | 脚本 | 产出 |
|---|---|---|
| 环境自检（只诊断不安装） | `scripts/doctor.py` | 缺什么 + 让用户执行的命令 |
| 混装材料分类 | `scripts/intake.py` | `intake.json` + 要问的问题（≤3 条） |
| 一条命令跑全流程 | `scripts/pipeline.py` | 骨架、数据块、分析、成品、zip |
| 指导书 → 写作骨架 | `scripts/outline.py` | `骨架.md` / `素材.md` / `outline.json` |
| `.doc/.docx/.pdf` → 文本 | `scripts/office.py` | Word COM / LibreOffice 双引擎 |
| `.slx` → 传递函数 | `scripts/slx.py` | 模型参数清单（补默认值，不还原拓扑） |
| CSV/Excel/照片 → 表与图 | `scripts/datasheet.py` | `[TABLE_x]` / `[CHART_x]` 块 |
| 拟合/灵敏度/线性度/不确定度 | `scripts/analyze.py` | `分析.md` |
| 插图裁白边 + 整数倍放大 | `scripts/image_prep.py` | 300 dpi PNG |
| md → docx → PDF | `scripts/build.py` | 印刷稿 + 可选手写体 |
| 套老师模板 | `scripts/template_contract.py` / `apply_style.py` | 样式契约 → docx |
| 交付自检（P0 闸门） | `scripts/audit.py` | `audit.json`（P13 图文对账 / P14 交付目录） |
| 写作体检（对 500 份语料） | `scripts/style_check.py` | 句长/段长/图表密度/AI 味 |
| 联网核规范 | `scripts/web_search.py` | 规范出处（缺依赖只报命令） |
| 出包前静态自检 | `scripts/validate_skill.py` | 7 项检查 |
| 最小测试集 | `tests/selftest.py` | 5 个用例 |

---

## 安装

```powershell
git clone https://github.com/yanshui233/lab-report-skill.git
cd lab-report-skill
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

脚本会把代码复制到 `%USERPROFILE%\.workbuddy\skills\lab-report`，然后跑 `doctor.py`。
**它不装任何东西**：缺依赖会把命令打出来，由你决定装不装。

### 字体（必须你自己准备）

手写体 PDF 需要两个字体，仓库里不带（体积 + 授权）：

```text
%USERPROFILE%\.workbuddy\skills\lab-report\engine\字体\
  李国夫手写体.ttf      中文手写主字体
  手写_拉丁.ttf         拉丁字母（F / V / mV；用中文字体会被画成「千」「√」）
```

不想放这里就设环境变量：`setx ZG_FONT_DIR "D:\fonts"`。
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

**PDF 导出失败：Permission denied**
PDF 正被阅读器打开。`build.py` 会自动另存成带时间戳的文件并在 `warnings` 里说明。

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
python tests/selftest.py            # 5 个用例（改完代码先跑这个）
python tests/verify_all.py          # 17 步全环节验收（交付前跑这个）
python scripts/validate_skill.py    # frontmatter / 关键文件 / 语法 / 硬编码路径 / 依赖
```

`verify_all.py` 会真材料走完 7 步流水线、真跑两条负例闸门（缺图必须 BLOCKED、
交付目录混 `dbg.pdf` 必须 FAIL），最后再验一次「无材料冷启动」；
开头会打印用的是哪个 python、办公引擎、缺哪些硬依赖——跑错解释器一眼看得出来。

`validate_skill.py` FAIL 的项必须修——它查的正是别人拿到这个包会踩的坑。

- 手写渲染补丁改完两侧要对齐：`python scripts/sync_engine.py --dry-run` 应为「更新 0」。
- 语料基线不随仓库分发；要重建：`python scripts/collect_corpus.py --resume` + `learn_corpus.py`。

方法论文档在 `references/`：`workflow.md`（五阶段）、`agent-panel.md`（对话契约）、
`dsl.md`（正文标签）、`pitfalls.md`（47 条踩坑）、`style-baseline.md`（语料基线）。

---

## 许可

MIT，见 [LICENSE](LICENSE)。仓库里不包含第三方手写字体、往届报告语料与任何 API key。
