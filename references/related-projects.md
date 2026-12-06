# 同类项目侦察（2026-12）

星标与体积为查询当时的数据。每条只记「能抄什么 / 不要抄什么」，
不鼓动替换现有实现——我们的链路里有三个别人没有的环节（实测数据拟合、
手写体 PDF、交付自检），换框架等于把优势丢掉。

## 一、排版路线（同类竞品）

### woolen-sheep/md2report ★435
Markdown → docx 实验报告/大作业/小论文，**同类里最成熟的一个**。
- 技术栈：pandoc + 一个参考 docx 模板 + 后处理；CLI + Web UI + Docker
- 已支持：标题/副标题、摘要、H1–H4、图注、表格+表注、代码高亮、目录、
  页眉页脚、首行缩进、页码（**明确跳过目录与摘要不编号**）、学校模板（HUST 校徽+学生信息）
- **抄**：①「参考 docx 当模板」的思路——样式从模板继承，不要在代码里硬编码字号；
  ② 页码跳过前置部分的实现方式（我们已用分节实现，可对照它的域写法）；
  ③ 学校模板做成可插拔目录（一校一文件），比改 `_COVER_FIELDS` 更耐用
- **不抄**：依赖 pandoc + poetry 的安装门槛（学生机器上装不动）；Web UI（用户已放弃前端）
- 已知短板：目录需在 Word 里手动更新（LibreOffice 下为空），**我们已用 COM 自动更新，
  这点我们领先**

### Woojay44/course-report-skill ★2
中文课程报告 skill：Markdown → LaTeX（ctexart + xelatex）→ 带封面、自动目录、
论文式摘要、分节页码的 PDF。v4 起砍掉 DOCX 后端只出 PDF。
- **抄**：①组织形态就是一个 skill（和我们同构），它的触发词与失败路径处理值得读；
  ②「摘要」一节——我们的骨架里没有摘要，本科实验报告通常不需要，但课程设计类需要
- **不抄**：LaTeX 后端（xelatex 安装 1–2 GB，且改一处格式要重编译）；
  「只出 PDF」——学生常被要求交 docx 可编辑稿

### redamancy231-create/docx-pipeline ★8
Markdown → 高质量中文 DOCX，双后端（python-docx + Pandoc），YAML 模板驱动。
- 模板字段：`toc.depth/title`、`table.style/header_shading`、`paragraph.line_spacing/
  space_after/first_line_indent`、`heading.levels`、备份策略
- 内置 4 套模板：default（雅黑 10.5pt/1.15）、academic（宋体+黑体/TNR 12pt/1.25/首行缩进）、
  report（含 Mermaid + `--toc --number-sections`）、strategy
- **抄**：**YAML 模板文件**这个形态。把「字号/行距/页边距/表头底色/缩进」全部外置成
  一份 yaml，换学校只改配置不改代码。这正是我们现在最缺的一层
- **不抄**：Mermaid 依赖（实验报告用不上）；自动备份（我们在 `_alt_path` 里已处理占用）

### teacup418/md4report ★0（5 MB）
md → docx，靠 frontmatter 元数据（学校/课程/专业班级/实验日期/姓名/学号/实验名称/指导老师）
驱动 python-docx 补页眉页脚和学生信息栏。
- **抄**：**frontmatter 写元数据**——正文头部写 `---` 块，比单独维护一个 cover.json 顺手，
  agent 生成正文时可以一并写出来，少一次文件往返
- 与我们的 cover.json 可以共存：frontmatter 优先，缺的字段回落到 cover.json / config.json

### lyf94697-droid/experiment-report-skill
同类里**最值得细读**的一个：不是「md→docx」，而是「模板保真 + 截图证据链 + 两种校验强度」。
- 形态：Codex skill + PowerShell 脚本 + 本地 Web UI（Gradio）；核心是 `universal_report/` 包
- **TemplateStyleContract**：把老师给的 docx 解析成一份 `template-style-contract.json`
  （页面尺寸/页边距/字体/字号/行距/段距/表格边框/页眉页脚/题注），生成后按契约逐项对照，
  出 `format-validation.json`；模板只有局部问题时只修那一处，不整份重排
- 十套**中性内置模板**（不含校名校徽）：经典实验报告、闭合外框、工程技术、课程设计、
  现代简洁、紧凑信息条、评阅记录、程序设计、数据分析、项目技术；普通实验默认经典，
  课程设计默认 course-design —— **按报告类型选版式**，不是一套模板打天下
- 两种强度：`fast`（只做模板对照）与 `strict`（导出 PDF + **渲染每一页预览图** +
  查分页/空白页/文字拥挤/表格溢出/边框/图注），strict 失败保留 docx 但标 `needs-fix`
- 图片规则：一图一行、保持比例、图注在下方居中连续编号、按哈希去重、
  指定张数不符就报错而不是凑图；一切写进 `image-manifest.json`
- 全过程留痕：`summary.json` / `pipeline-trace.json` / `content-plan.json` /
  `materials-analysis.json`，每阶段状态与错误原因可追
- **抄**：①模板解析成契约（比手写 yaml 更准，老师给什么就用什么）；
  ②**report profile**（普通实验 vs 课程设计走不同骨架与版式）；
  ③strict 模式的页面级检查项清单（表格溢出、文字拥挤是我们现在缺的）；
  ④「张数不符就报错，不凑图」——这条和我们「不编数据」是同一种态度
- **不抄**：Gradio Web UI（用户已放弃前端）、PowerShell 脚本层（我们用 Python 直跑）、
  十套模板全搬（先做 2–3 套中性模板够用）
- 已知短板：正文靠用户自己写好后喂进去（`report.txt`）——**它不做数据拟合与指标计算**，
  这正是我们的强项

### reverieach/bupt-lab-report-skill
北邮版课程报告 skill：课程要求 + 教师模板 + 材料 → 可编辑 DOCX，带封面/目录/公式/代码/图表。
- 形态：`skills/bupt-lab-report/` 下 `build_report.py`（JSON 输入）+ `validate_report.py`（校验）
  + `references/build-spec.md`（生成规格）+ `examples/demo-report.json`（输入样例）
- **抄**：**JSON 作为唯一输入契约**（一整个报告写成一份 json：元数据、章节、图表、代码块），
  比「md + 一堆标签」更适合程序生成与校验；`validate_report.py` 独立成脚本，
  可以只校验不生成 —— 我们 audit 已经是这个形态，可以对照它对 docx 层的检查项
- **不抄**：写死学校版式（校徽+固定章节），换课就废

## 二、质量控制路线（真正值得抄的部分）

### Ri1035/koka-paper-pipeline ★0
中文论文/开题报告的 md→Word 流水线，功能设计与我们要做的事高度重合：
- 六阶段：0 摸清现状（AI 味扫描 + 参考文档格式画像）→ 1 去 AI 味 → 2 图表 →
  3 排版（三条路线 A 通用 / B 照参考文档 / C 表单型）→ 4 公式 OMML → 5 引用 →
  6 校验（`audit_docx` / `verify_refs` / `verify_fulltext`，**P0 必须为 0**）
- 关键设计：**强制转 PDF 逐页出图复核**——「孤行、表格跨页、列被挤断行这类缺陷
  只有出图才看得见」
- 去 AI 味：两套扫描器 + 6 类结构特征（破折号引出、超长括号、段段「本研究」起笔…）
- **抄**：①「P0/P1 分级 + P0 必须为 0」的硬闸门（我们 audit 目前只有 PASS/FAIL）；
  ②**逐页出图复核**——我们只做文本层检查，图注压线、公式截断、表格断列都查不到；
  ③格式画像（从参考 docx 反推字号/行距），比硬编码可靠
- **不抄**：OMML 公式（我们是公式转图片，视觉更稳，但不可编辑）——可以作为后续增强

### maxxiaomi520-ship-it/zh-academic-deai ★0
把「AI 味」变成可量化诊断：13 项可判定规则，用 40 篇 CSSCI 论文（约 51 万字）
作真人基准，逐句给出「实际值 vs 参考值 + 原文位置」。
- 检查项：句均字数、90 字以上长句、15 字以下短句、破折号、问号、中文句子里的半角标点、
  「不是 A 而是 B」、二分对照、本质拔高、时代开场、文言词、装饰性动词、AI 套话、
  段末短句、复指词
- **抄**：**「参考值」的思路**——不要用「像不像 AI」这种主观判断，而是拿真人语料算中位数，
  偏离就标出来。这套方法正好可以用我们采的 500 份报告当基准

### lieflat-less-ai-tone
用 283 万字语料（5 个模型 × 60 篇 + 329 篇人类文章）做对照，26 项候选特征过统计检验，
只留 11 项真的能区分（生成侧/人类侧频次比 ≥2.0 才收录）。
- 实测结论（可直接用）：段首零回指评论（「值得注意的是」直接起评）**4.4 倍**、
  「不是 A 而是 B」**3.4 倍**、破折号**3.0 倍**、拟人化喻体 **7.3 倍**
- 反常识纠正：**设问句人类用得多 17 倍**、比喻人类多 2.4 倍、
  「AI 句长均匀」是切分脚本缺陷造成的假象 —— 这三条推翻了很多流传的「AI 味清单」
- **抄**：①只保留有统计显著性的特征，不要凭感觉列黑名单；②这几条实测比值可以作为默认阈值

### blader/humanizer ★77k、op7418/Humanizer-zh ★24k
都是 agent skill 形态的去 AI 味工具：识别 29 类（中文版 24 类）AI 写作范式，
两轮改写 + 质量评分；中文版带 AI 特征词黑名单（此外、至关重要、深入探讨…）。
- **抄**：**skill 的组织方式**（规则表 + 改写流程 + 评分），而不是直接调它的改写
  ——我们的目标是自己能判、能改，不依赖外部模型重写

## 三、结论：我们的位置

| 能力 | md2report | course-report-skill | koka-paper-pipeline | experiment-report-skill | 我们 |
|---|---|---|---|---|---|
| md→docx | ✓ pandoc | ✗（只 PDF） | ✓ | ✓ | ✓ python-docx |
| 目录页码自动 | 半（需手更新） | ✓ | ✓ | ✓ | ✓ COM 更新 |
| 学校封面可插拔 | ✓ 模板目录 | ✓ | ✓ 格式画像 | ✓ 模板契约 | ✗ 硬编码（**要改**） |
| 内置中性模板 | ✗ | ✗ | ✗ | ✓ 10 套 | ✗（**要加 2–3 套**） |
| 手写体 PDF | ✗ | ✗ | ✗ | ✗ | ✓ 独有 |
| 实测数据拟合/指标 | ✗ | ✗ | ✗ | ✗ | ✓ 独有 |
| 交付自检 | ✗ | 部分 | ✓ P0 闸门 | ✓ fast/strict | ✓ P0 闸门 + 逐页出图（已补） |
| 去 AI 味量化 | ✗ | ✗ | 扫描器 | ✗ | ✓ 语料基线 + style_check（已补） |
| 页面级检查 | ✗ | ✗ | ✓ | ✓（表格溢出/拥挤） | 部分（墨量，缺溢出/拥挤） |
| 全过程留痕 | ✗ | ✗ | ✓ | ✓ | 部分（build 出 JSON，缺 trace） |
| 安装门槛 | pandoc+poetry | TeX Live | pandoc | Python+LO | 纯 pip |

**差异化定位**：别人都在解决「排版」，我们解决「从数据到成稿」。

三块计划里已完成两块，剩一块：
1. ~~逐页出图复核 + P0 闸门~~ → 已实现：`audit.py --render` 出每页 PNG + `contact_sheet.png`，
   检查项按 P0/P1/P2 分级，`gate == BLOCKED` 时 `build.py` 直接返回非零。
2. ~~语料基准的写作体检~~ → 已实现：`collect_corpus.py` + `learn_corpus.py` +
   `style_check.py`，判据写在 `references/style-baseline.md`。
3. **样式外置**（仍未做）：按 `experiment-report-skill` 的做法，优先「解析老师给的 docx
   模板成契约」，而不是手写 yaml；同时补 2–3 套中性模板（经典/工程/课程设计）。
   落地顺序：`scripts/template_contract.py`（只读解析 + 与默认值 diff）→
   `build.py --template` 把契约注入生成器 → 最后才动 `word_generator.py` 的硬编码字号。


---

## 四、第二轮侦察（2026-12-06）

### 9huchenming1-spec/lab-report-generator-skill ★1（skill 形态，与最近）
`skills/lab-report-generator/` + `scripts/convert_document.py`（DOC/DOCX/PDF 双引擎转换）
+ `docx_template.py`（占位符定位填充）+ `references/evidence-and-mapping.md`（证据分级）
+ `tools/validate_skill.py`（技能自检）。
- **抄**：①转换脚本四个细节——注册表探测 Word、`soffice` 兜底、**绝不覆盖输入**、
  产物校验（docx 能解压且含 `word/document.xml`，pdf 以 `%PDF-` 开头）；
  ②**证据分级** provided / executed / static / expected / missing，并规定「口述不能升级成 executed」；
  ③技能自检脚本（发布前跑）。
- **不抄**：面向「有答案代码的编程实验」的证据链形态。

### tw01man/stu-lab-report-generator ★0（工程完整度最高）
`ingest.py` 25 KB、`template.py` 21.7 KB、`sections.py` / `formulas.py` / `figures.py` /
`omml.py` / `validate.py`，12 个测试文件（ingest doc/docx/pdf 分开测）。
- **抄**：①**OMML 原生公式**（可编辑、放大不糊，可作为 `[FORMULA]` 第二后端）；
  ②`validate.py` 把「计划图数」与「文档实际图数」对账，并查残留「实验X」占位符；
  ③测试分层（ingest / template / formula / validate 各一档）。
- **不抄**：写死汕头大学模板与锚点。

### ilya-vor/lab-report-generator ★0
俄语，DOCX 模板 + BPMN + TOC + PDF。只确认了路线通用，无新可借点。

**结论**：排版与交付我们领先；工程化（`.doc` 转换、测试覆盖、证据链）落后，
这三块按上表吸收。
