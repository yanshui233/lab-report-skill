# 规范依据与出处

整理这套流程时参考的公开资料，按用途分组。**只取各校一致的部分**，
个别学校的特殊要求（如指定坐标纸、指定封面 pdf）不写进默认值。

## 报告结构与写作要求

- 吉林大学物理学院《公共物理教学与研究中心实验报告批改规范指导意见》
  https://phy.jlu.edu.cn/info/1052/7455.htm
  → 数据记录与处理（有效数字、不确定度规范）、误差分析（区分系统/偶然误差、
    指出主要来源）、结论与思考题、书写规范
- 宁波大学物理科学与技术学院《实验报告规范及成绩评定标准》
  https://phys.nbu.edu.cn/info/2072/23212.htm
  → 必备小节清单、装订次序（封面→正文→原始数据表）、列式计算「公式—代入—结果」
- 郑州工业应用技术学院《实验报告撰写与批改规范》
  https://jgxsjzx.zzuit.edu.cn/info/1023/1079.htm
  → 八项内容（名称/目的/原理/仪器/内容步骤/数据记录处理/结果与分析/问题与建议）、
    「杜绝只罗列不分析」、抄袭与编造数据零分
- 西安航空学院《实验报告撰写与批阅规范》
  https://jwc.xaau.edu.cn/info/1201/2440.htm
  → 内容与格式要求、作图必须用工具不得徒手
- 华侨大学工学院《实验报告评分标准》
  https://gxsyzx.hqu.edu.cn/info/1075/1297.htm
  → 预习报告六项、数据须指导教师签字、数据处理与误差估算的写法
- 海南大学南繁学院《实验报告批改规范》
  https://hb.hainanu.edu.cn/hysw/info/1243/3023.htm
  → 扣分项细化（图表无编号单位、选择性展示数据、讨论与结论矛盾）、
    各维度权重（数据 30% / 分析 20% / 设计 20% / 格式 20% / 语言 10%）

## 图表与编排（国家标准）

- GB/T 7713.2—2022《学术论文编写规则》（国家标准全文公开系统）
  https://openstd.samr.gov.cn/bzgk/gb/newGbInfo?hcno=0B963916637B8F34B295FCF4A51A1BE5
  → 5.4 插图：图题居中置于图下方、编号与题名空一个汉字、坐标标目「量/单位」、
    插图紧置首次提及处（先见文字后见图）
  → 5.5 表格：表题置于表格顶线上方、表头不得用斜线、空白/—/0 的区分
  → 5.6/5.7 数字与数学式规范
- 同标准的期刊转载版本（便于 grep 条文）
  https://journals.caf.ac.cn/zglyyjyqkw-upload/news/sjzttx/2024412183429668.pdf

## 不确定度与有效数字

- 《大学物理》实验数据处理讲义（常州工学院）
  https://phylab.czjtu.edu.cn/__local/C/37/16/91E8F7B664F0E511597A3D75145_6BC2AE52_4FE15.pdf
  → A 类 uA=s/√n、B 类 uB=Δ仪、合成 Ux=√(uA²+uB²)、
    不确定度只进不舍、结果末位对齐
- 测量不确定度评定与表示的教学整理（A/B 类、包含因子 k=2、有效数字对齐）
  https://www.moseleytw.com/post/high-school-physics-elective-uncertainty-significant-figures-and-practice
- 误差预算与误差传播（加减/乘除/幂函数的合成规则）
  https://qctkxj.org.cn/news/893.html

## 工程类报告的经验性结论

- Engineering Lab Report 写作指南（Discussion 占 30–40%、误差分析要量化、
  图表无单位扣 5–10%）
  https://www.liuxueshengfudao.com/blog/engineering-lab-report-guide/
- 理工科实验报告常见红线（禁用「人为误差」万能句、结论必须回应目的、
  图表题位置）
  https://tsight.io/articles/17846003?lang=zh

## 本项目内部依据（不公开）

- 学院封面与格式要求：`三江学院机电学院实验报告 封面 及格式要求.docx`
- 已交付范例：`输出/自动控制实验/自动控制原理实验报告.pdf`（24 页，四实验合并）
- 踩坑记录：`references/pitfalls.md`（30 条，全部来自真实返工）
