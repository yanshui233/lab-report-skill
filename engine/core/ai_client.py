# -*- coding: utf-8 -*-
"""
AI 客户端封装
- DeepSeek Flash（deepseek-flash）：文本生成 + 图片识别（多模态）
- 千问 DashScope qwen3-vl-plus：图片识别备用
- 硅基流动：保留备用

注意：deepseek-v4-pro 不支持图片输入（调用会返回空正文，finish_reason=length），
所以识图默认走 deepseek-flash，失败再回退千问。
"""

import re

from openai import OpenAI

# 模型看不到图片时的委婉拒绝。有的模型不报错、直接回一句「我无法查看该图片」，
# 如果当成识别结果塞进报告，就成了「图里写着：无法查看该图片」。必须识别出来。
_VISION_REFUSAL = re.compile(
    r'(无法看到?|无法查看|无法识别|看不到|无法读取)[^。；\n]{0,12}(图片|图像|照片|截图)'
    r'|unsupported image|can\'?t (see|view|read) (the )?image|cannot (see|view|read) (the )?image'
    r'|unable to (see|view) (the )?image',
    re.I,
)


class AIClient:
    """统一的 AI 客户端"""

    def __init__(self):
        self.deepseek_api_key = ""
        self.deepseek_model = "deepseek-flash"
        self.silicon_api_key = ""
        self.silicon_model = "Qwen/Qwen-VL-Chat"
        self.qwen_api_key = ""
        self.qwen_model = "qwen3-vl-plus"

        # 推理型模型会先输出 reasoning_content 再输出正文，
        # 8192 经常被思考过程耗尽导致正文为空，这里给足预算。
        self.max_tokens = 16384
        self.fallback_models = ["deepseek-chat"]

        # 识图优先用 DeepSeek（flash 支持图片），不行再回退千问
        self.vision_via_deepseek = True

        self._deepseek_client = None
        self._silicon_client = None
        self._qwen_client = None

    def set_max_tokens(self, n: int):
        if n and int(n) > 0:
            self.max_tokens = int(n)

    # =========== 配置 ===========
    def set_deepseek_key(self, key: str):
        self.deepseek_api_key = key
        self._deepseek_client = None

    def set_silicon_key(self, key: str):
        self.silicon_api_key = key
        self._silicon_client = None

    def set_qwen_key(self, key: str):
        self.qwen_api_key = key
        self._qwen_client = None

    def set_silicon_model(self, model: str):
        self.silicon_model = model

    def set_qwen_model(self, model: str):
        self.qwen_model = model

    def set_deepseek_model(self, model: str):
        self.deepseek_model = model

    def set_vision_via_deepseek(self, on: bool):
        """识图是否优先走 DeepSeek（deepseek-flash 支持图片输入）。"""
        self.vision_via_deepseek = bool(on)

    def is_deepseek_ready(self) -> bool:
        return bool(self.deepseek_api_key)

    def is_qwen_ready(self) -> bool:
        return bool(self.qwen_api_key)

    def is_silicon_ready(self) -> bool:
        return bool(self.silicon_api_key)

    def can_describe_image(self) -> bool:
        """当前配置下有没有能识图的模型。"""
        return bool(self.qwen_api_key) or (self.vision_via_deepseek and bool(self.deepseek_api_key))

    # =========== 内部客户端 ===========
    def _get_deepseek(self) -> OpenAI:
        if self._deepseek_client is None:
            self._deepseek_client = OpenAI(
                api_key=self.deepseek_api_key,
                base_url="https://api.deepseek.com/v1",
            )
        return self._deepseek_client

    def _get_silicon(self) -> OpenAI:
        if self._silicon_client is None:
            self._silicon_client = OpenAI(
                api_key=self.silicon_api_key,
                base_url="https://api.siliconflow.cn/v1",
            )
        return self._silicon_client

    def _get_qwen(self) -> OpenAI:
        if self._qwen_client is None:
            self._qwen_client = OpenAI(
                api_key=self.qwen_api_key,
                base_url="https://dashscope.aliyuncs.com/compatible-mode/v1",
            )
        return self._qwen_client

    # =========== DeepSeek 文本聊天 ===========
    def chat(self, messages, system_prompt="", model=None, stream=False, max_tokens=None):
        model = model or self.deepseek_model
        max_tokens = max_tokens or self.max_tokens
        full = []
        if system_prompt:
            full.append({"role": "system", "content": system_prompt})
        full.extend(messages)
        client = self._get_deepseek()
        if stream:
            return self._chat_stream(client, model, full, max_tokens)
        return self._chat_once(client, model, full, max_tokens)

    @staticmethod
    def _delta_content(delta):
        """只取正文；reasoning_content 是思考过程，不进正文。"""
        if delta is None:
            return None
        return getattr(delta, "content", None)

    def _chat_once(self, client, model, messages, max_tokens):
        resp = client.chat.completions.create(
            model=model, messages=messages, temperature=0.7, max_tokens=max_tokens
        )
        return resp.choices[0].message.content or ""

    def _chat_stream(self, client, model, messages, max_tokens=16384, max_continue=2):
        """
        流式生成，并处理两种真实故障：
        1) 推理模型把 token 全用在思考上 → 正文为空：降到非流式重试，再退到备用模型；
        2) finish_reason == 'length' → 自动续写，避免报告被半截截断。
        """
        messages = list(messages)
        produced = ""

        for round_idx in range(max_continue + 1):
            resp = client.chat.completions.create(
                model=model, messages=messages, temperature=0.7,
                max_tokens=max_tokens, stream=True,
            )
            round_text = []
            finish = None
            for chunk in resp:
                if not chunk.choices:
                    continue
                choice = chunk.choices[0]
                if choice.finish_reason:
                    finish = choice.finish_reason
                text = self._delta_content(choice.delta)
                if text:
                    round_text.append(text)
                    produced += text
                    yield text

            got = "".join(round_text)

            # ── 正文完全为空：换策略重试 ──
            if not got:
                text = ""
                try:
                    text = self._chat_once(client, model, messages, max(max_tokens, 32768))
                except Exception:
                    text = ""
                if not text:
                    for fb in self.fallback_models:
                        if fb == model:
                            continue
                        try:
                            text = self._chat_once(client, fb, messages, max_tokens)
                            if text:
                                break
                        except Exception:
                            continue
                if text:
                    produced += text
                    # 非流式结果分批吐给界面，保持"逐字出现"的体验
                    for i in range(0, len(text), 200):
                        yield text[i:i + 200]
                return

            # ── 被长度上限截断：自动续写 ──
            if finish != "length" or round_idx >= max_continue:
                return
            messages = messages + [
                {"role": "assistant", "content": produced},
                {"role": "user",
                 "content": "继续输出剩余内容。直接接着上面的正文往下写，不要重复已有内容，不要重新开头，不要写任何说明性文字。"},
            ]

    # =========== 图片识别 ===========
    @staticmethod
    def _vision_call(client, model, data_url, question, max_tokens=8192):
        """统一的多模态调用：OpenAI 兼容格式的 image_url。

        注意：deepseek-flash 的 max_tokens 里包含思考用的 token
        （usage.completion_tokens_details.reasoning_tokens），
        预算给小了会出现「思考用光额度、正文为空」，所以起点给 8192。
        """
        messages = [{
            "role": "user",
            "content": [
                {"type": "text", "text": question},
                {"type": "image_url", "image_url": {"url": data_url}},
            ],
        }]
        resp = client.chat.completions.create(
            model=model, messages=messages, max_tokens=max_tokens,
        )
        txt = resp.choices[0].message.content or ""
        finish = resp.choices[0].finish_reason
        if not txt.strip() and finish == "length" and max_tokens < 16384:
            # 思考把额度烧完了，正文一个字没剩：加预算重试一次
            resp = client.chat.completions.create(
                model=model, messages=messages, max_tokens=16384,
            )
            txt = resp.choices[0].message.content or ""
        return txt

    def describe_image(self, image_path, question="请详细描述这张图片的内容，提取其中的文字、数据、图表等信息。"):
        import base64
        with open(image_path, "rb") as f:
            image_data = base64.b64encode(f.read()).decode("utf-8")
        ext = image_path.rsplit(".", 1)[-1].lower()
        mime_map = {"jpg": "image/jpeg", "jpeg": "image/jpeg", "png": "image/png", "webp": "image/webp", "bmp": "image/bmp"}
        mime_type = mime_map.get(ext, "image/jpeg")
        data_url = f"data:{mime_type};base64,{image_data}"

        errors = []

        # 1) DeepSeek 多模态（deepseek-flash）
        #    有些模型（如 v4-pro）收到图片不报错：要么只回空正文，
        #    要么客客气气回一句「我无法查看该图片」。两种都算失败，继续走下一个后端。
        if self.vision_via_deepseek and self.deepseek_api_key:
            try:
                txt = self._vision_call(self._get_deepseek(), self.deepseek_model,
                                        data_url, question)
                if txt.strip() and not _VISION_REFUSAL.search(txt):
                    return txt
                errors.append(f"{self.deepseek_model}: 没读到图片内容（该模型可能不支持识图）")
            except Exception as e:
                errors.append(f"{self.deepseek_model}: {e}")

        # 2) 千问 DashScope
        if self.qwen_api_key:
            try:
                txt = self._vision_call(self._get_qwen(), self.qwen_model,
                                        data_url, question)
                if txt.strip():
                    return txt
                errors.append(f"{self.qwen_model}: 返回空内容")
            except Exception as e:
                errors.append(f"{self.qwen_model}: {e}")

        raise RuntimeError("图片识别失败：" + "；".join(errors or ["未配置可识图的模型"]))

    # =========== 便捷方法 ===========
    TEMPLATES = {
        "课程设计": (
            "你必须按以下章节结构生成完整的课程设计报告，不要先列大纲再确认，直接生成全部内容：\n"
            "第1章 发电厂和主变压器选择（包括原始数据汇总、发电机选型、升压变压器选型）\n"
            "第2章 无功平衡与电容补偿（包括负荷无功功率计算、无功平衡方案、电容补偿容量）\n"
            "第3章 主变压器与电气主接线设计（包括主变压器选型、主接线方案、线路截面选择、接线图）\n"
            "第4章 潮流计算（包括线路参数计算、潮流分布、网损计算）\n"
            "第5章 短路电流计算（包括基准值选取、等效电路、各母线三相/单相短路计算）\n"
            "第6章 主要设备选择与校验（包括断路器、电流互感器、母线选型）\n"
            "第7章 收获和体会"
        ),
        "实验报告": (
            "你必须按以下结构生成完整的实验报告，不要先列大纲再确认，直接生成全部内容：\n"
            "一、实验目的\n"
            "二、实验原理（每个物理量先给定义式，再给代入式，公式用 [FORMULA] 块）\n"
            "三、实验设备与材料（用表格列出序号、设备名称、型号规格、数量）\n"
            "四、实验步骤（用流程图 + 分步文字说明）\n"
            "五、数据处理（原始数据表格 + 最小二乘法求斜率截距 + 拟合方程 + 曲线图）\n"
            "六、结果分析与误差讨论（误差公式、相对误差计算、误差来源逐条分析、与理论值对比）\n"
            "七、结论（分条给出可量化的结论）"
        ),
        "论文": (
            "你必须按以下结构生成完整的论文，不要先列大纲再确认，直接生成全部内容：\n"
            "摘要\n"
            "1. 引言\n"
            "2. 相关工作\n"
            "3. 方法\n"
            "4. 实验与分析\n"
            "5. 结论\n"
            "参考文献"
        ),
        "自定义": "你可以根据用户要求和上传的模板自由组织内容，但要直接生成完整内容，不要先列大纲再确认。",
    }

    FIGURE_GUIDE = (
        "\n\n## 图表要求（必须严格遵守，这是排版程序能自动出图的关键）##\n"
        "凡是实验数据、测量结果、计算对比，都要先用 [TABLE_xxx] 输出数据表格，\n"
        "然后紧接一个图表块，把同一组数据画成图。图表块格式如下（每行一项，竖线分隔）：\n"
        "\n"
        "[CHART_LINE]\n"
        "标题 | 伏安特性曲线\n"
        "X轴 | 电流 I / A\n"
        "Y轴 | 电压 U / V\n"
        "系列 | 实测值, 理论值\n"
        "0.10 | 1.02 | 1.00\n"
        "0.20 | 2.05 | 2.01\n"
        "0.30 | 3.08 | 3.02\n"
        "图注 | 图5-1 伏安特性曲线\n"
        "\n"
        "可选图表类型，按数据特点选择：\n"
        "CHART_LINE    连续变量随另一变量变化（频率-损耗、温度-电阻、时间-电压）\n"
        "CHART_SCATTER 散点 + 线性拟合（需要求斜率截距时，额外写一行：拟合 | 是；"
        "只写实测数据一列，不要再自己列一列『拟合值』，拟合线和方程由程序算）\n"
        "CHART_BAR     不同对象之间的数值对比（各测点误差、各组效率）\n"
        "CHART_PIE     构成占比（损耗构成、误差来源占比）\n"
        "CHART_ERRORBAR 带误差范围的测量值（写成 12.3±0.2 会自动识别误差）\n"
        "FIGURE_FLOW   实验步骤/算法流程图，一行一个步骤，不要竖线\n"
        "FIGURE_BLOCK  系统组成框图，一行内用竖线分隔各环节\n"
        "\n"
        "图表硬性规则：\n"
        "1) 数据行必须是具体数字，禁止写『略』『同上』『…』或保留占位符；\n"
        "2) 每个图至少 3 组数据行，数据行数不超过 12 行；\n"
        "3) 图注以『图』开头并带编号，如『图5-1 伏安特性曲线』；表注以『表』开头；\n"
        "4) 图表块前后各留一个空行；\n"
        "5) 数值必须与前面的表格完全一致，不要另编一套数据；\n"
        "6) 每个表格和图表都要自带编号（写成『表5-1 …』『图5-1 …』这种章号-序号），"
        "正文引用时用同一个编号；漏写编号时程序会兜底编号，就可能与正文对不上。\n"
    )

    FORMULA_GUIDE = (
        "\n\n## 公式与推导要求（排版程序依赖这些标记，必须遵守）##\n"
        "凡是要展示的公式，都单独占一行，用 [FORMULA] 开头写 LaTeX，例如：\n"
        "[FORMULA] R_x=\\frac{U}{I}\n"
        "写法规则：\n"
        "1) [FORMULA] 后面直接跟公式本体，不要加 $、$$ 或 \\begin{equation}；\n"
        "2) 分式写 \\frac{分子}{分母}，下标写 R_{x1}，乘号写 \\times，百分号写 \\%，单位写 \\ \\mathrm{\\Omega}；\n"
        "3) 一行只写一个等式，公式编号由程序统一编排，不要自己写（1）\n"
        "4) 正文里提到符号时用行内写法 $R_x$，程序会转成正式排版；\n"
        "5) 公式里的中文字（如 R_{测}）无法排版，请改用下标字母 R_{m}。\n"
        "6) 正文叙述里不要出现 \\\\sum、\\\\times、sum、times 这类英文命令，"
        "求和直接写 Σ，例如「Σp=1.50、ΣI=22.39」；要展示推导过程就用 [FORMULA]。\n"
        "\n推导链必须写全四步，缺一步都算不合格：\n"
        "第 1 步 原始公式；第 2 步 说明代入了哪几个测量值；"
        "第 3 步 代入后的数值算式；第 4 步 结果 + 相对误差。\n"
        "范例（照这个写法来）：\n"
        "[FORMULA] R_x=\\frac{U}{I}\n"
        "取第 3 组数据 U=3.00\\ \\mathrm{V}、I=14.45\\ \\mathrm{mA}，代入上式得\n"
        "[FORMULA] R_x=\\frac{3.00}{14.45\\times10^{-3}}=207.6\\ \\Omega\n"
        "与标称值 200 Ω 相比，相对误差为\n"
        "[FORMULA] U_r=\\left|\\frac{207.6-200}{200}\\right|\\times100\\%=3.8\\%\n"
        "\n数据处理要求：\n"
        "1) 数据表第一列写序号，最后一列写由原始数据算出的结果（如 R/Ω），中间是测量量；\n"
        "2) 有两列成对测量值时，用最小二乘法求斜率与截距：先写出公式，再列出 n、Σx、Σy、Σxy、Σx² 的数值，最后给拟合方程与相关系数 R²；\n"
        "3) 每个结果的有效数字要与仪器精度一致，不要写 207.62384 这种假精度。\n"
    )

    def generate_content(self, task_description, history=None, stream=False, template="课程设计"):
        # 复制历史，避免污染调用方的会话列表（原实现会重复追加用户消息）
        messages = list(history) if history else []
        messages.append({"role": "user", "content": task_description})

        chapter_guide = self.TEMPLATES.get(template, self.TEMPLATES["自定义"])

        system_prompt = (
            "你是一个作业生成助手，专门帮学生生成课程设计、实验报告、论文等内容。"
            "你需要用中文回复，内容要详细、专业、格式规范。"
            "如果用户提供了数据和题目，你需要按学术规范组织内容。"
            "重要：直接生成完整的报告内容，不要先列大纲等用户确认。从头到尾一次性生成全部章节。"
            "\n\n## 格式要求 ##\n"
            "你不要使用 * (星号)、- (短横线)、# (井号) 等符号作为列表标记。"
            "列出内容时直接换行，使用数字 1. 2. 3.，不要用 * 开头。"
            "人类手写只用数字编号或者圆圈编号①②③。"
            "公式必须单独起一行，用 [FORMULA] 开头的 LaTeX 块输出（见下方公式要求），"
            "不要用 $ 包整段文字，也不要把公式混在句子里。"
            "\n\n## 章节结构要求 ##\n"
            + chapter_guide +
            "\n\n## 表格格式要求（必须严格遵守）##\n"
            "当你需要展示结构化数据时，必须使用以下精确格式，缺一不可：\n"
            "[TABLE_CHAPTERNAME]\n"
            "列1标题 | 列2标题 | 列3标题\n"
            "数据1 | 数据2 | 数据3\n"
            "规则：1) 表格前必须有一行 [TABLE_xxx] 标签（xxx用PURPOSE、PRINCIPLE、EQUIPMENT、STEPS、RESULTS、ANALYSIS、CONCLUSION之一）；2) 紧接着是竖线分隔的表头行；3) 再紧接着是竖线分隔的数据行；4) 表格后面空一行再接正文。"
            "错误示例（禁止）：列1标题 | 列2标题 （缺少[TABLE_xxx]标签）。\n"
            "正确示例：先写一段文字说明，然后\n[TABLE_PURPOSE]\n设备 | 型号 | 额定容量\nG1 | QFSN-6-2 | 6MW\n（然后再继续正文）。"
            + self.FIGURE_GUIDE
            + self.FORMULA_GUIDE
        )
        return self.chat(messages, system_prompt=system_prompt, model=self.deepseek_model, stream=stream)
