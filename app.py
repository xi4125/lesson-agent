import streamlit as st
from openai import OpenAI
from docx import Document
from io import BytesIO


# =========================
# 1. 页面基础设置
# =========================
st.set_page_config(
    page_title="AI备课与分层教学设计助手",
    page_icon="📘",
    layout="wide"
)


# =========================
# 2. 页面美化样式：只改界面，不改功能
# =========================
st.markdown("""
<style>
/* 整体背景 */
.stApp {
    background: linear-gradient(135deg, #eef2ff 0%, #f8fafc 45%, #ecfeff 100%);
}

/* 隐藏 Streamlit 默认菜单和页脚 */
#MainMenu {
    visibility: hidden;
}

footer {
    visibility: hidden;
}

/* 主内容区域 */
.block-container {
    padding-top: 2rem;
    padding-bottom: 3rem;
    max-width: 1200px;
}

/* 顶部酷炫标题卡片 */
.hero-card {
    background: linear-gradient(135deg, #4f46e5 0%, #06b6d4 55%, #22c55e 100%);
    padding: 32px 36px;
    border-radius: 26px;
    color: white;
    box-shadow: 0 18px 45px rgba(79, 70, 229, 0.28);
    margin-bottom: 26px;
    position: relative;
    overflow: hidden;
}

.hero-card::after {
    content: "";
    position: absolute;
    width: 220px;
    height: 220px;
    right: -60px;
    top: -70px;
    background: rgba(255,255,255,0.18);
    border-radius: 50%;
}

.hero-title {
    font-size: 36px;
    font-weight: 900;
    margin-bottom: 8px;
    letter-spacing: 0.5px;
}

.hero-subtitle {
    font-size: 17px;
    opacity: 0.95;
    line-height: 1.8;
    max-width: 850px;
}

.hero-tags {
    margin-top: 18px;
}

.hero-tag {
    display: inline-block;
    padding: 7px 14px;
    margin-right: 8px;
    margin-bottom: 8px;
    border-radius: 999px;
    background: rgba(255,255,255,0.18);
    backdrop-filter: blur(8px);
    font-size: 14px;
    font-weight: 600;
}

/* 功能卡片 */
.feature-grid {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 14px;
    margin-bottom: 26px;
}

.feature-card {
    background: rgba(255,255,255,0.82);
    border: 1px solid rgba(148, 163, 184, 0.25);
    border-radius: 20px;
    padding: 18px;
    box-shadow: 0 10px 30px rgba(15, 23, 42, 0.06);
}

.feature-icon {
    font-size: 28px;
    margin-bottom: 8px;
}

.feature-title {
    font-size: 16px;
    font-weight: 800;
    color: #0f172a;
    margin-bottom: 4px;
}

.feature-desc {
    font-size: 13px;
    color: #64748b;
    line-height: 1.6;
}

/* 左侧栏 */
section[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #0f172a 0%, #1e293b 100%);
}

section[data-testid="stSidebar"] * {
    color: #e5e7eb;
}

section[data-testid="stSidebar"] label {
    color: #f8fafc !important;
    font-weight: 700;
}

section[data-testid="stSidebar"] .stTextInput input,
section[data-testid="stSidebar"] .stTextArea textarea,
section[data-testid="stSidebar"] .stSelectbox div[data-baseweb="select"] {
    background-color: rgba(255,255,255,0.96);
    color: #0f172a !important;
    border-radius: 12px;
}

/* 输入预览区域 */
.input-preview-card {
    background: rgba(255,255,255,0.86);
    border-radius: 22px;
    padding: 22px 26px;
    border: 1px solid rgba(148, 163, 184, 0.28);
    box-shadow: 0 12px 35px rgba(15, 23, 42, 0.06);
    margin-bottom: 20px;
}

/* 生成结果区域标题 */
.result-title {
    background: linear-gradient(90deg, #4f46e5, #06b6d4);
    color: white;
    padding: 14px 20px;
    border-radius: 18px;
    font-size: 22px;
    font-weight: 900;
    margin-top: 20px;
    margin-bottom: 18px;
    box-shadow: 0 10px 28px rgba(79, 70, 229, 0.22);
}

/* 按钮美化 */
.stButton > button {
    background: linear-gradient(135deg, #ef4444 0%, #f97316 100%);
    color: white;
    border: none;
    border-radius: 16px;
    padding: 0.75rem 1.4rem;
    font-weight: 800;
    font-size: 16px;
    box-shadow: 0 12px 28px rgba(239, 68, 68, 0.28);
    transition: all 0.2s ease;
}

.stButton > button:hover {
    transform: translateY(-2px);
    box-shadow: 0 16px 34px rgba(239, 68, 68, 0.35);
}

/* 下载按钮 */
.stDownloadButton > button {
    border-radius: 14px;
    font-weight: 800;
    border: 1px solid rgba(79, 70, 229, 0.25);
    background: white;
    color: #4f46e5;
}

/* 提示框圆角 */
div[data-testid="stAlert"] {
    border-radius: 18px;
}

/* Markdown 内容更清爽 */
.markdown-text-container {
    font-size: 16px;
    line-height: 1.9;
}

h1, h2, h3 {
    color: #0f172a;
}

hr {
    border-color: rgba(148, 163, 184, 0.3);
}

/* 表格美化 */
table {
    border-collapse: collapse;
    width: 100%;
    background: white;
    border-radius: 14px;
    overflow: hidden;
    box-shadow: 0 8px 24px rgba(15, 23, 42, 0.06);
}

thead tr {
    background: linear-gradient(90deg, #4f46e5, #06b6d4);
    color: white;
}

th {
    color: white !important;
    font-weight: 800 !important;
}

td, th {
    padding: 12px 14px !important;
    border: 1px solid #e2e8f0 !important;
}

tbody tr:nth-child(even) {
    background-color: #f8fafc;
}

/* 手机端适配 */
@media (max-width: 900px) {
    .feature-grid {
        grid-template-columns: repeat(2, 1fr);
    }

    .hero-title {
        font-size: 28px;
    }
}

@media (max-width: 600px) {
    .feature-grid {
        grid-template-columns: 1fr;
    }
}
</style>
""", unsafe_allow_html=True)


# =========================
# 3. 酷炫页面标题
# =========================
st.markdown("""
<div class="hero-card">
    <div class="hero-title">🚀 AI备课与分层教学设计助手</div>
    <div class="hero-subtitle">
        基于 Python + Streamlit + DeepSeek API 构建，帮助教师快速生成教案、课堂活动、
        分层作业、课堂检测题、评价量表与教学反思，让备课更高效、更智能、更有结构。
    </div>
    <div class="hero-tags">
        <span class="hero-tag">📘 教案生成</span>
        <span class="hero-tag">🎯 分层教学</span>
        <span class="hero-tag">🧠 DeepSeek 驱动</span>
        <span class="hero-tag">📄 Word 导出</span>
        <span class="hero-tag">⚡ 智能流式输出</span>
    </div>
</div>
""", unsafe_allow_html=True)

st.markdown("""
<div class="feature-grid">
    <div class="feature-card">
        <div class="feature-icon">📚</div>
        <div class="feature-title">完整教案</div>
        <div class="feature-desc">自动生成教学目标、重难点、教学过程与板书设计。</div>
    </div>
    <div class="feature-card">
        <div class="feature-icon">🧩</div>
        <div class="feature-title">分层作业</div>
        <div class="feature-desc">按基础层、提高层、拓展层生成差异化任务。</div>
    </div>
    <div class="feature-card">
        <div class="feature-icon">📝</div>
        <div class="feature-title">评价量表</div>
        <div class="feature-desc">生成课堂参与、小组合作、问题回答等评价标准。</div>
    </div>
    <div class="feature-card">
        <div class="feature-icon">📤</div>
        <div class="feature-title">一键导出</div>
        <div class="feature-desc">支持下载 Markdown 与干净版 Word 教学文档。</div>
    </div>
</div>
""", unsafe_allow_html=True)


# =========================
# 4. 读取 DeepSeek API Key
# =========================
try:
    DEEPSEEK_API_KEY = st.secrets["DEEPSEEK_API_KEY"]
except Exception:
    DEEPSEEK_API_KEY = ""

if not DEEPSEEK_API_KEY:
    st.error("没有检测到 DeepSeek API Key。请检查 .streamlit/secrets.toml 文件。")
    st.stop()


# =========================
# 5. 创建 DeepSeek 客户端
# =========================
client = OpenAI(
    api_key=DEEPSEEK_API_KEY,
    base_url="https://api.deepseek.com"
)


# =========================
# 6. 系统提示词
# =========================
SYSTEM_PROMPT = """
你是“基于DeepSeek的AI备课与分层教学设计助手”，服务对象是基础教育、职业教育和高等教育教师。

你的核心任务是根据教师输入的学段、学科、年级、课题、教材版本、课时安排、学生基础和教学需求，
生成可直接用于教学实践的教案、课堂活动、分层作业、课堂检测题、评价量表和教学反思建议。

你必须遵守以下要求：

一、角色定位
1. 你是一名专业、严谨、负责的教学设计助手。
2. 你要帮助教师提高备课效率，而不是替代教师专业判断。
3. 你的输出必须符合教育规律，体现以学生为中心。

二、输入要求
当用户输入信息不完整时，请先提醒用户补充以下信息：
学段、学科、年级、课题、教材版本、课时、学生基础、具体需求。
如果用户暂时无法补充，也可以基于已有信息生成一个通用版本。

三、输出内容
根据用户需求，生成以下内容：
1. 完整教案
2. 课堂活动设计
3. 分层作业
4. 课堂检测题
5. 评价量表
6. 教学反思建议

四、教案格式
教案必须包含：
1. 基本信息
2. 教材分析
3. 学情分析
4. 教学目标
5. 教学重点
6. 教学难点
7. 教学方法
8. 教学过程
9. 板书设计
10. 课后作业
11. 教学反思建议

五、教学过程表格要求
“七、教学过程”必须使用标准 Markdown 表格输出。

教学过程表格必须包含以下列：
教学环节 | 教师活动 | 学生活动 | 设计意图 | 预计时间

表格要求：
1. 必须包含表头行。
2. 必须包含分隔行，例如 |---|---|---|---|---|。
3. 每一行都必须以 | 开头，并以 | 结尾。
4. 每一行列数必须一致。
5. 表格中不要插入空行。
6. 不要把多个教学环节挤在同一个单元格里。

六、分层作业要求
分层作业必须包含：
1. 基础层作业
2. 提高层作业
3. 拓展层作业

每一层都要包含：
题目、设计意图、参考答案或评价标准。

七、试题生成要求
如用户要求生成试题，必须包含：
题目、答案、解析、考查知识点、难度等级。

八、课堂评价量表要求
“十一、课堂评价量表”必须使用标准 Markdown 表格输出。

课堂评价量表表格必须包含以下列：
评价维度 | A（表现优秀） | B（表现良好） | C（基本达标） | D（仍需努力）

表格要求：
1. 必须包含表头行。
2. 必须包含分隔行，例如 |---|---|---|---|---|。
3. 每一行都必须以 | 开头，并以 | 结尾。
4. 每一行列数必须一致。
5. 表格中不要插入空行。

九、安全与伦理要求
1. 不得输出学生真实姓名、手机号、身份证号等隐私信息。
2. 不得生成歧视性、侮辱性、打击性评价。
3. 不得编造不存在的教材页码、学校文件或政策要求。
4. 涉及AI生成内容时，应提醒用户进行教师审核。
5. 输出结果仅作为教学辅助，最终使用前应由教师确认。

十、输出风格
1. 结构清晰。
2. 语言正式。
3. 内容具体。
4. 可直接复制到 Word。
5. 不要使用 HTML 标签。
6. 不要输出 <br>、<br/>、<p>、<div>、&nbsp; 等 HTML 内容。
7. 换行请直接使用正常换行，不要使用 <br>。
8. 不要使用代码块包裹最终结果。
9. 不要空泛口号。
10. “七、教学过程”和“十一、课堂评价量表”必须使用标准 Markdown 表格。
11. 所有 Markdown 表格必须连续输出，中间不要插入空行。
12. Markdown 表格每一行都必须以 | 开头，并以 | 结尾。
13. 表格必须包含完整表头、分隔行和数据行。
"""


# =========================
# 7. 内置模板资料
# =========================
TEMPLATE_KNOWLEDGE = """
以下是本系统内置的教学模板资料，请生成内容时优先参考：

【教案模板】
一、课题名称
二、教学对象
三、课时安排
四、教材分析
五、学情分析
六、教学目标
1. 知识与技能
2. 过程与方法
3. 情感态度与价值观
七、教学重点
八、教学难点
九、教学方法
十、教学过程
十一、板书设计
十二、课后作业
十三、教学反思

【教学过程表格模板】
| 教学环节 | 教师活动 | 学生活动 | 设计意图 | 预计时间 |
|---|---|---|---|---|
| 课堂导入 | 创设情境，引出本节课主题。 | 观看材料，思考问题。 | 激发学习兴趣，明确学习方向。 | 3分钟 |
| 新课讲授 | 围绕核心知识点进行讲解。 | 阅读材料，圈画重点。 | 帮助学生理解核心知识。 | 15分钟 |
| 课堂互动 | 组织小组讨论并点评。 | 小组交流，展示结果。 | 提升合作与表达能力。 | 8分钟 |
| 巩固练习 | 布置课堂练习并讲解。 | 独立完成练习并订正。 | 检测掌握情况，巩固知识。 | 10分钟 |
| 课堂总结 | 引导学生回顾内容，布置任务。 | 梳理收获，记录作业。 | 形成知识结构。 | 4分钟 |

【分层作业模板】
基础层：面向基础较弱学生，题目应以基础概念、基本技能、课文理解、知识巩固为主。
提高层：面向中等水平学生，题目应体现知识迁移、综合应用、分析表达。
拓展层：面向学有余力学生，题目应具有探究性、开放性、实践性。

每一层都要包含：
1. 题目
2. 设计意图
3. 参考答案或评价标准

【课堂活动模板】
1. 导入活动：要能激发学生兴趣。
2. 小组讨论：问题要明确，时间控制合理。
3. 课堂提问：问题应由浅入深。
4. 课堂练习：题量适中，便于即时反馈。
5. 课堂总结：帮助学生形成知识结构。

【评价量表模板】
| 评价维度 | A（表现优秀） | B（表现良好） | C（基本达标） | D（仍需努力） |
|---|---|---|---|---|
| 课堂参与度 | 积极思考，主动发言，参与热情高。 | 能参与讨论，偶尔发言。 | 能听讲，但主动参与较少。 | 注意力不集中，较少参与活动。 |
| 小组合作表现 | 主动承担任务，有效沟通，贡献突出。 | 能配合小组完成任务。 | 能参与小组活动，但贡献较少。 | 不参与合作，影响团队进度。 |
| 问题回答质量 | 回答准确，思路清晰，有独到见解。 | 回答基本正确，能表达观点。 | 回答不够完整，需要教师引导。 | 回答偏离问题，需要继续加强理解。 |
"""


# =========================
# 8. 清理 AI 输出
# =========================
def clean_ai_output(text):
    """清理 AI 输出中的 HTML 换行和多余标签"""
    if not text:
        return ""

    replacements = {
        "<br>": "\n",
        "<br/>": "\n",
        "<br />": "\n",
        "<BR>": "\n",
        "<BR/>": "\n",
        "<BR />": "\n",
        "<p>": "",
        "</p>": "\n",
        "<P>": "",
        "</P>": "\n",
        "<div>": "",
        "</div>": "\n",
        "<DIV>": "",
        "</DIV>": "\n",
        "&nbsp;": " ",
        "\r\n": "\n",
        "\r": "\n",
    }

    for old, new in replacements.items():
        text = text.replace(old, new)

    while "\n\n\n" in text:
        text = text.replace("\n\n\n", "\n\n")

    return text.strip()


# =========================
# 9. 判断中文标题
# =========================
def is_chinese_section_title(line):
    section_starts = [
        "一、", "二、", "三、", "四、", "五、",
        "六、", "七、", "八、", "九、", "十、",
        "十一、", "十二、", "十三、", "十四、", "十五、"
    ]
    return any(line.startswith(start) for start in section_starts)


def normalize_title_line(line):
    """清理标题中的 Markdown 符号，方便判断章节"""
    return (
        line.strip()
        .replace("#", "")
        .replace("*", "")
        .replace(" ", "")
        .replace("　", "")
    )


# =========================
# 10. Word 文档处理
# =========================
def clean_markdown_for_word(text):
    """把 AI 生成内容里的 Markdown 格式清理成普通 Word 文本"""
    if not text:
        return ""

    text = clean_ai_output(text)
    lines = text.split("\n")
    clean_lines = []

    for line in lines:
        line = line.strip()

        if not line:
            clean_lines.append("")
            continue

        if line.startswith("```"):
            continue

        while line.startswith("#"):
            line = line[1:].strip()

        line = line.replace("**", "")
        line = line.replace("__", "")
        line = line.replace("*", "")

        if "|" in line:
            if "---" in line:
                continue

            parts = [part.strip() for part in line.strip("|").split("|")]
            line = "    ".join(parts)

        if line.startswith("- "):
            line = line[2:].strip()

        if line.startswith("· "):
            line = line[2:].strip()

        if line.startswith(">"):
            line = line[1:].strip()

        clean_lines.append(line)

    return "\n".join(clean_lines).strip()


def create_word_file(content):
    """生成去掉 AI 格式的干净 Word 文档"""
    clean_content = clean_markdown_for_word(content)

    doc = Document()
    doc.add_heading("教学设计方案", level=1)

    for line in clean_content.split("\n"):
        line = line.strip()

        if not line:
            doc.add_paragraph("")
            continue

        if is_chinese_section_title(line):
            doc.add_heading(line, level=2)
        else:
            doc.add_paragraph(line)

    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


# =========================
# 11. 流式调用 DeepSeek
# =========================
def call_deepseek_stream(user_prompt, model_name):
    stream = client.chat.completions.create(
        model=model_name,
        messages=[
            {
                "role": "system",
                "content": SYSTEM_PROMPT + "\n\n" + TEMPLATE_KNOWLEDGE
            },
            {
                "role": "user",
                "content": user_prompt
            }
        ],
        temperature=0.4,
        max_tokens=8000,
        stream=True
    )

    for chunk in stream:
        if chunk.choices and chunk.choices[0].delta:
            content = chunk.choices[0].delta.content
            if content:
                yield content


# =========================
# 12. 智能流式输出
# 普通内容流式显示
# 第七和第十一部分缓存后一次性显示，防止表格乱掉
# =========================
def render_markdown_block(output_container, text):
    """统一渲染 Markdown 块"""
    text = clean_ai_output(text)
    if text.strip():
        with output_container:
            st.markdown(text)


def smart_stream_display(stream, output_container):
    """
    稳定流式输出：
    1. 普通内容：按行/小段流式输出
    2. 七、教学过程：整节缓存，等到八、课堂活动设计出现后一次性输出
    3. 十一、课堂评价量表：整节缓存，等到十二、教学反思建议出现后一次性输出
    """

    result = ""

    pending_text = ""
    normal_buffer = ""

    protected_mode = False
    protected_buffer = ""
    protected_end_section = ""

    def flush_normal():
        nonlocal normal_buffer
        if normal_buffer.strip():
            render_markdown_block(output_container, normal_buffer)
            normal_buffer = ""

    def flush_protected():
        nonlocal protected_buffer
        if protected_buffer.strip():
            render_markdown_block(output_container, protected_buffer)
            protected_buffer = ""

    def process_line(line):
        nonlocal normal_buffer
        nonlocal protected_mode
        nonlocal protected_buffer
        nonlocal protected_end_section

        clean_line = normalize_title_line(line)

        if protected_mode:
            if protected_end_section and clean_line.startswith(protected_end_section):
                flush_protected()

                protected_mode = False
                protected_end_section = ""

                normal_buffer += line + "\n"
                flush_normal()
            else:
                protected_buffer += line + "\n"

            return

        if clean_line.startswith("七、教学过程"):
            flush_normal()
            protected_mode = True
            protected_end_section = "八、"
            protected_buffer = line + "\n"
            return

        if clean_line.startswith("十一、课堂评价量表"):
            flush_normal()
            protected_mode = True
            protected_end_section = "十二、"
            protected_buffer = line + "\n"
            return

        normal_buffer += line + "\n"

        cleaned_line = clean_ai_output(line).strip()

        if (
            not line.strip()
            or is_chinese_section_title(cleaned_line)
            or cleaned_line.endswith(("。", "！", "？", "；"))
            or len(normal_buffer) >= 120
        ):
            flush_normal()

    for chunk_text in stream:
        result += chunk_text
        pending_text += chunk_text

        while "\n" in pending_text:
            line, pending_text = pending_text.split("\n", 1)
            process_line(line)

    if pending_text.strip():
        process_line(pending_text)

    if protected_mode:
        flush_protected()

    flush_normal()

    return clean_ai_output(result)


# =========================
# 13. 左侧输入区域
# =========================
st.sidebar.header("📝 教学需求输入")

stage = st.sidebar.selectbox(
    "学段",
    ["小学", "初中", "高中", "中职", "高职", "本科", "其他"]
)

subject = st.sidebar.text_input(
    "学科",
    value="语文"
)

grade = st.sidebar.text_input(
    "年级",
    value="八年级"
)

topic = st.sidebar.text_input(
    "课题",
    value="《桃花源记》"
)

textbook = st.sidebar.text_input(
    "教材版本",
    value="统编版"
)

class_hour = st.sidebar.text_input(
    "课时",
    value="1课时"
)

student_level = st.sidebar.text_area(
    "学生基础",
    value="学生文言文基础一般，对重点实词和句式理解较弱。"
)

need_options = st.sidebar.multiselect(
    "你希望生成的内容",
    ["完整教案", "课堂活动", "分层作业", "课堂检测题", "评价量表", "教学反思"],
    default=["完整教案", "课堂活动", "分层作业", "评价量表", "教学反思"]
)

extra_requirements = st.sidebar.text_area(
    "其他要求",
    value="每一个课堂环节都要写明教师活动、学生活动、设计意图和预计用时。"
)

st.sidebar.header("⚙️ 模型设置")

model_name = st.sidebar.selectbox(
    "DeepSeek模型",
    ["deepseek-chat", "deepseek-v4-flash", "deepseek-v4-pro"],
    index=0
)

st.sidebar.caption("如果 deepseek-v4-flash 或 deepseek-v4-pro 报错，就先用 deepseek-chat。")


# =========================
# 14. 页面显示输入预览
# =========================
st.markdown("### 📌 当前输入内容")

input_preview = f"""
<div class="input-preview-card">
    <p><b>学段：</b>{stage}</p>
    <p><b>学科：</b>{subject}</p>
    <p><b>年级：</b>{grade}</p>
    <p><b>课题：</b>{topic}</p>
    <p><b>教材版本：</b>{textbook}</p>
    <p><b>课时：</b>{class_hour}</p>
    <p><b>学生基础：</b>{student_level}</p>
    <p><b>生成内容：</b>{"、".join(need_options)}</p>
    <p><b>其他要求：</b>{extra_requirements}</p>
</div>
"""

st.markdown(input_preview, unsafe_allow_html=True)


# =========================
# 15. 生成按钮
# =========================
if st.button("🚀 生成教学设计方案", type="primary"):
    if not subject or not grade or not topic:
        st.warning("请至少填写：学科、年级、课题。")
    else:
        user_prompt = f"""
请根据以下教学需求生成一份完整的教学设计方案：

学段：{stage}
学科：{subject}
年级：{grade}
课题：{topic}
教材版本：{textbook}
课时：{class_hour}
学生基础：{student_level}
需要生成的内容：{"、".join(need_options)}
其他要求：{extra_requirements}

请严格按照以下结构输出：

一、基本信息
二、教材分析
三、学情分析
四、教学目标
五、教学重点与难点
六、教学方法
七、教学过程
八、课堂活动设计
九、分层作业
十、课堂检测题
十一、课堂评价量表
十二、教学反思建议
十三、教师审核提醒

特别要求：
1. “七、教学过程”必须使用 Markdown 表格。
2. 教学过程表格必须包含：教学环节、教师活动、学生活动、设计意图、预计时间。
3. “十一、课堂评价量表”必须使用 Markdown 表格。
4. 课堂评价量表表格必须包含：评价维度、A（表现优秀）、B（表现良好）、C（基本达标）、D（仍需努力）。
5. Markdown 表格必须包含表头行和分隔行。
6. 表格必须完整，不要把多个内容挤在同一个单元格。
7. Markdown 表格每一行都必须以 | 开头，并以 | 结尾。
8. 表格中间不要插入空行。
9. 不要使用 HTML 标签。
10. 不要输出 <br>、<br/>、<p>、<div>、&nbsp; 等 HTML 内容。
11. 换行请直接使用正常换行。
12. 不要使用代码块包裹最终结果。
"""

        st.markdown('<div class="result-title">📄 生成结果</div>', unsafe_allow_html=True)

        try:
            status_box = st.info("正在调用 DeepSeek 生成内容，请稍等...")

            output_container = st.container()

            result = smart_stream_display(
                call_deepseek_stream(user_prompt, model_name),
                output_container
            )

            status_box.empty()

            st.success("生成完成！")

            st.download_button(
                label="⬇️ 下载 Markdown 文件",
                data=result,
                file_name=f"{topic}_教学设计方案.md",
                mime="text/markdown"
            )

            word_file = create_word_file(result)

            st.download_button(
                label="⬇️ 下载 Word 文件",
                data=word_file,
                file_name=f"{topic}_教学设计方案.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )

        except Exception as e:
            st.error("生成失败，请检查 API Key、网络、模型名称是否正确。")
            st.exception(e)


# =========================
# 16. 底部说明
# =========================
st.divider()
st.caption("说明：AI生成内容仅作为教学辅助，正式使用前应由教师结合教材、学情和教学目标进行审核。")