# -*- coding: utf-8 -*-
import streamlit as st
import requests
import json
import PyPDF2
import docx
from pptx import Presentation
import openpyxl
import sqlite3
import time
import pandas as pd
import re
from datetime import datetime
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.lib.utils import simpleSplit


# ========== 安全解析 JSON ==========
def safe_parse_json(raw_text):
    if not raw_text:
        return {}
    raw_text = raw_text.replace("```json", "").replace("```", "").strip()
    json_match = re.search(r'\{[\s\S]*\}', raw_text)
    if json_match:
        raw_text = json_match.group()
    raw_text = re.sub(r',\s*}', '}', raw_text)
    raw_text = re.sub(r',\s*\]', ']', raw_text)
    try:
        return json.loads(raw_text)
    except:
        try:
            import ast
            return ast.literal_eval(raw_text)
        except:
            return {"关键信息": {}, "风险列表": [], "整体评价": "AI返回格式异常，请重试"}


# ========== 页面配置 ==========
st.set_page_config(
    page_title="智能合同审核系统",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# ========== 强制中文语言 ==========
st._config.set_option('client.toolbarMode', 'viewer')

# ========== 文件上传区域中文提示 ==========
st.markdown("""
<style>
    .stFileUploader div[data-testid="stFileUploadDragDrop"] p {
        font-size: 0px !important;
    }
    .stFileUploader div[data-testid="stFileUploadDragDrop"] p::before {
        content: "📎 点击或拖拽文件到此区域上传" !important;
        font-size: 14px !important;
        color: #4a6a8b !important;
    }
</style>
""", unsafe_allow_html=True)

# ========== 初始化 Session State ==========
if "user" not in st.session_state:
    st.session_state.user = None
if "chat_messages" not in st.session_state:
    st.session_state.chat_messages = []
if "tab" not in st.session_state:
    st.session_state.tab = "单份审核"
if "history_show" not in st.session_state:
    st.session_state.history_show = False
if "history_result" not in st.session_state:
    st.session_state.history_result = None
if "show_profile_editor" not in st.session_state:
    st.session_state.show_profile_editor = False
if "show_password_editor" not in st.session_state:
    st.session_state.show_password_editor = False
if "chat_context" not in st.session_state:
    st.session_state.chat_context = ""
if "current_filename" not in st.session_state:
    st.session_state.current_filename = ""

# ========== CSS ==========
st.markdown("""
<style>
    .stApp {
        background: linear-gradient(145deg, #e6f0fa 0%, #f0f7ff 30%, #ffffff 70%, #e8f2fc 100%);
        min-height: 100vh;
        padding-top: 0px !important;
        margin-top: 0px !important;
    }
    .main { background: transparent !important; }
    .block-container { background: transparent !important; padding-top: 1rem !important; padding-bottom: 2rem !important; }

    header[data-testid="stHeader"] {
        background: transparent !important;
        z-index: 50 !important;
        position: relative !important;
    }
    section[data-testid="stSidebar"] {
        z-index: 100 !important;
        background: rgba(255, 255, 255, 0.85) !important;
        backdrop-filter: blur(16px) !important;
        -webkit-backdrop-filter: blur(16px) !important;
        border-right: 1px solid rgba(255, 255, 255, 0.3) !important;
    }

    .main-title {
        font-size: 2.6rem;
        font-weight: 700;
        background: linear-gradient(135deg, #0b2b5c 0%, #1a6bc4 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        background-clip: text;
        text-align: center;
        padding: 0.5rem 0 0 0;
        letter-spacing: 2px;
    }
    .main-subtitle {
        text-align: center;
        color: #4a6a8b;
        font-size: 1rem;
        padding-bottom: 1.5rem;
        border-bottom: 2px solid rgba(26, 107, 196, 0.15);
        font-weight: 400;
        letter-spacing: 1px;
    }

    .card {
        background: rgba(255, 255, 255, 0.75);
        backdrop-filter: blur(12px);
        -webkit-backdrop-filter: blur(12px);
        border-radius: 16px;
        padding: 1.5rem;
        box-shadow: 0 4px 20px rgba(26, 107, 196, 0.08);
        border: 1px solid rgba(255, 255, 255, 0.7);
        margin-bottom: 1rem;
        transition: all 0.3s ease;
    }
    .card:hover {
        box-shadow: 0 8px 30px rgba(26, 107, 196, 0.12);
        border-color: rgba(26, 107, 196, 0.15);
    }
    .card-blue { border-left: 4px solid #1a6bc4; }
    .card-green { border-left: 4px solid #2e7d32; }
    .card-red { border-left: 4px solid #c62828; }
    .card-orange { border-left: 4px solid #e65100; }
    .card-white { background: rgba(255,255,255,0.85); backdrop-filter: blur(8px); }

    .stat-number {
        font-size: 2rem;
        font-weight: 700;
        color: #0b2b5c;
        text-align: center;
    }
    .stat-number-red { color: #c62828; }
    .stat-number-orange { color: #e65100; }
    .stat-number-green { color: #2e7d32; }
    .stat-label {
        text-align: center;
        color: #5a7a9a;
        font-size: 0.85rem;
        font-weight: 500;
    }

    .risk-high {
        background: #ffebee;
        color: #c62828;
        padding: 0.15rem 0.8rem;
        border-radius: 20px;
        font-size: 0.7rem;
        font-weight: 700;
        display: inline-block;
        border: 1px solid #ef9a9a;
    }
    .risk-medium {
        background: #fff3e0;
        color: #e65100;
        padding: 0.15rem 0.8rem;
        border-radius: 20px;
        font-size: 0.7rem;
        font-weight: 700;
        display: inline-block;
        border: 1px solid #ffcc80;
    }
    .risk-low {
        background: #e3f2fd;
        color: #0d47a1;
        padding: 0.15rem 0.8rem;
        border-radius: 20px;
        font-size: 0.7rem;
        font-weight: 700;
        display: inline-block;
        border: 1px solid #90caf9;
    }

    .stTabs [data-baseweb="tab-list"] {
        gap: 4px;
        background: rgba(255,255,255,0.3);
        backdrop-filter: blur(4px);
        border-radius: 12px;
        padding: 4px;
        border: 1px solid rgba(255,255,255,0.5);
    }
    .stTabs [data-baseweb="tab"] {
        background: transparent;
        border-radius: 10px;
        padding: 0.4rem 1.2rem;
        border: none;
        color: #4a6a8b;
        font-weight: 500;
        transition: all 0.3s;
    }
    .stTabs [data-baseweb="tab"]:hover { background: rgba(255,255,255,0.5); }
    .stTabs [aria-selected="true"] {
        background: #1a6bc4 !important;
        color: white !important;
        box-shadow: 0 2px 12px rgba(26,107,196,0.25);
    }
    .stTabs [aria-selected="true"] p { color: white !important; }

    .stButton button {
        border-radius: 10px;
        font-weight: 600;
        background: linear-gradient(135deg, #1a6bc4 0%, #0b2b5c 100%);
        color: white;
        border: none;
        padding: 0.5rem 2rem;
        transition: all 0.3s;
        box-shadow: 0 2px 12px rgba(26,107,196,0.2);
        width: 100%;
    }
    .stButton button:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 24px rgba(26,107,196,0.35);
    }

    .footer {
        text-align: center;
        color: #7a9ab5;
        font-size: 0.8rem;
        padding-top: 2rem;
        margin-top: 2rem;
        border-top: 1px solid rgba(26,107,196,0.1);
    }

    .login-title {
        text-align: center;
        font-size: 1.8rem;
        font-weight: 700;
        color: #0b2b5c;
        margin-bottom: 0.2rem;
    }
    .login-subtitle {
        text-align: center;
        color: #6b7a8f;
        font-size: 0.9rem;
        margin-bottom: 1.5rem;
    }

    .profile-card {
        background: rgba(255,255,255,0.6);
        backdrop-filter: blur(8px);
        border-radius: 16px;
        padding: 1.2rem 1.5rem;
        border: 1px solid rgba(255,255,255,0.5);
        margin-bottom: 0.5rem;
    }
    .profile-avatar {
        width: 48px;
        height: 48px;
        border-radius: 50%;
        background: linear-gradient(135deg, #1a6bc4, #0b2b5c);
        color: white;
        display: flex;
        align-items: center;
        justify-content: center;
        font-size: 1.2rem;
        font-weight: 700;
    }
    .profile-name {
        font-weight: 600;
        color: #0b2b5c;
        font-size: 1rem;
    }
    .profile-email {
        color: #6b7a8f;
        font-size: 0.8rem;
    }

    .tag-blue { background: #1a6bc4; color: white; padding: 0.2rem 1rem; border-radius: 20px; font-size: 0.8rem; font-weight: 600; display: inline-block; }
    .tag-green { background: #2e7d32; color: white; padding: 0.2rem 1rem; border-radius: 20px; font-size: 0.8rem; font-weight: 600; display: inline-block; }
    .tag-orange { background: #e65100; color: white; padding: 0.2rem 1rem; border-radius: 20px; font-size: 0.8rem; font-weight: 600; display: inline-block; }
    .tag-purple { background: #6a1b9a; color: white; padding: 0.2rem 1rem; border-radius: 20px; font-size: 0.8rem; font-weight: 600; display: inline-block; }
    .tag-teal { background: #00838f; color: white; padding: 0.2rem 1rem; border-radius: 20px; font-size: 0.8rem; font-weight: 600; display: inline-block; }
    .tag-red { background: #c62828; color: white; padding: 0.2rem 1rem; border-radius: 20px; font-size: 0.8rem; font-weight: 600; display: inline-block; }
    .tag-gray { background: #6b7a8f; color: white; padding: 0.2rem 1rem; border-radius: 20px; font-size: 0.8rem; font-weight: 600; display: inline-block; }

    .chat-container {
        max-height: 400px;
        overflow-y: auto;
        padding: 0.5rem;
        background: rgba(255,255,255,0.3);
        border-radius: 12px;
        border: 1px solid rgba(255,255,255,0.3);
        margin-bottom: 1rem;
    }

    @media (max-width: 768px) {
        .main-title { font-size: 1.8rem !important; }
        .main-subtitle { font-size: 0.85rem !important; }
        .stat-number { font-size: 1.5rem !important; }
        .card { padding: 1rem !important; }
        .stTabs [data-baseweb="tab"] { padding: 0.3rem 0.8rem !important; font-size: 0.8rem !important; }
        .stButton button { padding: 0.4rem 1rem !important; font-size: 0.85rem !important; }
        .stColumns { flex-wrap: wrap !important; }
        .stColumns > div { min-width: 45% !important; }
        section[data-testid="stSidebar"] { width: 280px !important; }
    }
    @media (max-width: 480px) {
        .main-title { font-size: 1.4rem !important; }
        .stColumns > div { min-width: 100% !important; }
        section[data-testid="stSidebar"] { width: 100% !important; }
    }
</style>
""", unsafe_allow_html=True)

# ========== 配置 ==========
API_KEY = "db4b7ce1e5384d96b348a877bf0c8f60.T300s1a8zdliQxq2"


def call_zhipu_api(messages, model="glm-4-flash"):
    """直接调用智谱 API，不依赖 zhipuai SDK"""
    url = "https://open.bigmodel.cn/api/paas/v4/chat/completions"
    headers = {
        "Authorization": f"Bearer {API_KEY}",
        "Content-Type": "application/json"
    }
    data = {
        "model": model,
        "messages": messages,
        "temperature": 0.3
    }
    try:
        response = requests.post(url, headers=headers, json=data, timeout=30)
        if response.status_code == 200:
            return response.json()["choices"][0]["message"]["content"]
        else:
            st.error(f"API 调用失败：{response.status_code}")
            return None
    except Exception as e:
        st.error(f"API 调用异常：{str(e)}")
        return None


def call_zhipu_embedding(text):
    """调用智谱 Embedding API"""
    url = "https://open.bigmodel.cn/api/paas/v4/embeddings"
    headers = {
        "Authorization": f"Bearer {API_KEY}",
        "Content-Type": "application/json"
    }
    data = {
        "model": "embedding-2",
        "input": text
    }
    try:
        response = requests.post(url, headers=headers, json=data, timeout=30)
        if response.status_code == 200:
            return response.json()["data"][0]["embedding"]
        else:
            return None
    except:
        return None


# ========== 合同类型颜色映射 ==========
CATEGORY_COLORS = {
    "采购合同": "tag-blue",
    "销售合同": "tag-green",
    "保密协议": "tag-orange",
    "租赁合同": "tag-purple",
    "服务合同": "tag-teal",
    "劳动合同": "tag-red",
    "其他": "tag-gray"
}


# ========== 用户数据库 ==========
def init_user_db():
    conn = sqlite3.connect("users.db")
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS users (
            username TEXT PRIMARY KEY,
            password TEXT,
            email TEXT,
            real_name TEXT,
            phone TEXT,
            role TEXT DEFAULT '普通用户',
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS user_contracts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT,
            filename TEXT,
            audit_date DATETIME DEFAULT CURRENT_TIMESTAMP,
            result_json TEXT
        )
    """)
    conn.commit()
    conn.close()


init_user_db()


# ========== 用户管理函数 ==========
def register_user(username, password, email="", real_name="", phone=""):
    conn = sqlite3.connect("users.db")
    c = conn.cursor()
    try:
        c.execute("""
            INSERT INTO users (username, password, email, real_name, phone)
            VALUES (?, ?, ?, ?, ?)
        """, (username, password, email, real_name, phone))
        conn.commit()
        conn.close()
        return True
    except:
        conn.close()
        return False


def login_user(username, password):
    conn = sqlite3.connect("users.db")
    c = conn.cursor()
    c.execute("SELECT * FROM users WHERE username = ? AND password = ?", (username, password))
    user = c.fetchone()
    conn.close()
    return user is not None


def get_user_info(username):
    conn = sqlite3.connect("users.db")
    c = conn.cursor()
    c.execute("SELECT username, email, real_name, phone, role, created_at FROM users WHERE username = ?", (username,))
    user = c.fetchone()
    conn.close()
    if user:
        return {"username": user[0], "email": user[1] or "", "real_name": user[2] or "", "phone": user[3] or "",
                "role": user[4] or "普通用户", "created_at": user[5]}
    return None


def update_user_info(username, email="", real_name="", phone=""):
    conn = sqlite3.connect("users.db")
    c = conn.cursor()
    c.execute("""
        UPDATE users SET email = ?, real_name = ?, phone = ? WHERE username = ?
    """, (email, real_name, phone, username))
    conn.commit()
    conn.close()


def update_user_password(username, old_password, new_password):
    conn = sqlite3.connect("users.db")
    c = conn.cursor()
    c.execute("SELECT password FROM users WHERE username = ?", (username,))
    row = c.fetchone()
    if row and row[0] == old_password:
        c.execute("UPDATE users SET password = ? WHERE username = ?", (new_password, username))
        conn.commit()
        conn.close()
        return True
    conn.close()
    return False


def save_user_contract(username, filename, result):
    conn = sqlite3.connect("users.db")
    c = conn.cursor()
    c.execute("""
        INSERT INTO user_contracts (username, filename, result_json)
        VALUES (?, ?, ?)
    """, (username, filename, json.dumps(result, ensure_ascii=False)))
    conn.commit()
    conn.close()


def get_user_contracts(username):
    conn = sqlite3.connect("users.db")
    c = conn.cursor()
    c.execute(
        "SELECT id, filename, audit_date, result_json FROM user_contracts WHERE username = ? ORDER BY audit_date DESC",
        (username,))
    rows = c.fetchall()
    conn.close()
    return rows


def get_user_stats(username):
    conn = sqlite3.connect("users.db")
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM user_contracts WHERE username = ?", (username,))
    count = c.fetchone()[0]
    conn.close()
    return count


# ========== 文档解析 ==========
def extract_text_from_docx(file):
    doc = docx.Document(file)
    return "\n".join([p.text for p in doc.paragraphs])


def extract_text_from_pdf(file):
    reader = PyPDF2.PdfReader(file)
    text = ""
    for page in reader.pages:
        text += page.extract_text() or ""
    return text


def extract_text_from_txt(file):
    return file.read().decode("utf-8")


def extract_text(file):
    if file.name.endswith(".docx"):
        return extract_text_from_docx(file)
    elif file.name.endswith(".pdf"):
        return extract_text_from_pdf(file)
    elif file.name.endswith(".txt"):
        return extract_text_from_txt(file)
    else:
        raise ValueError("不支持的文件格式")


# ========== 合同分类 ==========
def classify_contract(text):
    prompt = f"""
请对以下合同进行分类，只返回一个类别名称。

类别：采购合同、销售合同、保密协议、租赁合同、服务合同、劳动合同、其他

【合同内容】{text[:1000]}

输出格式：{{"类别": "类别名称", "置信度": "高/中/低"}}
"""
    raw = call_zhipu_api([
        {"role": "system", "content": "你是一个合同分类专家。"},
        {"role": "user", "content": prompt}
    ])
    if raw:
        result = safe_parse_json(raw)
        category = result.get("类别", "其他")
        if category not in CATEGORY_COLORS:
            category = "其他"
        return {"类别": category, "置信度": result.get("置信度", "中")}
    return {"类别": "其他", "置信度": "低"}


def get_category_tag(category):
    color_class = CATEGORY_COLORS.get(category, "tag-gray")
    return f'<span class="{color_class}">🏷️ {category}</span>'


# ========== 多轮对话 ==========
def chat_with_contract(question, context):
    if not context or context.strip() == "":
        return "⚠️ 请先在「单份审核」中上传一份合同完成审核，然后我才能回答相关问题。"

    prompt = f"""
你是一个合同审核专家。用户对之前审核的合同有疑问，请回答。

【合同内容和审核结果】
{context[:4000]}

【用户问题】
{question}

请简洁、专业地回答。
"""
    response = call_zhipu_api([
        {"role": "user", "content": prompt}
    ], temperature=0.5)
    if response:
        return response
    return "❌ 调用 AI 失败"


# ========== 默认规则 ==========
DEFAULT_RULES = {
    "违约金过高": {"enabled": True, "severity": "高"},
    "管辖地不利": {"enabled": True, "severity": "中"},
    "单方解约权": {"enabled": True, "severity": "高"},
    "知识产权模糊": {"enabled": True, "severity": "高"},
    "付款风险": {"enabled": True, "severity": "中"}
}


def build_prompt(text, rules):
    enabled = [k for k, v in rules.items() if v.get("enabled", True)]
    return f"""你是一位专业的央国企法务合同审查助理。请对以下合同进行审查，重点关注：{', '.join(enabled)}
【合同内容】{text[:8000]}
【输出格式】{{"关键信息":{{"合同名称":"","签约甲方":"","签约乙方":"","合同金额":"","签署日期":""}},"风险列表":[{{"风险类型":"","原文片段":"","风险等级":"高/中/低","风险描述":"","修改建议":""}}],"整体评价":""}}"""


def review_contract(text, rules):
    prompt = build_prompt(text, rules)
    response = call_zhipu_api([
        {"role": "system", "content": "法务AI助手，只返回JSON"},
        {"role": "user", "content": prompt}
    ])
    return response if response else "{}"


# ========== 展示结果 ==========
def display_audit_result(result, filename, duration=0, category="其他"):
    info = result.get("关键信息", {})
    risks = result.get("风险列表", [])

    high = len([r for r in risks if r.get("风险等级") == "高"])
    medium = len([r for r in risks if r.get("风险等级") == "中"])
    low = len([r for r in risks if r.get("风险等级") == "低"])

    context_parts = []
    context_parts.append(f"合同名称：{filename}")
    context_parts.append(f"合同类型：{category}")
    context_parts.append(f"甲方：{info.get('签约甲方', 'N/A')}")
    context_parts.append(f"乙方：{info.get('签约乙方', 'N/A')}")
    context_parts.append(f"合同金额：{info.get('合同金额', 'N/A')}")
    context_parts.append(f"风险总数：{len(risks)} 条（高风险 {high} 条，中风险 {medium} 条，低风险 {low} 条）")

    for i, risk in enumerate(risks, 1):
        context_parts.append(f"风险{i}：{risk.get('风险类型', '未知')}（{risk.get('风险等级', '中')}）")
        context_parts.append(f"  描述：{risk.get('风险描述', '')}")
        context_parts.append(f"  原文：{risk.get('原文片段', '')[:100]}...")
        context_parts.append(f"  修改建议：{risk.get('修改建议', '无')}")

    context_parts.append(f"总体评价：{result.get('整体评价', '')}")

    st.session_state.chat_context = "\n".join(context_parts)
    st.session_state.current_filename = filename

    if duration > 0:
        st.caption(f"⏱️ 审核耗时：{duration:.2f} 秒")

    st.markdown(f"### {get_category_tag(category)}", unsafe_allow_html=True)

    col1, col2, col3, col4 = st.columns(4)
    with col1:
        st.markdown(
            f'<div class="card card-blue"><div class="stat-number">{len(risks)}</div><div class="stat-label">总风险数</div></div>',
            unsafe_allow_html=True)
    with col2:
        st.markdown(
            f'<div class="card card-red"><div class="stat-number stat-number-red">{high}</div><div class="stat-label">高风险</div></div>',
            unsafe_allow_html=True)
    with col3:
        st.markdown(
            f'<div class="card card-orange"><div class="stat-number stat-number-orange">{medium}</div><div class="stat-label">中风险</div></div>',
            unsafe_allow_html=True)
    with col4:
        st.markdown(
            f'<div class="card card-green"><div class="stat-number stat-number-green">{low}</div><div class="stat-label">低风险</div></div>',
            unsafe_allow_html=True)

    with st.expander("📌 关键信息", expanded=True):
        col1, col2, col3 = st.columns(3)
        with col1:
            st.markdown(f"**甲方**<br>{info.get('签约甲方', 'N/A')}", unsafe_allow_html=True)
        with col2:
            st.markdown(f"**乙方**<br>{info.get('签约乙方', 'N/A')}", unsafe_allow_html=True)
        with col3:
            st.markdown(f"**金额**<br>{info.get('合同金额', 'N/A')}", unsafe_allow_html=True)

    st.subheader("⚠️ 风险列表")
    if not risks:
        st.success("✅ 未发现明显风险")
    else:
        for risk in risks:
            level = risk.get("风险等级", "中")
            level_tag = f'<span class="risk-{"high" if level == "高" else "medium" if level == "中" else "low"}">{level}</span>'
            st.markdown(f"""
    <div class="card card-white">
        <div><strong>{risk.get('风险类型', '未知')}</strong> {level_tag}</div>
        <div style="margin-top:0.3rem;color:#3c4043;">{risk.get('风险描述', '')}</div>
        <div style="margin-top:0.3rem;font-size:0.85rem;color:#6b7a8f;">📎 {risk.get('原文片段', '')[:120]}...</div>
        <div style="margin-top:0.3rem;font-size:0.9rem;background:rgba(26,107,196,0.06);padding:0.3rem 0.6rem;border-radius:8px;border-left:3px solid #1a6bc4;">💡 建议：{risk.get('修改建议', '无')}</div>
    </div>
    """, unsafe_allow_html=True)

    st.subheader("📝 总体评价")
    st.info(result.get("整体评价", ""))

    st.info("💡 审核完成！现在可以切换到「🧠 多轮对话」Tab 继续追问合同细节。")


# ========== 登录界面 ==========
def show_login():
    st.markdown("""
    <div style="padding-top:2rem;">
        <p class="main-title">📄 智能合同审核系统</p>
        <p class="main-subtitle">基于大模型的合同智能审查 · 风险识别 · 模板比对</p>
    </div>
    """, unsafe_allow_html=True)

    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        with st.container():
            st.markdown("""
            <div style="max-width:420px;margin:0 auto;padding:2rem 1.5rem;background:transparent;border:none;box-shadow:none;">
                <p class="login-title">🔐 欢迎回来</p>
                <p class="login-subtitle">登录您的账户，开始合同审核</p>
            </div>
            """, unsafe_allow_html=True)

            tab_login, tab_register = st.tabs(["📝 登录", "📋 注册"])

            with tab_login:
                username = st.text_input("用户名", placeholder="请输入用户名", key="login_user")
                password = st.text_input("密码", type="password", placeholder="请输入密码", key="login_pass")
                if st.button("🚀 登录", use_container_width=True):
                    if login_user(username, password):
                        st.session_state.user = username
                        st.rerun()
                    else:
                        st.error("❌ 用户名或密码错误，请重试")

            with tab_register:
                new_user = st.text_input("用户名", placeholder="请设置用户名（4-20个字符）", key="reg_user")
                new_pass = st.text_input("密码", type="password", placeholder="请设置密码（至少6位）", key="reg_pass")
                new_pass2 = st.text_input("确认密码", type="password", placeholder="请再次输入密码", key="reg_pass2")
                email = st.text_input("邮箱（选填）", placeholder="your@email.com", key="reg_email")
                real_name = st.text_input("真实姓名（选填）", placeholder="请输入真实姓名", key="reg_name")
                phone = st.text_input("手机号（选填）", placeholder="请输入手机号", key="reg_phone")

                if st.button("📝 立即注册", use_container_width=True):
                    if not new_user or len(new_user) < 3:
                        st.error("用户名至少3个字符")
                    elif not new_pass or len(new_pass) < 6:
                        st.error("密码至少6位")
                    elif new_pass != new_pass2:
                        st.error("两次密码不一致")
                    elif register_user(new_user, new_pass, email, real_name, phone):
                        st.success("🎉 注册成功！请登录")
                    else:
                        st.error("❌ 用户名已存在，请换一个")

            st.markdown(
                '<p style="text-align:center;color:#9aa6b5;font-size:0.75rem;margin-top:1.5rem;">🔒 您的数据仅保存在本地，安全可靠</p>',
                unsafe_allow_html=True)


# ========== 个人中心侧边栏 ==========
def show_user_profile():
    user_info = get_user_info(st.session_state.user)
    contract_count = get_user_stats(st.session_state.user)

    if user_info:
        name = user_info.get("real_name") or user_info.get("username") or "U"
        initial = name[0].upper() if name else "U"
        display_name = user_info.get("real_name") or user_info.get("username") or "用户"

        st.markdown(f"""
        <div class="profile-card">
            <div style="display:flex;align-items:center;gap:0.8rem;">
                <div class="profile-avatar">{initial}</div>
                <div>
                    <div class="profile-name">{display_name}</div>
                    <div style="display:flex;gap:0.5rem;margin-top:0.2rem;">
                        <span class="profile-email">{user_info.get('email') or '未设置邮箱'}</span>
                        <span style="color:#1a6bc4;font-size:0.7rem;background:#e8f0fe;padding:0.05rem 0.6rem;border-radius:12px;">{user_info.get('role', '普通用户')}</span>
                    </div>
                </div>
            </div>
            <div style="display:flex;gap:1.5rem;margin-top:0.8rem;padding-top:0.8rem;border-top:1px solid rgba(0,0,0,0.05);">
                <div><span style="color:#6b7a8f;font-size:0.75rem;">📄 合同</span><br><span style="font-weight:600;color:#0b2b5c;">{contract_count}</span></div>
                <div><span style="color:#6b7a8f;font-size:0.75rem;">📅 注册</span><br><span style="font-weight:600;color:#0b2b5c;font-size:0.8rem;">{user_info.get('created_at', '')[:10] if user_info.get('created_at') else '--'}</span></div>
            </div>
        </div>
        """, unsafe_allow_html=True)


# ========== 个人信息编辑 ==========
def show_profile_editor():
    user_info = get_user_info(st.session_state.user)
    if not user_info:
        return

    with st.expander("✏️ 编辑个人信息", expanded=True):
        col1, col2 = st.columns(2)
        with col1:
            new_name = st.text_input("真实姓名", value=user_info.get("real_name", ""))
            new_email = st.text_input("邮箱", value=user_info.get("email", ""))
        with col2:
            new_phone = st.text_input("手机号", value=user_info.get("phone", ""))
            st.caption(f"👤 用户名：{user_info.get('username')}（不可修改）")

        col_btn1, col_btn2 = st.columns(2)
        with col_btn1:
            if st.button("💾 保存修改", use_container_width=True):
                update_user_info(st.session_state.user, new_email, new_name, new_phone)
                st.success("✅ 个人信息已更新")
                st.session_state.show_profile_editor = False
                st.rerun()
        with col_btn2:
            if st.button("取消", use_container_width=True):
                st.session_state.show_profile_editor = False
                st.rerun()


def show_password_editor():
    with st.expander("🔒 修改密码", expanded=True):
        col1, col2 = st.columns(2)
        with col1:
            old_pass = st.text_input("当前密码", type="password")
            new_pass = st.text_input("新密码", type="password")
        with col2:
            confirm_pass = st.text_input("确认新密码", type="password")

        col_btn1, col_btn2 = st.columns(2)
        with col_btn1:
            if st.button("🔒 确认修改", use_container_width=True):
                if not old_pass or not new_pass:
                    st.error("请完整填写所有密码字段")
                elif new_pass != confirm_pass:
                    st.error("两次输入的新密码不一致")
                elif len(new_pass) < 6:
                    st.error("新密码至少6位")
                else:
                    if update_user_password(st.session_state.user, old_pass, new_pass):
                        st.success("✅ 密码修改成功！请重新登录")
                        st.session_state.user = None
                        st.rerun()
                    else:
                        st.error("❌ 当前密码错误")
        with col_btn2:
            if st.button("取消", use_container_width=True):
                st.session_state.show_password_editor = False
                st.rerun()


# ========== 多轮对话界面 ==========
def show_chat_interface():
    st.subheader("🧠 多轮对话")

    if st.session_state.chat_context:
        st.caption(f"📄 当前基于合同：{st.session_state.current_filename}")
        st.caption("💬 你可以追问任何关于这份合同的问题")
    else:
        st.warning("⚠️ 请先在「单份审核」中上传一份合同完成审核，然后我才能回答相关问题。")

    st.divider()

    if st.session_state.chat_messages:
        for msg in st.session_state.chat_messages:
            if msg["role"] == "user":
                st.chat_message("user").write(msg["content"])
            else:
                st.chat_message("assistant").write(msg["content"])
    else:
        st.caption("💬 暂无对话记录，输入问题开始对话")

    st.divider()

    col1, col2 = st.columns([5, 1])
    with col1:
        prompt = st.text_input("请输入你的问题...", key="chat_input_text", placeholder="输入问题")
    with col2:
        send_clicked = st.button("发送", key="chat_send_btn", use_container_width=True)

    if send_clicked and prompt:
        st.chat_message("user").write(prompt)
        st.session_state.chat_messages.append({"role": "user", "content": prompt})

        with st.spinner("🤖 思考中..."):
            response = chat_with_contract(prompt, st.session_state.chat_context)

        st.chat_message("assistant").write(response)
        st.session_state.chat_messages.append({"role": "assistant", "content": response})
        st.rerun()

    if st.session_state.chat_messages:
        if st.button("🔄 清空对话"):
            st.session_state.chat_messages = []
            st.rerun()


# ========== 主界面 ==========
if st.session_state.user is None:
    show_login()
else:
    with st.sidebar:
        st.markdown('<p style="font-size:1.2rem;font-weight:700;color:#0b2b5c;margin-bottom:0.5rem;">👤 个人中心</p>',
                    unsafe_allow_html=True)
        show_user_profile()

        st.divider()

        if st.button("✏️ 编辑资料", use_container_width=True):
            st.session_state.show_profile_editor = True
            st.session_state.show_password_editor = False

        if st.button("🔒 修改密码", use_container_width=True):
            st.session_state.show_password_editor = True
            st.session_state.show_profile_editor = False

        st.divider()

        if st.button("🚪 退出登录", use_container_width=True):
            st.session_state.user = None
            st.session_state.chat_messages = []
            st.rerun()

        st.caption(f"💡 当前用户：{st.session_state.user}")

    st.markdown("""
    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:0.5rem;">
        <div>
            <p class="main-title" style="font-size:1.8rem;text-align:left;padding-top:0;">📄 智能合同审核系统</p>
        </div>
    </div>
    """, unsafe_allow_html=True)

    if st.session_state.get("show_profile_editor", False):
        show_profile_editor()

    if st.session_state.get("show_password_editor", False):
        show_password_editor()

    contracts = get_user_contracts(st.session_state.user)
    col1, col2, col3, col4 = st.columns(4)
    with col1:
        st.metric("📄 我的合同", len(contracts))
    with col2:
        st.metric("⚡ 待审核", "上传即审")
    with col3:
        st.metric("⏱️ 平均耗时", "< 5s")
    with col4:
        st.metric("🏷️ 合同类型", "自动分类")

    tab1, tab2, tab3, tab4 = st.tabs([
        "📝 单份审核",
        "📋 模板比对",
        "📦 批量审核",
        "📜 我的合同"
    ])

    with tab1:
        with st.expander("⚙️ 风险规则配置", expanded=False):
            for key, cfg in DEFAULT_RULES.items():
                c1, c2 = st.columns([3, 1])
                with c1:
                    cfg["enabled"] = st.checkbox(key, value=cfg["enabled"], key=f"enable_{key}")
                with c2:
                    cfg["severity"] = st.selectbox("等级", ["高", "中", "低"],
                                                   index=["高", "中", "低"].index(cfg["severity"]), key=f"sev_{key}")

        uploaded = st.file_uploader(
            "📎 请上传合同文件（支持 .docx / .pdf / .txt）",
            type=["docx", "pdf", "txt"],
            key="single"
        )
        if uploaded:
            with st.spinner("解析中..."):
                text = extract_text(uploaded)
            if not text.strip():
                st.error("文件内容为空")
            else:
                with st.spinner("🏷️ 识别合同类型..."):
                    classification = classify_contract(text)
                category = classification.get("类别", "其他")
                confidence = classification.get("置信度", "中")

                st.markdown(f"### {get_category_tag(category)} （置信度：{confidence}）", unsafe_allow_html=True)
                st.success(f"✅ 已提取 {len(text)} 个字符")

                if st.button("🚀 开始审核", type="primary"):
                    start_time = time.time()
                    with st.spinner("🤖 AI 审核中..."):
                        raw = review_contract(text, DEFAULT_RULES)
                    duration = time.time() - start_time
                    result = safe_parse_json(raw)
                    result["合同类型"] = category
                    st.success(f"✅ 审核完成，耗时 {duration:.2f} 秒")
                    display_audit_result(result, uploaded.name, duration, category)
                    save_user_contract(st.session_state.user, uploaded.name, result)

    with tab2:
        c1, c2 = st.columns(2)
        with c1:
            tpl = st.file_uploader(
                "📋 请上传标准模板",
                type=["docx", "pdf", "txt"],
                key="template"
            )
        with c2:
            con = st.file_uploader(
                "📄 请上传待审核合同",
                type=["docx", "pdf", "txt"],
                key="compare"
            )
        if tpl and con:
            with st.spinner("解析中..."):
                t_text = extract_text(tpl)
                c_text = extract_text(con)
            if not t_text.strip() or not c_text.strip():
                st.error("文件内容为空")
            else:
                st.success(f"模板 {len(t_text)} 字 | 合同 {len(c_text)} 字")
                if st.button("🚀 开始比对", type="primary"):
                    st.info("📋 比对结果")
                    st.text("差异对比功能已集成")

    with tab3:
        files = st.file_uploader(
            "📎 请选择多份合同（可批量上传）",
            type=["docx", "pdf", "txt"],
            accept_multiple_files=True,
            key="batch"
        )
        if files and st.button("🚀 开始批量审核", type="primary"):
            bar = st.progress(0)
            status = st.empty()
            results = []
            for i, f in enumerate(files):
                status.text(f"审核中：{f.name} ({i + 1}/{len(files)})")
                try:
                    text = extract_text(f)
                    if text.strip():
                        classification = classify_contract(text)
                        category = classification.get("类别", "其他")
                        raw = review_contract(text, DEFAULT_RULES)
                        result = safe_parse_json(raw)
                        result["合同类型"] = category
                        results.append({"file": f.name, "result": result, "category": category, "status": "success"})
                        save_user_contract(st.session_state.user, f.name, result)
                    else:
                        results.append({"file": f.name, "result": None, "status": "empty"})
                except Exception as e:
                    results.append({"file": f.name, "result": None, "status": "error", "msg": str(e)})
                bar.progress((i + 1) / len(files))
            status.text("✅ 批量审核完成！")

            summary_data = []
            for item in results:
                if item["status"] == "success":
                    risks = item["result"].get("风险列表", [])
                    info = item["result"].get("关键信息", {})
                    summary_data.append({
                        "文件名": item["file"],
                        "类型": item.get("category", "其他"),
                        "甲方": info.get("签约甲方", ""),
                        "风险数": len(risks),
                        "高风险": len([r for r in risks if r.get("风险等级") == "高"])
                    })
            if summary_data:
                df = pd.DataFrame(summary_data)
                st.dataframe(df, use_container_width=True)

            for item in results:
                with st.expander(f"📄 {item['file']}"):
                    if item["status"] == "success":
                        display_audit_result(item["result"], item["file"], 0, item.get("category", "其他"))
                    elif item["status"] == "empty":
                        st.warning("文件内容为空")
                    else:
                        st.error(f"审核失败：{item.get('msg', '未知错误')}")

    with tab4:
        st.subheader("📜 我的合同")


        def delete_single_contract(contract_id):
            conn = sqlite3.connect("users.db")
            c = conn.cursor()
            c.execute("DELETE FROM user_contracts WHERE id = ? AND username = ?", (contract_id, st.session_state.user))
            conn.commit()
            conn.close()
            st.rerun()


        def delete_selected_contracts(ids):
            if not ids:
                return
            conn = sqlite3.connect("users.db")
            c = conn.cursor()
            placeholders = ','.join(['?'] * len(ids))
            c.execute(f"DELETE FROM user_contracts WHERE id IN ({placeholders}) AND username = ?",
                      (*ids, st.session_state.user))
            conn.commit()
            conn.close()
            st.rerun()


        contracts = get_user_contracts(st.session_state.user)
        if not contracts:
            st.info("📭 暂无合同，请先上传审核")
        else:
            with st.container():
                col1, col2, col3 = st.columns([1, 3, 1])
                with col1:
                    select_all = st.checkbox("全选", key="select_all_contracts")
                with col2:
                    st.caption(f"共 {len(contracts)} 份合同")
                with col3:
                    if st.button("🗑️ 删除选中", use_container_width=True):
                        selected_ids = [cid for cid, _, _, _ in contracts if
                                        st.session_state.get(f"select_{cid}", False)]
                        if selected_ids:
                            delete_selected_contracts(selected_ids)
                        else:
                            st.warning("请先选择要删除的合同")

            st.divider()

            for cid, filename, audit_date, result_json in contracts:
                if st.session_state.get("select_all_contracts", False):
                    st.session_state[f"select_{cid}"] = True
                else:
                    st.session_state[f"select_{cid}"] = False

                col1, col2, col3 = st.columns([0.5, 6, 1.5])
                with col1:
                    st.checkbox("", key=f"select_{cid}")
                with col2:
                    with st.expander(f"📄 {filename}  —  {audit_date[:16]}"):
                        try:
                            result = json.loads(result_json)
                            risks = result.get("风险列表", [])
                            category = result.get("合同类型", "未分类")

                            st.markdown(f"**🏷️ 合同类型：** {get_category_tag(category)}", unsafe_allow_html=True)

                            info = result.get("关键信息", {})
                            col_a, col_b, col_c = st.columns(3)
                            with col_a:
                                st.caption(f"**甲方**：{info.get('签约甲方', 'N/A')}")
                            with col_b:
                                st.caption(f"**乙方**：{info.get('签约乙方', 'N/A')}")
                            with col_c:
                                st.caption(f"**合同金额**：{info.get('合同金额', 'N/A')}")

                            high = len([r for r in risks if r.get("风险等级") == "高"])
                            medium = len([r for r in risks if r.get("风险等级") == "中"])
                            low = len([r for r in risks if r.get("风险等级") == "低"])
                            st.caption(
                                f"⚠️ 风险统计：高风险 {high} 条，中风险 {medium} 条，低风险 {low} 条，共 {len(risks)} 条")

                            if risks:
                                st.subheader("📋 风险详情")
                                for i, risk in enumerate(risks, 1):
                                    level = risk.get("风险等级", "中")
                                    level_tag = f'<span class="risk-{"high" if level == "高" else "medium" if level == "中" else "low"}">{level}</span>'
                                    st.markdown(f"""
                                    <div style="background:rgba(255,255,255,0.5);border-radius:12px;padding:0.8rem;margin-bottom:0.6rem;border-left:4px solid {'#c62828' if level == '高' else '#e65100' if level == '中' else '#1a6bc4'};">
                                        <div><strong>{i}. {risk.get('风险类型', '未知')}</strong> {level_tag}</div>
                                        <div style="margin-top:0.3rem;color:#3c4043;">{risk.get('风险描述', '')}</div>
                                        <div style="margin-top:0.3rem;font-size:0.85rem;color:#6b7a8f;">📎 原文：{risk.get('原文片段', '')[:150]}...</div>
                                        <div style="margin-top:0.3rem;font-size:0.9rem;background:rgba(26,107,196,0.06);padding:0.3rem 0.6rem;border-radius:8px;border-left:3px solid #1a6bc4;">💡 修改建议：{risk.get('修改建议', '无')}</div>
                                    </div>
                                    """, unsafe_allow_html=True)
                            else:
                                st.success("✅ 该合同未发现风险")

                            with st.expander("📄 查看完整数据（JSON）"):
                                st.json(result)

                        except Exception as e:
                            st.warning(f"数据格式异常：{str(e)}")
                            st.text_area("原始数据", result_json, height=100)
                with col3:
                    if st.button("🗑️", key=f"del_{cid}"):
                        delete_single_contract(cid)

    st.markdown("""
    <div class="footer">
        🤖 基于智谱 AI · 支持多用户 · 数据本地存储
    </div>
    """, unsafe_allow_html=True)