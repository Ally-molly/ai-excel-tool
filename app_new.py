import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import requests
import json
import io
import re
import numpy as np
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="AI Excel 分析助手", layout="wide", page_icon="📊", initial_sidebar_state="expanded")

st.markdown("""
<style>
    .stButton>button{border-radius:8px;}
    .chat-user{background:#e8f4fd;color:#1a1a2e;border-radius:10px;padding:10px 14px;margin:6px 0;}
    .chat-ai{background:#f0faf0;color:#1a1a2e;border-radius:10px;padding:10px 14px;margin:6px 0;border-left:3px solid #4CAF50;}
    .health-warn{background:#fff8e1;color:#5d4037;border-left:4px solid #ffa000;border-radius:6px;padding:8px 12px;margin:3px 0;}
    .health-ok{background:#f0faf0;color:#1b5e20;border-left:4px solid #4CAF50;border-radius:6px;padding:8px 12px;margin:3px 0;}
    .health-bad{background:#fff0f0;color:#b71c1c;border-left:4px solid #e53935;border-radius:6px;padding:8px 12px;margin:3px 0;}
    .insight-box{background:#f3f0ff;color:#1a1a2e;border-left:4px solid #7c4dff;border-radius:6px;padding:10px 14px;margin:8px 0;}
    .formula-applied{background:#e8f5e9;color:#1b5e20;border-left:4px solid #2e7d32;border-radius:6px;padding:8px 12px;margin:4px 0;}
    .undo-bar{background:#e3f2fd;color:#0d47a1;border-radius:6px;padding:8px 14px;margin:6px 0;border-left:4px solid #1976d2;}
    .guide-card{background:#fff;border:2px solid #e8eaf6;border-radius:12px;padding:20px;text-align:center;margin:8px 0;}
    .diff-added{background:#e8f5e9;color:#1b5e20;border-radius:4px;padding:2px 6px;}
    .diff-removed{background:#fff0f0;color:#b71c1c;border-radius:4px;padding:2px 6px;}
    .diff-changed{background:#fff8e1;color:#5d4037;border-radius:4px;padding:2px 6px;}
    .outlier-cell{background:#fff3e0;color:#e65100;}
    .suggest-box{background:#e8f4fd;color:#0d47a1;border-left:4px solid #1976d2;border-radius:6px;padding:10px 14px;margin:6px 0;}
    .verify-box{background:#f9fbe7;color:#33691e;border-left:4px solid #8bc34a;border-radius:6px;padding:10px 14px;margin:8px 0;}
    .mask-alert{background:#fff3e0;color:#e65100;border-left:4px solid #ff6f00;border-radius:6px;padding:10px 14px;margin:6px 0;}
    .tutorial-step{background:#e8eaf6;color:#1a237e;border-radius:10px;padding:14px 18px;margin:8px 0;border-left:4px solid #3f51b5;}
    .merge-box{background:#e0f7fa;color:#006064;border-left:4px solid #00acc1;border-radius:6px;padding:10px 14px;margin:6px 0;}
    @media(prefers-color-scheme:dark){
        .chat-user{background:#1a2a3a;color:#e0e0e0;}
        .chat-ai{background:#1a2e1a;color:#e0e0e0;border-left-color:#66bb6a;}
        .health-warn{background:#2e2a1a;color:#ffcc80;}
        .health-ok{background:#1a2e1a;color:#a5d6a7;}
        .health-bad{background:#2e1a1a;color:#ef9a9a;}
        .insight-box{background:#1e1a2e;color:#ce93d8;}
        .formula-applied{background:#1a2e1a;color:#a5d6a7;}
        .undo-bar{background:#0d2137;color:#90caf9;}
        .guide-card{background:#1e1e2e;border-color:#333;}
        .suggest-box{background:#0d2137;color:#90caf9;}
        .verify-box{background:#1a2e1a;color:#c5e1a5;}
    }
    [data-theme="dark"] .chat-user{background:#1a2a3a!important;color:#e0e0e0!important;}
    [data-theme="dark"] .chat-ai{background:#1a2e1a!important;color:#e0e0e0!important;}
    [data-theme="dark"] .health-warn{background:#2e2a1a!important;color:#ffcc80!important;}
    [data-theme="dark"] .health-ok{background:#1a2e1a!important;color:#a5d6a7!important;}
    [data-theme="dark"] .health-bad{background:#2e1a1a!important;color:#ef9a9a!important;}
    [data-theme="dark"] .insight-box{background:#1e1a2e!important;color:#ce93d8!important;}
    [data-theme="dark"] .formula-applied{background:#1a2e1a!important;color:#a5d6a7!important;}
    [data-theme="dark"] .undo-bar{background:#0d2137!important;color:#90caf9!important;}
    [data-theme="dark"] .suggest-box{background:#0d2137!important;color:#90caf9!important;}
    [data-theme="dark"] .verify-box{background:#1a2e1a!important;color:#c5e1a5!important;}
</style>
""", unsafe_allow_html=True)

# =================== 本地存储：用户偏好（④） ===================
# 用 st.query_params 不行，改用 session + 侧边栏记忆上次选择
def load_prefs():
    """从 session 读取偏好，首次从默认值初始化"""
    if "prefs" not in st.session_state:
        st.session_state.prefs = {
            "api_provider": "硅基流动 SiliconFlow",
            "model_name": "deepseek-ai/DeepSeek-V3",
            "auto_explain": True,
            "show_grid": True,
            "color_scheme": "默认",
            "sample_large": True,
            "language": "中文",
        }

load_prefs()
prefs = st.session_state.prefs

# 所有模型按厂商分类
MODEL_GROUPS = {
    "⭐ 推荐（付费，效果最强）": [
        "deepseek-ai/DeepSeek-V3",
        "deepseek-ai/DeepSeek-R1",
        "Qwen/Qwen2.5-72B-Instruct",
        "THUDM/GLM-4-Plus",
        "baidu/ERNIE-4.5-8K",
        "moonshot/moonshot-v1-8k",
    ],
    "🔵 DeepSeek 深度求索": [
        "deepseek-ai/DeepSeek-V3",
        "deepseek-ai/DeepSeek-R1",
        "deepseek-ai/DeepSeek-R1-0528-Qwen3-8B",
        "deepseek-ai/DeepSeek-R1-Distill-Qwen-32B",
        "deepseek-ai/DeepSeek-R1-Distill-Qwen-14B",
        "deepseek-ai/DeepSeek-R1-Distill-Qwen-7B",
        "deepseek-ai/DeepSeek-V2.5",
        "deepseek-ai/deepseek-vl2",
    ],
    "🟠 Qwen 通义千问（阿里）": [
        "Qwen/Qwen2.5-72B-Instruct",
        "Qwen/Qwen2.5-32B-Instruct",
        "Qwen/Qwen2.5-14B-Instruct",
        "Qwen/Qwen2.5-7B-Instruct",
        "Qwen/Qwen3-235B-A22B",
        "Qwen/Qwen3-32B",
        "Qwen/Qwen3-14B",
        "Qwen/Qwen3-8B",
        "Qwen/Qwen3-4B",
        "Qwen/QwQ-32B",
        "Qwen/Qwen2.5-Coder-32B-Instruct",
        "Qwen/Qwen2-VL-72B-Instruct",
    ],
    "🟢 GLM 智谱清言": [
        "THUDM/GLM-4-Plus",
        "THUDM/GLM-4-Air",
        "THUDM/GLM-4-9B-Chat",
        "THUDM/GLM-Z1-32B-0414",
        "THUDM/GLM-Z1-9B-0414",
        "THUDM/GLM-4-Long",
        "THUDM/GLM-4V-Plus",
    ],
    "🔴 百度 文心一言 ERNIE": [
        "baidu/ERNIE-4.5-8K",
        "baidu/ERNIE-4.0-8K",
        "baidu/ERNIE-3.5-8K",
        "baidu/ERNIE-Speed-8K",
        "baidu/ERNIE-Lite-8K",
    ],
    "🟣 MiniMax": [
        "MiniMax/MiniMax-Text-01",
        "MiniMax/abab6.5s-chat",
        "MiniMax/abab5.5-chat",
    ],
    "🌙 月之暗面 Moonshot": [
        "moonshot/moonshot-v1-8k",
        "moonshot/moonshot-v1-32k",
        "moonshot/moonshot-v1-128k",
    ],
    "🦙 Yi 零一万物": [
        "01-ai/Yi-1.5-34B-Chat-16K",
        "01-ai/Yi-1.5-9B-Chat-16K",
        "01-ai/Yi-1.5-6B-Chat",
    ],
    "🌟 Baichuan 百川": [
        "baichuan-inc/Baichuan2-Turbo",
        "baichuan-inc/Baichuan2-Turbo-192k",
    ],
    "🔷 InternLM 书生浦语（上海AI实验室）": [
        "internlm/internlm2_5-20b-chat",
        "internlm/internlm2_5-7b-chat",
        "internlm/internlm3-8b-instruct",
    ],
    "🟡 腾讯 混元": [
        "tencent/Hunyuan-A13B-Instruct",
        "tencent/Hunyuan-Large",
        "tencent/Hunyuan-MT-7B",
    ],
    "🆓 免费模型（速度较慢）": [
        "Qwen/Qwen3-8B",
        "Qwen/Qwen3-4B",
        "THUDM/GLM-Z1-9B-0414",
        "THUDM/GLM-4-9B-Chat",
        "deepseek-ai/DeepSeek-R1-Distill-Qwen-7B",
        "01-ai/Yi-1.5-6B-Chat",
        "internlm/internlm2_5-7b-chat",
        "tencent/Hunyuan-MT-7B",
    ],
}

# 所有模型平铺列表（用于保存偏好时检查）
ALL_MODELS = list({m for models in MODEL_GROUPS.values() for m in models})

# =================== 侧边栏 ===================
with st.sidebar:
    st.header("⚙️ API 设置")
    st.markdown("**平台：硅基流动 SiliconFlow**")
    st.caption("国内服务器，速度稳定，支持所有主流国产模型")
    api_key  = st.text_input("SiliconFlow API Key", type="password", placeholder="sk-...")
    api_base = "https://api.siliconflow.cn/v1/chat/completions"

    # 选择模型分组
    group_name = st.selectbox("选择模型类别", list(MODEL_GROUPS.keys()))
    models_in_group = MODEL_GROUPS[group_name]

    # 在组内选具体模型，记忆上次选择
    saved_model = prefs.get("model_name","deepseek-ai/DeepSeek-V3")
    saved_idx = models_in_group.index(saved_model) if saved_model in models_in_group else 0
    model_name = st.selectbox("选择模型", models_in_group, index=saved_idx)
    prefs["model_name"] = model_name

    # 付费/免费提示
    if group_name == "🆓 免费模型（速度较慢）":
        st.caption("🆓 免费模型无需消耗余额，但响应较慢，适合轻度测试")
    elif group_name == "⭐ 推荐（付费，效果最强）":
        st.caption("⭐ 付费模型效果最强，约 ¥1-8 / 百万 token，每次对话不到 ¥0.01")
    else:
        st.caption("💡 注册硅基流动即可获得免费额度试用")

    st.markdown("[🔗 注册硅基流动免费领额度](https://siliconflow.cn)")

    st.divider()
    st.header("🔑 金融数据 API")
    st.caption("以下 Key 为可选项，不填不影响核心功能")
    alpha_key = st.text_input("Alpha Vantage Key", type="password", placeholder="粘贴你的 Key...")
    st.markdown("[🔗 免费注册 Alpha Vantage（股票数据）](https://www.alphavantage.co/support/#api-key)")
    fred_key  = st.text_input("FRED API Key",      type="password", placeholder="粘贴你的 Key...")
    st.markdown("[🔗 免费注册 FRED（宏观经济数据）](https://fred.stlouisfed.org/docs/api/api_key.html)")

    st.divider()
    st.header("🎨 显示偏好")
    prefs["auto_explain"]  = st.checkbox("图表自动AI解读",   value=prefs["auto_explain"])
    prefs["show_grid"]     = st.checkbox("图表显示网格线",   value=prefs["show_grid"])
    prefs["sample_large"]  = st.checkbox("大文件自动采样分析（>1万行）", value=prefs["sample_large"])
    prefs["color_scheme"]  = st.selectbox("图表配色",
        ["默认","蓝色系","绿色系","红色系","彩虹"],
        index=["默认","蓝色系","绿色系","红色系","彩虹"].index(prefs["color_scheme"]))

    st.divider()
    st.header("🌍 语言 / Language")
    prefs["language"] = st.selectbox("界面语言",["中文","English"],
        index=["中文","English"].index(prefs.get("language","中文")))
    st.divider()
    st.caption("🔒 所有 Key 仅用于本次会话，不会被保存。")

color_map = {"默认":None,"蓝色系":px.colors.sequential.Blues,
             "绿色系":px.colors.sequential.Greens,"红色系":px.colors.sequential.Reds,
             "彩虹":px.colors.qualitative.Plotly}

# =================== Session ===================
def init_session():
    defaults = {
        "chat_history":[],"global_context":{},"formula_scan":None,
        "file_bytes":None,"file_name":None,"df":None,
        "health_report":None,"nl_formula_history":[],
        "pending_question":"","op_history":[],"file_bytes_stack":[],
        "compare_df":None,"compare_name":None,
        "last_op":None,"show_undo_bar":False,
        "current_page":"home","report_ai_summary":None,
        "cmp_result":None,"nl_formula_result":None,
        "chart_history":[],          # ⑥ 图表历史
        "ai_suggestions":[],         # ② AI主动推荐问题
        "suggestions_generated":False,
    }
    for k,v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

init_session()

def update_ctx(key:str, value):
    """更新全局共享上下文"""
    st.session_state.global_context[key] = value


I18N = {
    "中文": {
        "title": "AI Excel 分析助手",
        "subtitle": "自然语言写公式 · 上传即体检 · 图表解读 · 数据对比 · 透视表 · PDF报告 · 操作历史",
        "upload_main": "📊 主 Excel",
        "upload_compare": "📊 对比 Excel（可选）",
        "upload_word": "📝 Word (.docx)",
        "upload_ppt": "📑 PPT (.pptx)",
        "loaded": "✅ 已加载：",
        "back_home": "🏠 回到引导页",
        "preview": "👁️ 数据实时预览（操作后自动刷新）",
        "ai_suggest": "🤖 AI 根据你的数据推荐以下分析（点击直接提问）：",
        "tab_health": "🏥 数据体检",
        "tab_formula": "✍️ 自然语言写公式",
        "tab_preview": "📋 数据预览",
        "tab_clean": "🧹 数据清洗",
        "tab_chart": "📈 可视化图表",
        "tab_pivot": "🔀 数据透视表",
        "tab_compare": "🆚 数据对比",
        "tab_finance": "💰 财务模板",
        "tab_market": "🌐 实时金融数据",
        "tab_ai": "🤖 AI 对话 & 报告",
        "tab_translate": "🌍 翻译 & 文本",
        "tab_templates": "📦 分析模板市场",
        "send": "🚀 发送",
        "clear": "🗑️ 清空",
        "undo": "↩️ 撤销",
        "generate_chart": "🎨 生成图表",
        "ai_interpret": "🤖 AI解读",
        "download_report": "⬇️ 下载Markdown报告",
        "upload_first": "请先上传 Excel 文件",
    },
    "English": {
        "title": "AI Excel Analyst",
        "subtitle": "Natural language formulas · Auto health check · Chart insights · Data compare · Pivot · Reports",
        "upload_main": "📊 Main Excel",
        "upload_compare": "📊 Compare Excel (optional)",
        "upload_word": "📝 Word (.docx)",
        "upload_ppt": "📑 PPT (.pptx)",
        "loaded": "✅ Loaded: ",
        "back_home": "🏠 Home",
        "preview": "👁️ Live Data Preview",
        "ai_suggest": "🤖 AI recommended questions for your data (click to ask):",
        "tab_health": "🏥 Health Check",
        "tab_formula": "✍️ Natural Language Formula",
        "tab_preview": "📋 Data Preview",
        "tab_clean": "🧹 Data Cleaning",
        "tab_chart": "📈 Charts",
        "tab_pivot": "🔀 Pivot Table",
        "tab_compare": "🆚 Compare Files",
        "tab_finance": "💰 Finance Templates",
        "tab_market": "🌐 Market Data",
        "tab_ai": "🤖 AI Chat & Report",
        "tab_translate": "🌍 Translate & Text",
        "tab_templates": "📦 Template Market",
        "send": "🚀 Send",
        "clear": "🗑️ Clear",
        "undo": "↩️ Undo",
        "generate_chart": "🎨 Generate Chart",
        "ai_interpret": "🤖 AI Interpret",
        "download_report": "⬇️ Download Report",
        "upload_first": "Please upload an Excel file first",
    }
}

def t(key:str)->str:
    """获取当前语言的文本"""
    lang = prefs.get("language","中文")
    return I18N.get(lang,I18N["中文"]).get(key, key)

# =================== 翻译功能函数 ===================
SUPPORTED_LANGS = {
    "英语 English": "English", "日语 Japanese": "Japanese",
    "韩语 Korean": "Korean", "法语 French": "French",
    "西班牙语 Spanish": "Spanish", "德语 German": "German",
    "葡萄牙语 Portuguese": "Portuguese", "阿拉伯语 Arabic": "Arabic",
    "俄语 Russian": "Russian", "中文 Chinese": "Chinese",
}

def translate_text(text:str, target_lang:str, source_lang:str="自动检测")->str:
    """调用 AI 翻译文本"""
    src = f"从{source_lang}" if source_lang != "自动检测" else ""
    sys_p = f"你是专业翻译。请将以下文本{src}翻译成{target_lang}。只输出译文，不要解释，保持原文格式和换行。"
    return ask_ai([{"role":"user","content":text}], system_prompt=sys_p)

def translate_dataframe(df:pd.DataFrame, col:str, target_lang:str)->pd.DataFrame:
    """翻译 DataFrame 中某一列"""
    result = df.copy()
    texts = df[col].dropna().astype(str).tolist()
    # 批量翻译（每次最多50条拼在一起）
    batch_size = 30
    translated = []
    for i in range(0, len(texts), batch_size):
        batch = texts[i:i+batch_size]
        joined = "\n---\n".join(batch)
        sys_p = f"你是专业翻译。请将以下每段文本翻译成{target_lang}，用---分隔对应输出，保持顺序，只输出译文。"
        raw = ask_ai([{"role":"user","content":joined}], system_prompt=sys_p)
        parts = raw.split("---")
        translated.extend([p.strip() for p in parts])
    # 对齐长度
    new_col = f"{col}_{target_lang}"
    result[new_col] = pd.Series(translated[:len(df)], index=df.index)
    return result

# =================== 分析模板市场 ===================
TEMPLATE_MARKET = {
    "📊 销售分析模板": {
        "desc": "自动识别销售额、产品、日期列，生成销售趋势、TOP产品、月度对比分析",
        "tags": ["销售","电商","零售"],
        "prompt": "请对这份销售数据进行完整分析：1.总销售额和趋势 2.TOP5产品/品类 3.月度/季度对比 4.异常波动 5.提升建议。给出具体数字。",
        "icon": "📊"
    },
    "💹 财务报表分析": {
        "desc": "识别收入、成本、利润列，计算关键财务指标，输出标准财务分析报告",
        "tags": ["财务","会计","投资"],
        "prompt": "请对这份财务数据进行专业分析：1.收入结构和增长率 2.成本分解和利润率 3.现金流健康度 4.与行业基准对比 5.风险点和改善建议。用财务报告格式。",
        "icon": "💹"
    },
    "👥 用户行为分析": {
        "desc": "分析用户活跃度、留存率、转化漏斗，找出关键流失节点",
        "tags": ["产品","运营","用户"],
        "prompt": "请对这份用户数据进行行为分析：1.用户规模和活跃度 2.关键转化率 3.流失节点识别 4.用户分层建议 5.提升留存的具体措施。",
        "icon": "👥"
    },
    "📦 库存管理分析": {
        "desc": "分析库存周转率、滞销品、补货时机，优化库存结构",
        "tags": ["供应链","零售","制造"],
        "prompt": "请对这份库存数据进行分析：1.库存周转率计算 2.滞销品识别（>90天未动） 3.缺货风险评估 4.ABC分类建议 5.补货优先级排序。",
        "icon": "📦"
    },
    "🏢 HR人力资源分析": {
        "desc": "分析人员结构、薪资分布、离职率，支持人力资源决策",
        "tags": ["HR","人力资源","管理"],
        "prompt": "请对这份人力资源数据进行分析：1.人员结构（部门/职级分布） 2.薪资分布和公平性 3.离职率和离职原因 4.绩效分布 5.人才保留建议。",
        "icon": "🏢"
    },
    "📈 投资组合分析": {
        "desc": "分析资产配置、收益率、风险敞口，生成投资建议",
        "tags": ["投资","金融","资产管理"],
        "prompt": "请对这份投资数据进行分析：1.资产配置比例 2.各资产收益率对比 3.风险集中度评估 4.相关性分析（识别高相关资产） 5.优化配置建议。",
        "icon": "📈"
    },
    "🛒 电商数据分析": {
        "desc": "分析GMV、转化率、客单价、复购率，找出增长机会",
        "tags": ["电商","运营","营销"],
        "prompt": "请对这份电商数据进行分析：1.GMV趋势和增长率 2.转化率漏斗 3.客单价分布 4.复购率和用户价值 5.爆款识别和选品建议。",
        "icon": "🛒"
    },
    "🏭 生产质量分析": {
        "desc": "分析良品率、不良品类型、产线效率，支持质量改善",
        "tags": ["制造","质量","生产"],
        "prompt": "请对这份生产质量数据进行分析：1.整体良品率趋势 2.主要不良类型分布（帕累托分析） 3.产线/班次效率对比 4.异常批次识别 5.质量改善优先级建议。",
        "icon": "🏭"
    },
}

def save_custom_template(name:str, desc:str, prompt:str, tags:str):
    """保存用户自定义模板到 session"""
    if "custom_templates" not in st.session_state:
        st.session_state.custom_templates = {}
    st.session_state.custom_templates[name] = {
        "desc": desc, "tags": [t.strip() for t in tags.split(",")],
        "prompt": prompt, "icon": "⭐", "custom": True
    }


def get_ctx_summary():
    parts=[]
    ctx=st.session_state.global_context
    if ctx.get("excel_summary"):  parts.append(f"【Excel】\n{ctx['excel_summary']}")
    if ctx.get("word_content"):   parts.append(f"【Word】\n{ctx['word_content'][:1500]}")
    if ctx.get("ppt_content"):    parts.append(f"【PPT】\n{ctx['ppt_content'][:1500]}")
    if ctx.get("market_data"):    parts.append(f"【股票数据】\n{ctx['market_data']}")
    if ctx.get("fred_data"):      parts.append(f"【宏观数据】\n{ctx['fred_data']}")
    if ctx.get("sec_data"):       parts.append(f"【SEC财报】\n{ctx['sec_data']}")
    if ctx.get("health_summary"): parts.append(f"【数据体检】\n{ctx['health_summary']}")
    if ctx.get("user_notes"):     parts.append(f"【备注】\n{ctx['user_notes']}")
    return "\n\n".join(parts) if parts else "（暂无上下文）"

# =================== 撤销系统 ===================
def push_op(op_name):
    if st.session_state.file_bytes:
        st.session_state.file_bytes_stack.append(st.session_state.file_bytes)
        st.session_state.op_history.append({"op":op_name,"time":datetime.now().strftime("%H:%M:%S")})
        st.session_state.last_op = op_name
        st.session_state.show_undo_bar = True
        if len(st.session_state.file_bytes_stack)>3:
            st.session_state.file_bytes_stack.pop(0)
            st.session_state.op_history.pop(0)

def undo_last():
    if st.session_state.file_bytes_stack:
        st.session_state.file_bytes = st.session_state.file_bytes_stack.pop()
        st.session_state.op_history.pop()
        st.session_state.show_undo_bar = False
        xl=pd.ExcelFile(io.BytesIO(st.session_state.file_bytes))
        st.session_state.df=pd.read_excel(io.BytesIO(st.session_state.file_bytes),sheet_name=xl.sheet_names[0])
        return True
    return False

def show_undo_bar():
    if st.session_state.show_undo_bar and st.session_state.last_op:
        c1,c2=st.columns([5,1])
        with c1:
            st.markdown(f'<div class="undo-bar">↩️ 已执行：<b>{st.session_state.last_op}</b>　按 Alt+U 或点右侧可撤销</div>',unsafe_allow_html=True)
        with c2:
            if st.button("↩️ 撤销",key="global_undo"):
                if undo_last(): st.success("已撤销"); st.rerun()

# =================== ⑤ 大文件采样 ===================
def smart_sample(df:pd.DataFrame, max_rows:int=5000)->tuple:
    """大文件自动采样，返回(采样后df, 是否采样, 原始行数)"""
    if len(df)>max_rows and prefs["sample_large"]:
        sampled=df.sample(n=max_rows, random_state=42)
        return sampled, True, len(df)
    return df, False, len(df)

# =================== AI调用 ===================
@st.cache_data(ttl=3600, show_spinner=False)
def build_full_data_understanding(df:pd.DataFrame)->str:
    df_use, sampled, orig_rows = smart_sample(df)
    parts=[f"行数：{orig_rows}{'（已采样'+str(len(df_use))+'行分析）' if sampled else ''}，列数：{len(df.columns)}",
           f"列名及类型：\n{df.dtypes.to_string()}",
           f"统计摘要：\n{df_use.describe(include='all').to_string()}"]
    num_cols=df_use.select_dtypes(include='number').columns.tolist()
    if num_cols:
        sk=[]
        for col in num_cols:
            s=df_use[col].dropna()
            if len(s)>3:
                sk.append(f"  {col}：偏度={s.skew():.2f}，峰度={s.kurtosis():.2f}，中位数={s.median():.2f}")
        if sk: parts.append("分布特征：\n"+"\n".join(sk))
        if len(num_cols)>=2:
            corr=df_use[num_cols].corr().round(3)
            parts.append(f"相关性矩阵：\n{corr.to_string()}")
            strong=[f"  [{num_cols[i]}]与[{num_cols[j]}]：{'强正' if corr.iloc[i,j]>0 else '强负'}相关（r={corr.iloc[i,j]:.3f}）"
                    for i in range(len(num_cols)) for j in range(i+1,len(num_cols)) if abs(corr.iloc[i,j])>=0.7]
            if strong: parts.append("强相关：\n"+"\n".join(strong))
    cat_cols=df_use.select_dtypes(include='object').columns.tolist()
    if cat_cols:
        ci=[]
        for col in cat_cols[:5]:
            vc=df_use[col].value_counts().head(5)
            ci.append(f"  {col}（{df[col].nunique()}个唯一值）："+", ".join([f"{k}({v}次)" for k,v in vc.items()]))
        parts.append("类别分布：\n"+"\n".join(ci))
    parts.append(f"头部：\n{df.head(5).to_string()}")
    if len(df)>10: parts.append(f"尾部：\n{df.tail(5).to_string()}")
    return "\n\n".join(parts)

def ask_ai(messages:list, system_prompt:str=None, df:pd.DataFrame=None, show_progress:bool=False)->str:
    if not api_key:
        return "⚠️ 请先在侧边栏输入 SiliconFlow API Key"
    ctx=get_ctx_summary()
    df_text=build_full_data_understanding(df) if df is not None else ""
    default_sys=f"""你是专业数据分析师、Excel公式专家和财务建模顾问。
=== 当前会话上下文 ===\n{ctx}
{f"=== Excel完整数据 ===\n{df_text}" if df_text else ""}
规则：涉及列关系引用相关性矩阵数值；公式必须以=开头；用中文回答，简洁专业。"""
    try:
        r=requests.post(api_base,
            headers={"Authorization":f"Bearer {api_key}","Content-Type":"application/json"},
            json={"model":model_name,
                  "messages":[{"role":"system","content":system_prompt or default_sys}]+messages,
                  "temperature":0.5,"max_tokens":2048},timeout=90)
        if r.status_code==200:
            return r.json()["choices"][0]["message"]["content"]
        # ① 错误提示翻译成人话
        code = r.status_code
        try:
            err_body = r.json()
            err_msg  = err_body.get("error",{}).get("message","") or str(err_body)
        except:
            err_msg = r.text
        if code == 401:
            return "❌ API Key 错误或已过期，请在侧边栏重新填写正确的 SiliconFlow API Key"
        elif code == 402:
            return "❌ 账户余额不足，请前往 siliconflow.cn 充值后重试"
        elif code == 429:
            return "❌ 请求太频繁，请稍等几秒后重试"
        elif code == 503 or code == 502:
            return f"❌ 模型【{model_name}】当前繁忙，请稍后重试，或换一个模型试试"
        elif code == 404:
            return f"❌ 模型【{model_name}】不存在或未在硅基流动上线，请换一个模型"
        elif code == 400:
            return f"❌ 请求格式错误：{err_msg[:200]}"
        else:
            return f"❌ 服务异常（{code}），请稍后重试。详情：{err_msg[:200]}"
    except requests.exceptions.Timeout:
        return f"❌ 请求超时（等待超过90秒）。模型【{model_name}】可能正在排队，建议切换到更快的模型或稍后重试"
    except requests.exceptions.ConnectionError:
        return "❌ 网络连接失败，请检查网络后重试"
    except Exception as e:
        return f"❌ 未知错误：{str(e)[:200]}"

# ② 分步进度显示封装
def ask_ai_with_progress(messages:list, steps:list, system_prompt:str=None, df:pd.DataFrame=None)->str:
    """显示分步进度条再调用 AI"""
    container = st.empty()
    progress   = st.progress(0)
    step_count = len(steps)
    for i, step in enumerate(steps):
        container.info(f"⏳ {step}...")
        progress.progress(int((i+1)/step_count*70))
    container.info("⏳ AI 正在生成分析结果，请稍候...")
    result = ask_ai(messages, system_prompt=system_prompt, df=df)
    progress.progress(100)
    container.empty()
    progress.empty()
    return result

# =================== ② AI主动推荐问题 ===================
def generate_ai_suggestions(df:pd.DataFrame)->list:
    """根据数据内容，AI主动推荐最相关的5个分析问题"""
    col_info=f"列名：{', '.join(df.columns.tolist())}\n数值列：{', '.join(df.select_dtypes(include='number').columns.tolist())}\n类别列：{', '.join(df.select_dtypes(include='object').columns.tolist())}"
    sys_p="""你是数据分析专家。根据数据结构，推荐5个最有价值的分析问题。
严格按JSON格式返回，不输出其他内容：
{"questions":["问题1","问题2","问题3","问题4","问题5"]}"""
    raw=ask_ai([{"role":"user","content":f"数据结构：\n{col_info}\n样本：\n{df.head(3).to_string()}\n\n请推荐5个最有价值的分析问题。"}],system_prompt=sys_p)
    try:
        m=re.search(r'\{.*\}',raw,re.DOTALL)
        if m: return json.loads(m.group()).get("questions",[])
    except: pass
    return ["分析数据的整体分布特征","找出数值列中的异常值","各类别的数量分布如何","数值列之间有什么相关性","数据中有什么值得关注的趋势"]

# =================== ③ AI结果自检 ===================
def ai_self_verify(analysis:str, df:pd.DataFrame)->str:
    """让AI审查自己的结论，区分确定结论和推断"""
    sys_p="""你是数据分析质量审核专家。请审查以下分析结论，用中文指出：
1. 哪些结论是基于数据直接计算的（确定）
2. 哪些是推断或假设（需人工验证）
3. 有无明显错误或不合理之处
格式：先列"✅ 确定结论"，再列"⚠️ 需验证"，最后"❌ 疑似错误"（如有）。简洁，每项一行。"""
    return ask_ai([{"role":"user","content":f"待审查的分析结论：\n{analysis}"}],system_prompt=sys_p,df=df)

# =================== 文件解析 ===================
def parse_word(b):
    try:
        from docx import Document
        doc=Document(io.BytesIO(b))
        paras=[p.text for p in doc.paragraphs if p.text.strip()]
        tables=[" | ".join(c.text for c in row.cells) for t in doc.tables for row in t.rows]
        return "\n".join(paras)+("\n\n【表格】\n"+"\n".join(tables) if tables else "")
    except Exception as e: return f"Word解析失败：{e}"

def parse_ppt(b):
    try:
        from pptx import Presentation
        prs=Presentation(io.BytesIO(b))
        slides=[]
        for i,slide in enumerate(prs.slides,1):
            texts=[s.text.strip() for s in slide.shapes if hasattr(s,"text") and s.text.strip()]
            if texts: slides.append(f"第{i}页：{'｜'.join(texts)}")
        return "\n".join(slides)
    except Exception as e: return f"PPT解析失败：{e}"

def build_excel_summary(df,filename):
    return (f"文件：{filename}，行数：{len(df)}，列数：{len(df.columns)}\n"
            f"列名：{', '.join(df.columns.tolist())}\n"
            f"统计：{df.describe().to_string()}\n缺失值：{df.isnull().sum().sum()}")

# =================== 数据体检 ===================
def run_health_check(df):
    issues,warnings,oks=[],[],[]
    miss=df.isnull().sum()
    if miss.sum()==0: oks.append("无缺失值")
    else:
        for col,cnt in miss[miss>0].items():
            pct=cnt/len(df)*100
            msg=f"列[{col}]缺失{cnt}个值（{pct:.1f}%）"
            (issues if pct>30 else warnings).append(msg)
    dup=df.duplicated().sum()
    (issues if dup>0 else oks).append(f"存在{dup}行重复数据" if dup>0 else "无重复行")
    for col in df.select_dtypes(include='number').columns:
        s=df[col].dropna()
        if len(s)<4: continue
        Q1,Q3=s.quantile(0.25),s.quantile(0.75); IQR=Q3-Q1
        if IQR==0: continue
        out=s[(s<Q1-1.5*IQR)|(s>Q3+1.5*IQR)]
        if len(out)>0: warnings.append(f"列[{col}]有{len(out)}个离群值")
    zero_cols=[c for c in df.select_dtypes(include='number').columns if df[c].dropna().eq(0).all()]
    if zero_cols: warnings.append(f"以下列全为零：{', '.join(zero_cols)}")
    for col in df.columns:
        if df[col].dtype==object:
            sample=df[col].dropna().head(20).astype(str)
            if sample.str.match(r'\d{4}[-/]\d{1,2}[-/]\d{1,2}').sum()>len(sample)*0.5:
                try: pd.to_datetime(df[col],errors='raise'); oks.append(f"列[{col}]日期格式正常")
                except: warnings.append(f"列[{col}]日期格式不统一")
    if not oks: oks.append("基础检查通过")
    health_text=f"体检：{len(issues)}个问题，{len(warnings)}个警告\n"
    if issues:   health_text+="问题："+"；".join(issues)+"\n"
    if warnings: health_text+="警告："+"；".join(warnings)
    update_ctx("health_summary",health_text)
    return {"issues":issues,"warnings":warnings,"oks":oks}

def auto_fix(df,fix_type,col=None):
    r=df.copy(); msg=""
    if fix_type=="drop_duplicates":
        b=len(r); r=r.drop_duplicates(); msg=f"已删除{b-len(r)}行重复数据"
    elif fix_type=="fill_missing" and col:
        n=r[col].isnull().sum()
        r[col]=r[col].fillna(r[col].median() if pd.api.types.is_numeric_dtype(r[col]) else r[col].mode()[0])
        msg=f"已填充列[{col}]的{n}个空值"
    elif fix_type=="drop_missing_col" and col:
        r=r.drop(columns=[col]); msg=f"已删除高缺失列[{col}]"
    elif fix_type=="fix_date" and col:
        r[col]=pd.to_datetime(r[col],errors='coerce'); msg=f"已统一列[{col}]日期格式"
    elif fix_type=="strip_strings":
        for c in r.select_dtypes(include='object').columns:
            r[c]=r[c].astype(str).str.strip()
        msg="已去除所有文本列首尾空格"
    return r,msg

# =================== 公式相关 ===================
def nl_to_formula(instruction,df):
    col_info="\n".join([f"- {c}（{df[c].dtype}）：样本{df[c].dropna().head(3).tolist()}" for c in df.columns])
    sys_p='你是Excel公式专家。严格按JSON格式回答，不要输出其他内容：\n{"formula":"=公式","new_col_name":"新列名","explanation":"中文说明","apply_to_all_rows":true}'
    raw=ask_ai([{"role":"user","content":f"数据列：\n{col_info}\n共{len(df)}行，数据从第2行开始。\n指令：{instruction}\n请生成Excel公式。"}],system_prompt=sys_p)
    try:
        m=re.search(r'\{.*\}',raw,re.DOTALL)
        if m: return json.loads(m.group())
        return {"error":raw,"formula":None}
    except: return {"error":raw,"formula":None}

def simulate_formula_result(df, formula_template):
    col_letters={col:get_column_letter(i+1) for i,col in enumerate(df.columns)}
    letter_to_col={v:k for k,v in col_letters.items()}
    results=[]
    for i in range(min(5,len(df))):
        row_num=i+2
        formula=re.sub(r'(\$?[A-Z]{1,3})\$?(\d+)',lambda m2:m2.group(1)+str(row_num),formula_template)
        expr=formula[1:]
        try:
            for letter,col_name in letter_to_col.items():
                val=df[col_name].iloc[i]
                expr=re.sub(rf'\b{letter}{row_num}\b',str(val) if pd.notna(val) else "0",expr)
            # 限制 eval 执行环境，防止注入，只支持基础四则运算
            result=eval(expr, {"__builtins__": None}, {})
            results.append({"行":row_num,"公式":formula,"预期结果":round(float(result),4) if isinstance(result,(int,float)) else result})
        except Exception:
            # 遇到 SUM/VLOOKUP 等 Excel 专属函数，温柔提示而不是崩溃
            results.append({"行":row_num,"公式":formula,"预期结果":"（含Excel专用函数，请在Excel中验证）"})
    return results

def apply_formula_to_excel(file_bytes,sheet_name,col_name,formula_template,df):
    wb=load_workbook(io.BytesIO(file_bytes))
    ws=wb[sheet_name]
    header_row=[cell.value for cell in ws[1]]
    if col_name in header_row: col_idx=header_row.index(col_name)+1
    else:
        col_idx=len(header_row)+1
        ws.cell(row=1,column=col_idx,value=col_name)
    for row_idx in range(2,len(df)+2):
        formula=re.sub(r'(\$?[A-Z]{1,3})\$?(\d+)',lambda m:m.group(1)+str(row_idx),formula_template)
        ws.cell(row=row_idx,column=col_idx,value=formula)
    out=io.BytesIO(); wb.save(out); out.seek(0)
    return out.read()

EXCEL_ERRORS=["#REF!","#VALUE!","#NAME?","#DIV/0!","#N/A","#NULL!","#NUM!"]

def extract_formulas_and_errors(file_bytes):
    wb=load_workbook(io.BytesIO(file_bytes),data_only=False)
    wb_data=load_workbook(io.BytesIO(file_bytes),data_only=True)
    result={"sheets":{},"total_formulas":0,"total_errors":0}
    for sname in wb.sheetnames:
        ws,wsd=wb[sname],wb_data[sname]
        info={"formulas":[],"errors":[]}
        for row in ws.iter_rows():
            for cell in row:
                if cell.value and isinstance(cell.value,str) and cell.value.startswith("="):
                    addr=f"{get_column_letter(cell.column)}{cell.row}"
                    calc=wsd[addr].value
                    result["total_formulas"]+=1
                    err=next((e for e in EXCEL_ERRORS if e in str(calc)),None) if isinstance(calc,str) else None
                    if err:
                        info["errors"].append({"cell":addr,"formula":cell.value,"error_type":err,"sheet":sname})
                        result["total_errors"]+=1
                    else:
                        info["formulas"].append({"cell":addr,"formula":cell.value,"value":calc,"sheet":sname})
        result["sheets"][sname]=info
    return result

def modify_cell(file_bytes,sheet_name,cell_addr,new_value):
    wb=load_workbook(io.BytesIO(file_bytes))
    cell=wb[sheet_name][cell_addr]
    if new_value.startswith("="): cell.value=new_value
    else:
        try: cell.value=float(new_value) if "." in new_value else int(new_value)
        except: cell.value=new_value
    out=io.BytesIO(); wb.save(out); out.seek(0)
    return out.read()

# =================== 数据清洗 & 财务 ===================
def clean_data(df,options):
    log,r=[],df.copy()
    if options.get("drop_duplicates"):
        b=len(r);r=r.drop_duplicates();log.append(f"✅ 删除重复行{b-len(r)}行")
    if options.get("drop_empty_rows"):
        b=len(r);r=r.dropna(how='all');log.append(f"✅ 删除全空行{b-len(r)}行")
    if options.get("fill_numeric_na"):
        for col in r.select_dtypes(include='number').columns:
            n=r[col].isnull().sum()
            if n>0: r[col]=r[col].fillna(r[col].median());log.append(f"✅ [{col}]填充{n}个空值")
    if options.get("strip_strings"):
        for col in r.select_dtypes(include='object').columns:
            r[col]=r[col].astype(str).str.strip()
        log.append("✅ 文本去首尾空格")
    if not log: log.append("ℹ️ 未执行任何操作")
    return r,log

def compute_metrics(df):
    metrics={}
    for col in df.select_dtypes(include='number').columns:
        s=df[col].dropna()
        if not len(s): continue
        m={"总计":s.sum(),"均值":s.mean(),"最大值":s.max(),"最小值":s.min(),"标准差":s.std()}
        if len(s)>=2 and s.iloc[0]!=0:
            m["期末vs期初"]=f"{((s.iloc[-1]-s.iloc[0])/abs(s.iloc[0])*100):.1f}%"
        metrics[col]=m
    return metrics

def apply_financial_template(df,template):
    num_cols=df.select_dtypes(include='number').columns.tolist()
    if template=="同比环比分析":
        if not num_cols: return {"error":"需要至少一个数值列"}
        r=df.copy()
        for col in num_cols[:3]:
            r[f"{col}_环比%"]=df[col].pct_change()*100
            r[f"{col}_同比%"]=df[col].pct_change(periods=12)*100 if len(df)>12 else None
        return {"df":r,"desc":"已计算环比和同比变化率（%）"}
    prompts={"利润率分解":f"数据列：{', '.join(df.columns)}。识别收入、成本、利润列，计算毛利率、净利率、费用率，给出利润结构分析。",
             "DCF 估值":f"数据列：{', '.join(df.columns)}。识别现金流列，计算DCF估值（折现率10%，永续增长率3%），说明过程和结论。",
             "销售漏斗分析":f"数据列：{', '.join(df.columns)}，样本：{df.head(3).to_string()}。识别各阶段转化率，找出最大流失环节。"}
    if template in prompts: return {"need_ai":True,"prompt":prompts[template]}
    return {"error":"未知模板"}

def explain_chart(df,x_col,y_col,chart_type):
    y=df[y_col].dropna()
    summary=(f"图表类型：{chart_type}，X:{x_col}，Y:{y_col}\n"
             f"均值={y.mean():.2f}，最大={y.max():.2f}，最小={y.min():.2f}\n"
             f"前5行：{df[[x_col,y_col]].head(5).to_string(index=False) if x_col in df.columns else ''}")
    return ask_ai([{"role":"user","content":f"请用2-4句解读此图表，指出规律、峰值、异常，给一条可操作建议：\n{summary}"}])

def compare_dataframes(df1,df2,n1,n2):
    result={"col_added":[],"col_removed":[],"col_common":[],"row_added":0,"row_removed":0,"value_changes":[],"summary":""}
    c1,c2=set(df1.columns),set(df2.columns)
    result["col_added"]=list(c2-c1);result["col_removed"]=list(c1-c2);result["col_common"]=list(c1&c2)
    result["row_added"]=max(0,len(df2)-len(df1));result["row_removed"]=max(0,len(df1)-len(df2))
    min_rows=min(len(df1),len(df2));changes=[]
    for col in result["col_common"][:10]:
        for i in range(min(min_rows,100)):
            v1,v2=df1[col].iloc[i],df2[col].iloc[i]
            if pd.isna(v1) and pd.isna(v2): continue
            if str(v1)!=str(v2): changes.append({"行":i+2,"列":col,f"{n1}值":v1,f"{n2}值":v2})
    result["value_changes"]=changes[:50]
    result["summary"]=(f"{n1}({df1.shape[0]}行) vs {n2}({df2.shape[0]}行)\n"
                       f"新增列：{result['col_added'] or '无'}，删除列：{result['col_removed'] or '无'}\n"
                       f"发现{len(changes)}处数值变化")
    return result

def generate_report_markdown(df,health_report,ai_analysis,filename,chart_count=0)->str:
    now=datetime.now().strftime("%Y-%m-%d %H:%M")
    lines=[f"# 数据分析报告",f"**文件：** {filename}　　**生成时间：** {now}","","---",
           "## 一、数据概况",f"- 行数：{len(df):,}　列数：{len(df.columns)}",
           f"- 缺失值：{df.isnull().sum().sum():,}　重复行：{df.duplicated().sum():,}",
           f"- 本次生成图表：{chart_count} 张","",
           "## 二、数据体检结果"]
    if health_report:
        for item in health_report.get("issues",[]): lines.append(f"- 🔴 {item}")
        for item in health_report.get("warnings",[]): lines.append(f"- 🟡 {item}")
        for item in health_report.get("oks",[]): lines.append(f"- 🟢 {item}")
    lines+=["","## 三、统计摘要","```",df.describe().to_string(),"```","",
            "## 四、AI 分析洞察",ai_analysis or "（未生成）","","---",
            f"*本报告由 AI Excel 分析助手自动生成 · {now}*"]
    return "\n".join(lines)

# =================== 金融数据 ===================
def fetch_quote(symbol):
    if not alpha_key: return {"error":"需要Alpha Vantage Key"}
    try:
        r=requests.get(f"https://www.alphavantage.co/query?function=GLOBAL_QUOTE&symbol={symbol}&apikey={alpha_key}",timeout=15)
        q=r.json().get("Global Quote",{})
        if not q: return {"error":"无数据"}
        return {"symbol":q.get("01. symbol"),"price":q.get("05. price"),"change":q.get("09. change"),
                "change_pct":q.get("10. change percent"),"volume":q.get("06. volume"),"date":q.get("07. latest trading day")}
    except Exception as e: return {"error":str(e)}

def fetch_income(symbol):
    if not alpha_key: return {"error":"需要Alpha Vantage Key"}
    try:
        r=requests.get(f"https://www.alphavantage.co/query?function=INCOME_STATEMENT&symbol={symbol}&apikey={alpha_key}",timeout=20)
        data=r.json()
        if "annualReports" not in data: return {"error":str(list(data.keys()))}
        return {"reports":[{"年份":x.get("fiscalDateEnding","")[:4],"总收入":x.get("totalRevenue"),
                             "净利润":x.get("netIncome"),"毛利润":x.get("grossProfit")} for x in data["annualReports"][:3]]}
    except Exception as e: return {"error":str(e)}

def fetch_price_history(symbol,days=90):
    if not alpha_key: return pd.DataFrame()
    try:
        r=requests.get(f"https://www.alphavantage.co/query?function=TIME_SERIES_DAILY&symbol={symbol}&outputsize=compact&apikey={alpha_key}",timeout=20)
        ts=r.json().get("Time Series (Daily)",{})
        rows=[{"date":pd.to_datetime(d),"open":float(v["1. open"]),"high":float(v["2. high"]),
               "low":float(v["3. low"]),"close":float(v["4. close"]),"volume":int(v["5. volume"])}
              for d,v in list(ts.items())[:days]]
        return pd.DataFrame(rows).sort_values("date")
    except: return pd.DataFrame()

def fetch_fred(series_id,limit=30):
    if not fred_key: return pd.DataFrame(),"需要FRED Key"
    try:
        r=requests.get(f"https://api.stlouisfed.org/fred/series/observations?series_id={series_id}&api_key={fred_key}&file_type=json&sort_order=desc&limit={limit}",timeout=15)
        obs=r.json().get("observations",[])
        rows=[{"日期":o["date"],"数值":float(o["value"])} for o in obs if o["value"]!="."]
        return pd.DataFrame(rows),None
    except Exception as e: return pd.DataFrame(),str(e)

def fetch_sec(cik):
    try:
        r=requests.get(f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik.zfill(10)}.json",
                       headers={"User-Agent":"DataTool contact@example.com"},timeout=20)
        if r.status_code!=200: return {"error":f"HTTP{r.status_code}"}
        data=r.json()
        facts=data.get("facts",{}).get("us-gaap",{})
        rev=[x for x in facts.get("Revenues",{}).get("units",{}).get("USD",[]) if x.get("form")=="10-K"][-5:]
        ni=[x for x in facts.get("NetIncomeLoss",{}).get("units",{}).get("USD",[]) if x.get("form")=="10-K"][-5:]
        return {"company":data.get("entityName",""),"revenues":[{"end":x["end"],"value":x["val"]} for x in rev],
                "net_income":[{"end":x["end"],"value":x["val"]} for x in ni]}
    except Exception as e: return {"error":str(e)}

# =================== ④ 数据合并 ===================
def merge_excels(file_list: list, merge_type: str) -> pd.DataFrame:
    """
    合并多个 Excel 文件或 Sheet
    merge_type: 'vertical'（纵向堆叠）| 'horizontal'（横向拼接）
    file_list: [(filename, dataframe), ...]
    """
    dfs = []
    for fname, df_item in file_list:
        df_item = df_item.copy()
        if merge_type == "vertical":
            df_item["来源文件"] = fname  # 标记来源
        dfs.append(df_item)
    if not dfs:
        return pd.DataFrame()
    if merge_type == "vertical":
        return pd.concat(dfs, ignore_index=True, sort=False)
    else:
        return pd.concat(dfs, axis=1)

def merge_sheets(file_bytes: bytes, merge_type: str) -> pd.DataFrame:
    """把同一个 Excel 文件的所有 Sheet 合并"""
    xl  = pd.ExcelFile(io.BytesIO(file_bytes))
    dfs = []
    for sname in xl.sheet_names:
        df_s = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sname)
        if merge_type == "vertical":
            df_s["来源Sheet"] = sname
        dfs.append(df_s)
    if not dfs:
        return pd.DataFrame()
    if merge_type == "vertical":
        return pd.concat(dfs, ignore_index=True, sort=False)
    else:
        return pd.concat(dfs, axis=1)

# =================== ⑤ 图表导出 PNG ===================
def get_chart_download_bytes(fig) -> bytes:
    """把 Plotly 图表转为 PNG 字节（需要 kaleido）"""
    try:
        import kaleido  # noqa
        img_bytes = fig.to_image(format="png", width=1200, height=700, scale=2)
        return img_bytes
    except ImportError:
        return None

# =================== ⑥ 数据脱敏 ===================
MASK_PATTERNS = {
    "手机号":    (r'1[3-9]\d{9}',         lambda m: m.group()[:3]+"****"+m.group()[-4:]),
    "身份证":    (r'\d{17}[\dXx]',         lambda m: m.group()[:6]+"********"+m.group()[-4:]),
    "邮箱":      (r'[\w.+-]+@[\w-]+\.\w+', lambda m: m.group()[0]+"***@"+m.group().split("@")[1]),
    "银行卡":    (r'\d{16,19}',            lambda m: m.group()[:4]+"****"+m.group()[-4:]),
    "姓名(2字)":(r'[\u4e00-\u9fff]{2}',   lambda m: m.group()[0]+"*"),
    "姓名(3字)":(r'[\u4e00-\u9fff]{3}',   lambda m: m.group()[0]+"**"),
}

def detect_sensitive_columns(df: pd.DataFrame) -> dict:
    """自动检测含有敏感信息的列，返回 {列名: [命中类型]}"""
    result = {}
    for col in df.select_dtypes(include='object').columns:
        hits = []
        sample = df[col].dropna().astype(str).head(20)
        for mask_type, (pattern, _) in MASK_PATTERNS.items():
            matched = sample.str.contains(pattern, regex=True).sum()
            if matched >= len(sample) * 0.3:  # 30%以上命中则认定
                hits.append(mask_type)
        if hits:
            result[col] = hits
    return result

def mask_column(series: pd.Series, mask_type: str) -> pd.Series:
    """对一列数据执行脱敏"""
    if mask_type not in MASK_PATTERNS:
        return series
    pattern, replacer = MASK_PATTERNS[mask_type]
    return series.astype(str).str.replace(pattern, replacer, regex=True)

def mask_dataframe(df: pd.DataFrame, col_mask_map: dict) -> pd.DataFrame:
    """批量脱敏，col_mask_map: {列名: 脱敏类型}"""
    result = df.copy()
    for col, mask_type in col_mask_map.items():
        if col in result.columns:
            result[col] = mask_column(result[col], mask_type)
    return result

# =================== 离群值标红 ===================
def highlight_outliers(df:pd.DataFrame):
    """返回带样式的 DataFrame，数值列离群值标红"""
    num_cols=df.select_dtypes(include='number').columns.tolist()
    outlier_mask=pd.DataFrame("",index=df.index,columns=df.columns)
    for col in num_cols:
        s=df[col].dropna()
        if len(s)<4: continue
        Q1,Q3=s.quantile(0.25),s.quantile(0.75); IQR=Q3-Q1
        if IQR==0: continue
        mask=(df[col]<Q1-1.5*IQR)|(df[col]>Q3+1.5*IQR)
        outlier_mask.loc[mask,col]="background-color:#fff3e0;color:#e65100;font-weight:bold"
    return df.style.apply(lambda _:outlier_mask,axis=None)

# ★ 优化②：页面标题 + 说明 + 下一步引导
PAGE_META = {
    "🏥 数据体检":      ("🏥 数据体检",      "自动检测数据质量问题，一键修复",           "✍️ 自然语言写公式", "体检完成后，用自然语言让 AI 写公式"),
    "✍️ 自然语言写公式": ("✍️ 自然语言写公式", "用中文描述计算需求，AI 生成公式写入文件",   "📈 可视化图表",     "公式写好后，生成图表看趋势"),
    "📋 数据预览":      ("📋 数据预览",       "查看完整数据，离群值自动标红",              "🧹 数据清洗",       "发现问题后，去清洗数据"),
    "🧹 数据清洗":      ("🧹 数据清洗",       "删除重复行、填充空值、统一格式",            "🏥 数据体检",       "清洗完后重新体检，确认问题解决"),
    "📈 可视化图表":    ("📈 可视化图表",      "生成图表，AI 自动解读趋势和规律",           "🤖 AI 对话 & 报告", "看完图表，让 AI 生成完整分析报告"),
    "🔀 数据透视表":    ("🔀 数据透视表",      "拖拽配置分组汇总，一键生成透视分析",        "📈 可视化图表",     "透视完后，生成图表可视化结果"),
    "🆚 数据对比":      ("🆚 数据对比",        "上传两个版本，自动找出所有差异",            "🤖 AI 对话 & 报告", "对比完后，让 AI 解读变化原因"),
    "💰 财务模板":      ("💰 财务模板",        "内置同比环比、DCF、利润率等财务分析模板",   "🤖 AI 对话 & 报告", "模板分析完后，导出专业报告"),
    "🌐 实时金融数据":  ("🌐 实时金融数据",    "拉取股票行情、财报、宏观经济数据",          "🤖 AI 对话 & 报告", "数据拉取后，让 AI 结合你的数据分析"),
    "🤖 AI 对话 & 报告":("🤖 AI 对话 & 报告", "跨文件统一对话，导出专业分析报告",          "📖 新手教程",       "不知道怎么用？看新手教程"),
    "🌍 翻译 & 文本":   ("🌍 翻译 & 文本",    "翻译文本、Excel 列批量翻译、多语言报告",    "🤖 AI 对话 & 报告", "翻译完后，让 AI 分析翻译后的内容"),
    "📦 分析模板市场":  ("📦 分析模板市场",    "选择行业模板，一键完成专业分析",            "🤖 AI 对话 & 报告", "模板分析完后，导出报告"),
    "🔗 数据合并":      ("🔗 数据合并",        "多个 Excel 文件或 Sheet 合并成一张表",      "🏥 数据体检",       "合并完后，体检合并结果"),
    "🔒 数据脱敏":      ("🔒 数据脱敏",        "自动检测手机号、身份证等敏感信息并打码",    "📋 数据预览",       "脱敏完后，预览确认效果"),
    "📖 新手教程":      ("📖 新手教程",        "3分钟上手指南 + 示例数据 + 常见问题",       "🏥 数据体检",       "看完教程，上传文件开始体验"),
}

def show_page_header(page_key:str):
    """显示页面大标题、说明和下一步引导"""
    if page_key not in PAGE_META:
        return
    title, desc, next_page, next_hint = PAGE_META[page_key]
    st.markdown(f"## {title}")
    st.caption(desc)
    # 下一步引导放在右侧
    col_space, col_next = st.columns([3, 1])
    with col_next:
        if st.button(f"下一步：{next_page} →", key=f"next_{page_key}", use_container_width=True):
            st.session_state.nav_page = next_page
            st.rerun()
    st.caption(f"💡 {next_hint}")
    st.divider()

# ======================================================
#              文件上传
# ======================================================
col_up1,col_up2,col_up3,col_up4=st.columns(4)
with col_up1: excel_file=st.file_uploader(t("upload_main"),type=["xlsx","xls"],key="excel_up")
with col_up2: compare_file=st.file_uploader(t("upload_compare"),type=["xlsx","xls"],key="compare_up")
with col_up3: word_file=st.file_uploader(t("upload_word"),type=["docx"],key="word_up")
with col_up4: ppt_file=st.file_uploader(t("upload_ppt"),type=["pptx"],key="ppt_up")

if excel_file:
    fb=excel_file.read(); excel_file.seek(0)
    if st.session_state.get("file_name")!=excel_file.name:
        st.session_state.file_bytes=fb; st.session_state.file_name=excel_file.name
        st.session_state.formula_scan=None; st.session_state.chat_history=[]
        st.session_state.nl_formula_history=[]; st.session_state.op_history=[]
        st.session_state.file_bytes_stack=[]; st.session_state.show_undo_bar=False
        st.session_state.chart_history=[]; st.session_state.suggestions_generated=False
        xl=pd.ExcelFile(io.BytesIO(fb))
        df_r=pd.read_excel(io.BytesIO(fb),sheet_name=xl.sheet_names[0])
        st.session_state.df=df_r
        update_ctx("excel_summary",build_excel_summary(df_r,excel_file.name))
        update_ctx("excel_filename",excel_file.name)
        st.session_state.health_report=run_health_check(df_r)
        # ★ 优化①：上传后自动跳转到数据体检页
        st.session_state.nav_page = "🏥 数据体检"
        st.session_state.current_page = "main"
        st.session_state.upload_just_done = True  # 标记刚上传完

if compare_file:
    cb=compare_file.read()
    if st.session_state.get("compare_name")!=compare_file.name:
        xl2=pd.ExcelFile(io.BytesIO(cb))
        st.session_state.compare_df=pd.read_excel(io.BytesIO(cb),sheet_name=xl2.sheet_names[0])
        st.session_state.compare_name=compare_file.name

if word_file: update_ctx("word_content",parse_word(word_file.read())); update_ctx("word_filename",word_file.name)
if ppt_file:  update_ctx("ppt_content",parse_ppt(ppt_file.read()));   update_ctx("ppt_filename",ppt_file.name)

ctx=st.session_state.global_context
df=st.session_state.get("df")

# 撤销提示条
show_undo_bar()

# ======================================================
#              ★ 引导页
# ======================================================
if st.session_state.current_page=="home" and df is None:
    if prefs.get("language","中文")=="English":
        st.markdown("## 👋 Welcome to AI Excel Analyst")
        st.markdown("**Upload an Excel file, then choose what you want to do.**")
        st.divider()
        g1,g2,g3,g4,g5=st.columns(5)
        cards=[(g1,"📊","Analyze My Data","AI reads your data and answers any question","analyze"),
               (g2,"🏥","Check Data Quality","Find missing values, duplicates, outliers — fix with one click","health"),
               (g3,"🆚","Compare Two Files","Upload two versions and find all differences","compare"),
               (g4,"📈","Get Market Data","Stock prices, financial statements, macroeconomic data","market"),
               (g5,"📄","Generate Report","Package analysis results into a professional report","report")]
        for col,icon,title,desc,page in cards:
            with col:
                st.markdown(f'<div class="guide-card"><div style="font-size:2.5rem">{icon}</div><div style="font-weight:700;font-size:1rem;margin:8px 0">{title}</div><div style="font-size:0.82rem;color:#666">{desc}</div></div>',unsafe_allow_html=True)
                if st.button(f"Start →",key=f"guide_{page}",use_container_width=True):
                    st.session_state.current_page=page; st.rerun()
        st.divider()
        st.markdown("**💡 Tip: Upload an Excel file first — the tool will auto-run a health check and suggest analysis directions.**")
    else:
        st.markdown("## 👋 欢迎使用 AI Excel 分析助手")
        st.markdown("**上传 Excel 文件后，选择你想做的事情，我来帮你完成。**")
        st.divider()
        g1,g2,g3,g4,g5=st.columns(5)
        cards=[(g1,"📊","分析我的数据","AI自动读懂你的数据，回答任何问题","analyze"),
               (g2,"🏥","检查数据质量","自动发现缺失值、重复行、异常值，一键修复","health"),
               (g3,"🆚","对比两个文件","上传两个版本，自动找出所有差异","compare"),
               (g4,"📈","拉取市场数据","获取股票行情、财务报表、宏观经济数据","market"),
               (g5,"📄","生成分析报告","把数据分析结果打包成专业报告","report")]
        for col,icon,title,desc,page in cards:
            with col:
                st.markdown(f'<div class="guide-card"><div style="font-size:2.5rem">{icon}</div><div style="font-weight:700;font-size:1rem;margin:8px 0">{title}</div><div style="font-size:0.82rem;color:#666">{desc}</div></div>',unsafe_allow_html=True)
                if st.button(f"开始 →",key=f"guide_{page}",use_container_width=True):
                    st.session_state.current_page=page; st.rerun()
        st.divider()
        st.markdown("**💡 新手建议：先上传一个 Excel 文件，工具会自动帮你做数据体检并推荐分析方向。**")
    st.stop()

# 状态栏
if df is not None:
    is_en = prefs.get("language","中文")=="English"
    loaded=[]
    if ctx.get("excel_summary"):  loaded.append(f"📊 {ctx.get('excel_filename','Excel')}")
    if st.session_state.compare_df is not None:
        loaded.append(f"📊 {st.session_state.compare_name}({'Compare' if is_en else '对比'})")
    if ctx.get("word_content"):   loaded.append(f"📝 {ctx.get('word_filename','Word')}")
    if ctx.get("ppt_content"):    loaded.append(f"📑 {ctx.get('ppt_filename','PPT')}")
    if ctx.get("market_data"):    loaded.append("📈 " + ("Stocks" if is_en else "股票"))
    if ctx.get("fred_data"):      loaded.append("🏦 FRED")
    if ctx.get("sec_data"):       loaded.append("🏢 SEC")

    if len(df)>10000 and prefs["sample_large"]:
        st.warning(f"⚡ {'Large file mode: ' if is_en else '大文件模式：'}{len(df):,} {'rows — AI will sample 5,000 rows.' if is_en else '行，AI分析将自动采样5000行，结果为近似值。'}")

    # 状态栏：已加载 + 回主页 + ★固定下载按钮
    cs1, cs2, cs3 = st.columns([3, 1, 1])
    with cs1:
        st.success(f"{'✅ Loaded: ' if is_en else '✅ 已加载：'}{' | '.join(loaded)}")
    with cs2:
        if st.button(t("back_home"), use_container_width=True):
            st.session_state.current_page="home"; st.rerun()
    with cs3:
        # ★ 第二层优化：固定下载按钮始终可见
        if st.session_state.file_bytes:
            st.download_button(
                "📥 下载当前文件",
                data=st.session_state.file_bytes,
                file_name=f"modified_{st.session_state.file_name}",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

    # ★ 第二层优化：三个快速操作大按钮
    st.markdown("**⚡ 快速操作：**")
    qa1, qa2, qa3 = st.columns(3)
    with qa1:
        if st.button("🤖 让 AI 分析这份数据", use_container_width=True, type="primary"):
            st.session_state.nav_page = "🤖 AI 对话 & 报告"
            st.session_state.pending_question = "请综合分析这份数据，给出关键发现和建议。"
            st.rerun()
    with qa2:
        if st.button("📈 快速生成图表", use_container_width=True):
            st.session_state.nav_page = "📈 可视化图表"
            st.rerun()
    with qa3:
        if st.button("🏥 查看数据体检报告", use_container_width=True):
            st.session_state.nav_page = "🏥 数据体检"
            st.rerun()

    # ★ 第三层优化：工作流步骤向导
    WORKFLOW_STEPS = [
        ("🏥 数据体检",       "体检"),
        ("🧹 数据清洗",       "清洗"),
        ("✍️ 自然语言写公式",  "写公式"),
        ("📈 可视化图表",     "图表"),
        ("🤖 AI 对话 & 报告", "导出报告"),
    ]
    current_step_idx = next(
        (i for i, (page, _) in enumerate(WORKFLOW_STEPS)
         if page == st.session_state.nav_page), -1
    )
    st.markdown("**📋 推荐分析流程：**")
    step_cols = st.columns(len(WORKFLOW_STEPS))
    for i, (col, (page, label)) in enumerate(zip(step_cols, WORKFLOW_STEPS)):
        with col:
            if i == current_step_idx:
                # 当前步骤：蓝色高亮，仍可点击
                if st.button(f"▶ {label}", key=f"wf_{i}",
                             use_container_width=True, type="primary"):
                    st.session_state.nav_page = page
                    st.rerun()
            elif i < current_step_idx:
                # 已过步骤：绿色，可以点击回去
                if st.button(f"✅ {label}", key=f"wf_{i}",
                             use_container_width=True):
                    st.session_state.nav_page = page
                    st.rerun()
            else:
                # 未来步骤：普通按钮
                if st.button(label, key=f"wf_{i}",
                             use_container_width=True):
                    st.session_state.nav_page = page
                    st.rerun()

    with st.expander(t("preview"), expanded=False):
        c1,c2,c3=st.columns(3)
        c1.metric("行数",f"{len(df):,}")
        c2.metric("缺失值",f"{df.isnull().sum().sum():,}")
        c3.metric("重复行",f"{df.duplicated().sum():,}")
        st.dataframe(df.head(10),use_container_width=True,height=200)

    # AI主动推荐问题
    if not st.session_state.suggestions_generated and api_key:
        with st.spinner("AI 正在根据你的数据生成分析建议..."):
            st.session_state.ai_suggestions=generate_ai_suggestions(df)
            st.session_state.suggestions_generated=True

    if st.session_state.ai_suggestions:
        st.markdown(f"**{t('ai_suggest')}**")
        sg_cols=st.columns(len(st.session_state.ai_suggestions))
        for i,(col,q) in enumerate(zip(sg_cols,st.session_state.ai_suggestions)):
            with col:
                if st.button(q[:30]+"..." if len(q)>30 else q,key=f"sg_{i}",use_container_width=True):
                    st.session_state.pending_question=q
                    st.session_state.nav_page="🤖 AI 对话 & 报告"
                    st.rerun()

st.divider()

# ======================================================
#              侧边栏导航菜单
# ======================================================
with st.sidebar:
    st.divider()
    st.markdown("### 🗂️ 功能菜单")

    NAV_GROUPS = {
        "📊 数据处理": [
            "🏥 数据体检",
            "📋 数据预览",
            "🧹 数据清洗",
            "🔗 数据合并",
            "🔒 数据脱敏",
        ],
        "🤖 AI 分析": [
            "✍️ 自然语言写公式",
            "🤖 AI 对话 & 报告",
            "💰 财务模板",
            "📦 分析模板市场",
        ],
        "📈 可视化": [
            "📈 可视化图表",
            "🔀 数据透视表",
        ],
        "🔧 高级功能": [
            "🆚 数据对比",
            "🌍 翻译 & 文本",
            "🌐 实时金融数据",
        ],
        "📖 帮助": [
            "📖 新手教程",
        ],
    }

    # 把所有页面名展平，用于 index 定位
    ALL_PAGES = [p for pages in NAV_GROUPS.values() for p in pages]

    # 初始化当前选中页
    if "nav_page" not in st.session_state:
        st.session_state.nav_page = "🏥 数据体检"

    # 渲染分组菜单
    for group, pages in NAV_GROUPS.items():
        st.markdown(f"**{group}**")
        for page in pages:
            is_active = st.session_state.nav_page == page
            btn_style = "primary" if is_active else "secondary"
            if st.button(page, key=f"nav_{page}", use_container_width=True, type=btn_style):
                st.session_state.nav_page = page
                st.rerun()
        st.markdown("")  # 分组间距

current_page = st.session_state.nav_page
df = st.session_state.get("df")
ctx = st.session_state.global_context

# ★ 第二层优化：全局迷你 AI 对话框（每页底部固定显示）
def show_mini_chat():
    """在每个页面底部显示迷你 AI 对话框，随时提问不需要切换页面"""
    if df is None or not api_key:
        return
    st.divider()
    with st.expander("💬 随时问 AI（无需切换页面）", expanded=False):
        mini_q = st.text_input("快速提问", placeholder="例如：这份数据有什么异常？帮我总结关键指标...",
                               key=f"mini_chat_{current_page}")
        mc1, mc2 = st.columns([4,1])
        with mc2:
            send = st.button("发送", key=f"mini_send_{current_page}", type="primary", use_container_width=True)
        if send and mini_q.strip():
            with st.spinner("AI 回答中..."):
                reply = ask_ai([{"role":"user","content":mini_q}], df=df)
            st.markdown(f'<div class="chat-ai">🤖 {reply}</div>', unsafe_allow_html=True)
            # 同步到主对话历史
            st.session_state.chat_history.append({"role":"user","content":f"[来自{current_page}页] {mini_q}"})
            st.session_state.chat_history.append({"role":"assistant","content":reply})



# ==================== 数据体检 ====================
if current_page == "🏥 数据体检":
    show_page_header("🏥 数据体检")
    st.subheader("🏥 数据体检报告")
    if df is None:
        st.info("请先上传 Excel 文件")
    else:
        report=st.session_state.get("health_report")
        if report is None:
            if st.button("🔍 立即体检",type="primary"):
                report=run_health_check(df); st.session_state.health_report=report
        if report:
            c1,c2,c3=st.columns(3)
            c1.metric("🔴 问题",len(report["issues"]))
            c2.metric("🟡 警告",len(report["warnings"]))
            c3.metric("🟢 正常",len(report["oks"]))
            st.divider()
            if report["issues"] or report["warnings"]:
                st.markdown("**点击右侧按钮可一键修复：**")
            for item in report["issues"]:
                cm,cf=st.columns([5,1])
                with cm: st.markdown(f'<div class="health-bad">🔴 {item}</div>',unsafe_allow_html=True)
                with cf:
                    if "重复" in item:
                        if st.button("修复",key=f"fix_{hash(item)}"):
                            push_op("删除重复行")
                            fixed,msg=auto_fix(df,"drop_duplicates")
                            st.session_state.df=fixed
                            update_ctx("excel_summary",build_excel_summary(fixed,ctx.get("excel_filename","")))
                            st.session_state.health_report=run_health_check(fixed)
                            st.success(msg); st.rerun()
                    elif "缺失" in item:
                        cn=re.search(r'\[(.+?)\]',item)
                        cn=cn.group(1) if cn else None
                        if cn:
                            pct=df[cn].isnull().sum()/len(df)*100
                            fl="删除列" if pct>50 else "填充"
                            ft="drop_missing_col" if pct>50 else "fill_missing"
                            if st.button(fl,key=f"fix_{hash(item)}"):
                                push_op(f"{fl}[{cn}]")
                                fixed,msg=auto_fix(df,ft,cn)
                                st.session_state.df=fixed
                                st.session_state.health_report=run_health_check(fixed)
                                st.success(msg); st.rerun()
            for item in report["warnings"]:
                cm,cf=st.columns([5,1])
                with cm: st.markdown(f'<div class="health-warn">🟡 {item}</div>',unsafe_allow_html=True)
                with cf:
                    if "日期" in item:
                        cn=re.search(r'\[(.+?)\]',item)
                        cn=cn.group(1) if cn else None
                        if cn and st.button("统一",key=f"fix_{hash(item)}"):
                            push_op(f"统一日期[{cn}]")
                            fixed,msg=auto_fix(df,"fix_date",cn)
                            st.session_state.df=fixed
                            st.session_state.health_report=run_health_check(fixed)
                            st.success(msg); st.rerun()
                    elif "缺失" in item:
                        cn=re.search(r'\[(.+?)\]',item)
                        cn=cn.group(1) if cn else None
                        if cn and st.button("填充",key=f"fix_{hash(item)}"):
                            push_op(f"填充[{cn}]")
                            fixed,msg=auto_fix(df,"fill_missing",cn)
                            st.session_state.df=fixed
                            st.session_state.health_report=run_health_check(fixed)
                            st.success(msg); st.rerun()
                    else:
                        st.write("")
            for item in report["oks"]:
                st.markdown(f'<div class="health-ok">🟢 {item}</div>',unsafe_allow_html=True)
            st.divider()
            if st.button("🤖 AI给出改善方案",type="primary"):
                issues_text="\n".join(report["issues"]+report["warnings"])
                with st.spinner("AI分析中..."):
                    reply=ask_ai([{"role":"user","content":f"数据体检发现：\n{issues_text}\n\n请逐一给出具体修复建议和优先级。"}],df=df)
                st.markdown(f'<div class="insight-box">💡 {reply}</div>',unsafe_allow_html=True)
                # ③ AI自检
                with st.spinner("AI自检结论中..."):
                    verify=ai_self_verify(reply,df)
                st.markdown(f'<div class="verify-box">🔍 <b>AI自检：</b><br>{verify}</div>',unsafe_allow_html=True)
        if st.button("🔄 重新体检"):
            st.session_state.health_report=run_health_check(df); st.rerun()
    show_mini_chat()

# ==================== 自然语言写公式 ====================
if current_page == "✍️ 自然语言写公式":
    show_page_header("✍️ 自然语言写公式")
    st.subheader("✍️ 自然语言写公式")
    st.caption("用中文描述计算需求 → AI生成公式 → 模拟计算预览 → 确认写入")
    if df is None:
        st.info("请先上传 Excel 文件")
    else:
        with st.expander("📋 当前数据列"):
            st.dataframe(pd.DataFrame({"列名":df.columns,"类型":df.dtypes.values,
                "样本值":[str(df[c].dropna().head(3).tolist()) for c in df.columns]}),use_container_width=True)
        st.write("**快捷指令：**")
        q1,q2,q3,q4=st.columns(4)
        shortcuts={"计算增长率":"计算每行数值列相对上一行的增长率百分比",
                   "累计求和":"对第一个数值列计算累计求和生成新列",
                   "同比变化":"计算每个数值列与12行前数据的同比变化率",
                   "条件标记":"如果第一个数值列大于均值显示高于均值否则显示低于均值"}
        for btn,(label,hint) in zip([q1,q2,q3,q4],shortcuts.items()):
            if btn.button(label,key=f"sc_{label}"):
                st.session_state.nl_input=hint
        nl_default=st.session_state.pop("nl_input","")
        nl_instruction=st.text_area("描述你的计算需求",value=nl_default,
            placeholder="例如：计算销售额除以数量得到单价\n例如：如果利润大于0显示盈利否则亏损",height=90)
        if st.button("🤖 生成公式并预览",type="primary"):
            if not nl_instruction.strip(): st.warning("请描述需求")
            elif not api_key: st.error("请填入API Key")
            else:
                with st.spinner("AI生成公式..."):
                    result=nl_to_formula(nl_instruction,df)
                if result.get("formula"):
                    st.session_state.nl_formula_result=result
                    st.markdown(f'<div class="formula-applied">📐 <b>公式：</b><code>{result["formula"]}</code><br>📝 <b>说明：</b>{result.get("explanation","")}<br>📌 <b>写入列：</b>{result.get("new_col_name","新列")}</div>',unsafe_allow_html=True)
                    previews=simulate_formula_result(df,result["formula"])
                    if previews:
                        st.markdown("**📊 写入前预览（模拟计算前5行）：**")
                        st.dataframe(pd.DataFrame(previews),use_container_width=True)
                        st.caption("✅ 预期结果正确后，再点击下方写入按钮")
                else:
                    st.error(f"生成失败：{result.get('error','')}"); st.session_state.nl_formula_result=None
        if st.session_state.get("nl_formula_result") and st.session_state.file_bytes:
            result=st.session_state.nl_formula_result
            xl_sheets=pd.ExcelFile(io.BytesIO(st.session_state.file_bytes)).sheet_names
            target_sheet=st.selectbox("写入工作表",xl_sheets,key="nl_sheet")
            if st.button("✅ 确认写入 Excel",type="primary"):
                col_name=result.get("new_col_name",result.get("target_col","AI计算列"))
                formula=result.get("formula","")
                try:
                    push_op(f"写入公式{formula}到列[{col_name}]")
                    new_bytes=apply_formula_to_excel(st.session_state.file_bytes,target_sheet,col_name,formula,df)
                    st.session_state.file_bytes=new_bytes
                    st.session_state.nl_formula_history.append({"指令":nl_instruction,"公式":formula,"列名":col_name})
                    st.success(f"✅ 已写入列[{col_name}]，正在跳转到数据预览...")
                    st.session_state.nl_formula_result=None
                    # ★ 优化③：写入公式后自动跳转到数据预览
                    import time; time.sleep(1.2)
                    st.session_state.nav_page = "📋 数据预览"
                    st.rerun()
                except Exception as e: st.error(f"写入失败：{e}")
        if st.session_state.nl_formula_history:
            with st.expander(f"📜 已生成{len(st.session_state.nl_formula_history)}个公式"):
                for h in st.session_state.nl_formula_history:
                    st.write(f"• **{h['指令']}** → `{h['公式']}` → [{h['列名']}]")
        if st.session_state.file_bytes:
            st.divider()
            st.download_button("⬇️ 下载含公式的 Excel",data=st.session_state.file_bytes,
                               file_name=f"formula_{st.session_state.file_name}",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ==================== 数据预览 ====================
if current_page == "📋 数据预览":
    show_page_header("📋 数据预览")
    if df is not None:
        st.subheader("Excel 数据预览")
        if st.session_state.file_bytes:
            xl=pd.ExcelFile(io.BytesIO(st.session_state.file_bytes))
            sns=xl.sheet_names
            sel=st.selectbox("工作表",sns) if len(sns)>1 else sns[0]
            df=pd.read_excel(io.BytesIO(st.session_state.file_bytes),sheet_name=sel)
            st.session_state.df=df
        c1,c2,c3,c4=st.columns(4)
        c1.metric("总行数",f"{df.shape[0]:,}"); c2.metric("总列数",df.shape[1])
        c3.metric("缺失值",f"{df.isnull().sum().sum():,}"); c4.metric("重复行",f"{df.duplicated().sum():,}")

        # ★ 离群值标红开关
        show_outliers=st.checkbox("🔴 标红离群值",value=True,help="数值列中超出IQR范围的值会标红显示")
        if show_outliers:
            try:
                st.dataframe(highlight_outliers(df.head(200)),use_container_width=True,height=400)
                st.caption("⚠️ 标红显示的单元格为离群值（超出IQR 1.5倍范围）；仅显示前200行")
            except:
                st.dataframe(df,use_container_width=True,height=400)
        else:
            st.dataframe(df,use_container_width=True,height=400)

        with st.expander("🔍 列信息"):
            st.dataframe(pd.DataFrame({"类型":df.dtypes,"非空":df.notna().sum(),"缺失":df.isnull().sum(),
                "缺失率":(df.isnull().sum()/len(df)*100).round(1).astype(str)+"%","唯一值":df.nunique()}),use_container_width=True)
        if ctx.get("word_content"):
            with st.expander("📝 Word内容"): st.text(ctx["word_content"][:3000])
        if ctx.get("ppt_content"):
            with st.expander("📑 PPT内容"): st.text(ctx["ppt_content"][:3000])
    else:
        st.info("请先上传 Excel 文件")

# ==================== 数据清洗 ====================
if current_page == "🧹 数据清洗":
    show_page_header("🧹 数据清洗")
    if df is not None:
        st.subheader("🧹 数据清洗")
        c1,c2=st.columns(2)
        with c1:
            o1=st.checkbox("删除重复行",value=True); o2=st.checkbox("删除全空行",value=True); o3=st.checkbox("去除文本首尾空格",value=True)
        with c2:
            o4=st.checkbox("数值空值用中位数填充"); o5=st.checkbox("自动转换数值类型")
        if st.button("🚿 执行清洗",type="primary"):
            push_op("数据清洗")
            cleaned,log=clean_data(df,{"drop_duplicates":o1,"drop_empty_rows":o2,"strip_strings":o3,"fill_numeric_na":o4,"auto_convert_types":o5})
            st.session_state.df=cleaned
            update_ctx("excel_summary",build_excel_summary(cleaned,ctx.get("excel_filename","")))
            st.session_state.health_report=run_health_check(cleaned)
            st.success(f"✅ 清洗完成！{len(df)} → {len(cleaned)} 行")
            for l in log: st.write(l)
            # ★ 第三层：清洗后即时预览
            st.markdown("**📋 清洗后数据预览（前10行）：**")
            st.dataframe(cleaned.head(10), use_container_width=True)
            c1,c2,c3=st.columns(3)
            c1.metric("清洗后行数", f"{len(cleaned):,}", delta=f"{len(cleaned)-len(df)}")
            c2.metric("缺失值", f"{cleaned.isnull().sum().sum():,}", delta=f"{cleaned.isnull().sum().sum()-df.isnull().sum().sum()}")
            c3.metric("重复行", f"{cleaned.duplicated().sum():,}", delta=f"{cleaned.duplicated().sum()-df.duplicated().sum()}")
            import time; time.sleep(1.2)
            st.session_state.nav_page = "📋 数据预览"
            st.rerun()
        if st.session_state.file_bytes:
            out=io.BytesIO(); st.session_state.df.to_excel(out,index=False,engine='openpyxl'); out.seek(0)
            st.download_button("⬇️ 下载清洗后 Excel",data=out,file_name=f"cleaned_{st.session_state.file_name}",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    else:
        st.info("请先上传 Excel 文件")

# ==================== 可视化图表 ====================
if current_page == "📈 可视化图表":
    show_page_header("📈 可视化图表")
    if df is not None:
        st.subheader("📈 可视化图表")
        chart_type=st.selectbox("图表类型",["柱状图","折线图","饼图","散点图","面积图","箱线图","热力图（相关性）"])
        with st.expander("🎨 图表样式"):
            chart_title=st.text_input("标题（留空自动生成）","")
            show_grid=st.checkbox("显示网格线",value=prefs["show_grid"])

        if chart_type=="热力图（相关性）":
            ndf=df.select_dtypes(include='number')
            if len(ndf.columns)>=2:
                fig=px.imshow(ndf.corr(),text_auto=".2f",color_continuous_scale="RdBu_r",title=chart_title or "相关性热力图",aspect="auto")
                st.plotly_chart(fig,use_container_width=True)
                if st.button("🤖 AI解读热力图"):
                    with st.spinner("解读中..."):
                        reply=ask_ai([{"role":"user","content":f"相关性矩阵：\n{ndf.corr().to_string()}\n\n找出最强正负相关并解释业务含义。"}])
                    st.markdown(f'<div class="insight-box">💡 {reply}</div>',unsafe_allow_html=True)
                    # ③ 自检
                    with st.spinner("AI自检中..."):
                        verify=ai_self_verify(reply,df)
                    st.markdown(f'<div class="verify-box">🔍 <b>AI自检：</b><br>{verify}</div>',unsafe_allow_html=True)
        elif chart_type=="箱线图":
            num_cols=df.select_dtypes(include='number').columns.tolist()
            y_col=st.selectbox("Y轴",num_cols)
            cat_cols=df.select_dtypes(include='object').columns.tolist()
            x_col=st.selectbox("分组",["（不分组）"]+cat_cols)
            if st.button("生成箱线图"):
                fig=px.box(df,y=y_col) if x_col=="（不分组）" else px.box(df,x=x_col,y=y_col)
                st.plotly_chart(fig,use_container_width=True)
        else:
            c1,c2,c3=st.columns(3)
            x_axis=c1.selectbox("X轴",df.columns.tolist())
            y_axis=c2.selectbox("Y轴",df.select_dtypes(include='number').columns.tolist())
            color_col=c3.selectbox("颜色分组",["（无）"]+df.columns.tolist())
            color=None if color_col=="（无）" else color_col
            auto_explain=st.checkbox("✨ 生成后自动AI解读",value=prefs["auto_explain"])

            if st.button("🎨 生成图表",type="primary"):
                try:
                    title=chart_title or f"{y_axis} by {x_axis}"
                    cmap=color_map[prefs["color_scheme"]]
                    if chart_type=="柱状图":  fig=px.bar(df,x=x_axis,y=y_axis,color=color,barmode="group",title=title,color_discrete_sequence=cmap)
                    elif chart_type=="折线图": fig=px.line(df,x=x_axis,y=y_axis,color=color,markers=True,title=title,color_discrete_sequence=cmap)
                    elif chart_type=="饼图":   fig=px.pie(df,names=x_axis,values=y_axis,title=title)
                    elif chart_type=="散点图": fig=px.scatter(df,x=x_axis,y=y_axis,color=color,trendline="ols",title=title,color_discrete_sequence=cmap)
                    elif chart_type=="面积图": fig=px.area(df,x=x_axis,y=y_axis,color=color,title=title,color_discrete_sequence=cmap)
                    fig.update_layout(plot_bgcolor="white",paper_bgcolor="white",
                                      xaxis=dict(showgrid=show_grid),yaxis=dict(showgrid=show_grid))
                    st.plotly_chart(fig,use_container_width=True)

                    # ⑤ 图表导出 PNG
                    png_bytes = get_chart_download_bytes(fig)
                    if png_bytes:
                        st.download_button("⬇️ 下载图表 PNG", data=png_bytes,
                                           file_name=f"{title}.png", mime="image/png")
                    else:
                        st.caption("💡 安装 kaleido 可支持导出PNG：`pip install kaleido`")

                    # 保存图表历史
                    st.session_state.chart_history.append({
                        "title":title,"type":chart_type,"x":x_axis,"y":y_axis,"time":datetime.now().strftime("%H:%M:%S")
                    })

                    insight=""
                    if auto_explain and api_key:
                        # ② 带分步进度的AI解读
                        insight = ask_ai_with_progress(
                            [{"role":"user","content":f"请用2-4句解读此{chart_type}图表（X:{x_axis}，Y:{y_axis}），指出规律、峰值、异常，给一条可操作建议。"}],
                            steps=["读取图表数据","分析数值规律","生成解读结论"],
                            df=df
                        )
                        st.markdown(f'<div class="insight-box">💡 <b>AI解读：</b><br>{insight}</div>',unsafe_allow_html=True)
                        with st.spinner("AI自检中..."):
                            verify=ai_self_verify(insight,df)
                        st.markdown(f'<div class="verify-box">🔍 <b>AI自检：</b><br>{verify}</div>',unsafe_allow_html=True)
                except Exception as e:
                    st.error(f"生成图表出错：{e}")

        # ⑥ 图表历史记录
        if st.session_state.chart_history:
            with st.expander(f"📚 图表历史（{len(st.session_state.chart_history)}张）"):
                for i,ch in enumerate(reversed(st.session_state.chart_history)):
                    st.write(f"{len(st.session_state.chart_history)-i}. [{ch['time']}] {ch['type']}：{ch['title']}（X:{ch['x']}，Y:{ch['y']}）")
                if st.button("🗑️ 清空图表历史"):
                    st.session_state.chart_history=[]; st.rerun()
    else:
        st.info("请先上传 Excel 文件")

# ==================== 数据透视表 ====================
if current_page == "🔀 数据透视表":
    show_page_header("🔀 数据透视表")
    st.subheader("🔀 数据透视表")
    if df is None: st.info("请先上传 Excel 文件")
    else:
        num_cols=df.select_dtypes(include='number').columns.tolist()
        cat_cols=df.select_dtypes(include='object').columns.tolist() or df.columns.tolist()
        pc1,pc2,pc3=st.columns(3)
        pivot_index=pc1.selectbox("行（分组依据）",cat_cols,key="pv_index")
        pivot_cols=pc2.selectbox("列（可选再分组）",["（不设置）"]+cat_cols,key="pv_cols")
        pivot_values=pc3.selectbox("值（数值列）",num_cols,key="pv_values") if num_cols else None
        agg_func=st.selectbox("聚合方式",["sum（求和）","mean（平均值）","count（计数）","max（最大值）","min（最小值）","std（标准差）"])
        agg=agg_func.split("（")[0]
        if pivot_values and st.button("📊 生成透视表",type="primary"):
            try:
                cols_arg=None if pivot_cols=="（不设置）" else pivot_cols
                pivot_df=pd.pivot_table(df,values=pivot_values,index=pivot_index,columns=cols_arg,aggfunc=agg,fill_value=0).round(2)
                st.dataframe(pivot_df,use_container_width=True)
                if cols_arg is None:
                    fig=px.bar(pivot_df.reset_index(),x=pivot_index,y=pivot_values,title=f"{pivot_values}按{pivot_index}的{agg}")
                    fig.update_layout(plot_bgcolor="white"); st.plotly_chart(fig,use_container_width=True)
                out=io.BytesIO(); pivot_df.to_excel(out,engine='openpyxl'); out.seek(0)
                st.download_button("⬇️ 下载透视表",data=out,file_name="透视表.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                if st.button("🤖 AI解读透视结果"):
                    with st.spinner("AI分析中..."):
                        reply=ask_ai([{"role":"user","content":f"透视表（{pivot_values}按{pivot_index}的{agg}）：\n{pivot_df.to_string()}\n\n请分析主要规律，找出最高/最低项，给出业务建议。"}])
                    st.markdown(f'<div class="insight-box">💡 {reply}</div>',unsafe_allow_html=True)
                    with st.spinner("AI自检中..."):
                        verify=ai_self_verify(reply,df)
                    st.markdown(f'<div class="verify-box">🔍 <b>AI自检：</b><br>{verify}</div>',unsafe_allow_html=True)
            except Exception as e: st.error(f"生成透视表失败：{e}")
    show_mini_chat()

# ==================== 数据对比 ====================
if current_page == "🆚 数据对比":
    show_page_header("🆚 数据对比")
    st.subheader("🆚 数据对比")
    if df is None: st.info("请先上传主 Excel 文件")
    elif st.session_state.compare_df is None:
        st.info("请在顶部上传【对比 Excel】文件（支持本月 vs 上月、实际 vs 预算等场景）")
    else:
        df1=df; df2=st.session_state.compare_df
        n1=st.session_state.file_name; n2=st.session_state.compare_name
        st.write(f"**主文件：** {n1}（{df1.shape[0]}行×{df1.shape[1]}列）　**对比文件：** {n2}（{df2.shape[0]}行×{df2.shape[1]}列）")
        if st.button("🔍 开始对比分析",type="primary"):
            with st.spinner("对比分析中..."):
                st.session_state.cmp_result=compare_dataframes(df1,df2,n1,n2)
        if st.session_state.get("cmp_result"):
            cmp=st.session_state.cmp_result
            m1,m2,m3,m4=st.columns(4)
            m1.metric("新增列",len(cmp["col_added"])); m2.metric("删除列",len(cmp["col_removed"]))
            m3.metric("行数变化",f"+{cmp['row_added']}" if cmp["row_added"]>0 else f"-{cmp['row_removed']}")
            m4.metric("数值变化",len(cmp["value_changes"]))
            if cmp["col_added"]: st.markdown(f'<div class="diff-added">➕ 新增列：{", ".join(cmp["col_added"])}</div>',unsafe_allow_html=True)
            if cmp["col_removed"]: st.markdown(f'<div class="diff-removed">➖ 删除列：{", ".join(cmp["col_removed"])}</div>',unsafe_allow_html=True)
            if cmp["value_changes"]:
                changes_df=pd.DataFrame(cmp["value_changes"])
                st.dataframe(changes_df,use_container_width=True)
                out=io.BytesIO(); changes_df.to_excel(out,index=False,engine='openpyxl'); out.seek(0)
                st.download_button("⬇️ 下载变化明细",data=out,file_name="数据对比报告.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                if st.button("🤖 AI解读对比结果"):
                    with st.spinner("AI分析中..."):
                        reply=ask_ai([{"role":"user","content":f"对比结果：\n{cmp['summary']}\n\n变化：\n{changes_df.head(20).to_string()}\n\n请分析变化意义和可能原因，给出建议。"}])
                    st.markdown(f'<div class="insight-box">💡 {reply}</div>',unsafe_allow_html=True)
                    with st.spinner("AI自检中..."):
                        verify=ai_self_verify(reply,df)
                    st.markdown(f'<div class="verify-box">🔍 <b>AI自检：</b><br>{verify}</div>',unsafe_allow_html=True)
            else:
                st.success("✅ 共同列中未发现数值差异")
            common_num=[c for c in cmp["col_common"] if c in df1.select_dtypes(include='number').columns]
            if common_num:
                st.divider()
                viz_col=st.selectbox("选择对比列",common_num)
                fig=go.Figure()
                fig.add_trace(go.Box(y=df1[viz_col].dropna(),name=n1,marker_color="#4f8ef7"))
                fig.add_trace(go.Box(y=df2[viz_col].dropna(),name=n2,marker_color="#ff7043"))
                fig.update_layout(title=f"{viz_col} 分布对比",plot_bgcolor="white")
                st.plotly_chart(fig,use_container_width=True)

# ==================== 财务模板 ====================
if current_page == "💰 财务模板":
    show_page_header("💰 财务模板")
    st.subheader("💰 财务模板")
    if df is None: st.info("请先上传 Excel 文件")
    else:
        template=st.selectbox("选择模板",["同比环比分析","利润率分解","DCF 估值","销售漏斗分析","自定义分析"])
        if template=="自定义分析":
            custom_q=st.text_area("描述分析需求",placeholder="例如：分析各产品线盈利能力...")
            if st.button("🤖 开始分析",type="primary"):
                with st.spinner("AI分析中..."):
                    reply=ask_ai([{"role":"user","content":custom_q}],df=df)
                st.markdown(reply)
                with st.spinner("AI自检中..."):
                    verify=ai_self_verify(reply,df)
                st.markdown(f'<div class="verify-box">🔍 <b>AI自检：</b><br>{verify}</div>',unsafe_allow_html=True)
        else:
            if st.button(f"🚀 应用【{template}】",type="primary"):
                with st.spinner(f"应用{template}..."):
                    result=apply_financial_template(df,template)
                if result.get("error"): st.error(result["error"])
                elif result.get("df") is not None:
                    st.success(result["desc"]); st.dataframe(result["df"],use_container_width=True)
                    out=io.BytesIO(); result["df"].to_excel(out,index=False,engine='openpyxl'); out.seek(0)
                    st.download_button("⬇️ 下载结果",data=out,file_name=f"{template}.xlsx",
                                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                elif result.get("need_ai"):
                    with st.spinner("AI分析中..."):
                        reply=ask_ai([{"role":"user","content":result["prompt"]}],df=df)
                    st.markdown(f'<div class="insight-box">💡 {reply}</div>',unsafe_allow_html=True)
                    with st.spinner("AI自检中..."):
                        verify=ai_self_verify(reply,df)
                    st.markdown(f'<div class="verify-box">🔍 <b>AI自检：</b><br>{verify}</div>',unsafe_allow_html=True)
        st.divider()
        metrics=compute_metrics(df)
        if metrics:
            st.subheader("📊 快速指标")
            for col_name,m in metrics.items():
                with st.expander(f"📌 {col_name}"):
                    cols=st.columns(len(m))
                    for i,(k,v) in enumerate(m.items()):
                        cols[i].metric(k,f"{v:,.2f}" if isinstance(v,float) else v)
    show_mini_chat()

# ==================== 实时金融数据 ====================
if current_page == "🌐 实时金融数据":
    show_page_header("🌐 实时金融数据")
    st.subheader("🌐 实时金融数据")

    # 友好提示：说明哪些数据源需要 Key
    if not alpha_key and not fred_key:
        st.info("""💡 **本功能需要免费的金融数据 API Key，在侧边栏填入即可使用：**
- **Alpha Vantage Key**（股票行情、财务报表）— 免费注册：[alphavantage.co](https://www.alphavantage.co)
- **FRED API Key**（宏观经济数据）— 免费注册：[fred.stlouisfed.org](https://fred.stlouisfed.org/docs/api/api_key.html)

**不填 Key 也没关系**，SEC EDGAR 财报数据完全免费，无需 Key，可直接使用。""")

    ds=st.radio("数据源",["📈 股票行情","📊 财务报表","🏦 FRED 宏观","🏢 SEC EDGAR（免费，无需Key）"])
    if ds=="📈 股票行情":
        if not alpha_key:
            st.warning("📌 此功能需要 Alpha Vantage Key。请在左侧侧边栏【🔑 金融数据 API】处填入，免费注册：alphavantage.co")
        else:
            syms=st.text_input("股票代码（逗号分隔）",placeholder="AAPL, MSFT, TSLA")
            ca,cb=st.columns(2)
            with ca:
                if st.button("拉取实时行情",type="primary"):
                    if syms:
                        results=[]
                        for s in [x.strip().upper() for x in syms.split(",")]:
                            q=fetch_quote(s)
                            if "error" not in q: results.append(q)
                            else: st.warning(f"{s}: {q['error']}")
                        if results:
                            qdf=pd.DataFrame(results); st.dataframe(qdf,use_container_width=True)
                            update_ctx("market_data","股票行情：\n"+qdf.to_string(index=False)); st.success("✅ 已加入AI上下文")
            with cb:
                if st.button("K线图"):
                    if syms:
                        sym=syms.split(",")[0].strip().upper()
                        hdf=fetch_price_history(sym)
                        if not hdf.empty:
                            fig=go.Figure(data=[go.Candlestick(x=hdf["date"],open=hdf["open"],high=hdf["high"],low=hdf["low"],close=hdf["close"])])
                            fig.update_layout(title=f"{sym} K线图",plot_bgcolor="white"); st.plotly_chart(fig,use_container_width=True)
    elif ds=="📊 财务报表":
        if not alpha_key:
            st.warning("📌 此功能需要 Alpha Vantage Key。请在左侧侧边栏【🔑 金融数据 API】处填入，免费注册：alphavantage.co")
        else:
            fs=st.text_input("股票代码",placeholder="AAPL")
            if st.button("拉取利润表",type="primary"):
                if fs:
                    inc=fetch_income(fs.strip().upper())
                    if "error" not in inc:
                        idf=pd.DataFrame(inc["reports"]); st.dataframe(idf,use_container_width=True)
                        idf["总收入_亿"]=pd.to_numeric(idf["总收入"],errors='coerce')/1e8
                        idf["净利润_亿"]=pd.to_numeric(idf["净利润"],errors='coerce')/1e8
                        fig=go.Figure()
                        fig.add_bar(x=idf["年份"],y=idf["总收入_亿"],name="总收入")
                        fig.add_bar(x=idf["年份"],y=idf["净利润_亿"],name="净利润")
                        fig.update_layout(barmode="group",plot_bgcolor="white"); st.plotly_chart(fig,use_container_width=True)
                        update_ctx("market_data",f"{fs}财报：\n{idf.to_string(index=False)}"); st.success("✅ 已加入AI上下文")
                    else: st.error(inc["error"])
    elif ds=="🏦 FRED 宏观":
        if not fred_key:
            st.warning("📌 此功能需要 FRED API Key。请在左侧侧边栏【🔑 金融数据 API】处填入，免费注册：fred.stlouisfed.org/docs/api/api_key.html")
        else:
            common={"GDP":"GDPC1","CPI":"CPIAUCSL","失业率":"UNRATE","联邦基金利率":"FEDFUNDS","10年美债":"GS10","标普500":"SP500"}
            sel_name=st.selectbox("常用指标",list(common.keys()))
            custom_s=st.text_input("或自定义代码",placeholder="M2SL")
            sid=custom_s.strip() if custom_s.strip() else common[sel_name]
            lim=st.slider("期数",10,100,30)
            if st.button("拉取",type="primary"):
                fdf,err=fetch_fred(sid,lim)
                if err: st.error(err)
                elif not fdf.empty:
                    st.dataframe(fdf,use_container_width=True)
                    fig=px.line(fdf,x="日期",y="数值",title=f"{sid}趋势",markers=True)
                    fig.update_layout(plot_bgcolor="white"); st.plotly_chart(fig,use_container_width=True)
                    update_ctx("fred_data",f"FRED {sid}：\n{fdf.to_string(index=False)}"); st.success("✅ 已加入AI上下文")
    elif "SEC EDGAR" in ds:
        st.success("✅ SEC EDGAR 完全免费，无需任何 API Key，直接使用即可")
        preset_ciks={"Apple":"320193","Microsoft":"789019","Tesla":"1318605","Amazon":"1018724","NVIDIA":"1045810","Meta":"1326801"}
        p=st.selectbox("常见公司",["自定义"]+list(preset_ciks.keys()))
        custom_cik=st.text_input("或输入CIK",placeholder="320193")
        cik=custom_cik.strip() or (preset_ciks.get(p,"") if p!="自定义" else "")
        if st.button("拉取财报",type="primary"):
            if not cik: st.warning("请选择公司或输入CIK编号")
            else:
                sd=fetch_sec(cik)
                if "error" in sd: st.error(sd["error"])
                else:
                    st.success(f"✅ {sd['company']}")
                    r1,r2=st.columns(2)
                    with r1:
                        if sd["revenues"]:
                            rdf=pd.DataFrame(sd["revenues"]); rdf["亿"]=rdf["value"]/1e8
                            st.dataframe(rdf,use_container_width=True)
                            st.plotly_chart(px.bar(rdf,x="end",y="亿",title="营收（亿美元）"),use_container_width=True)
                    with r2:
                        if sd["net_income"]:
                            ndf2=pd.DataFrame(sd["net_income"]); ndf2["亿"]=ndf2["value"]/1e8
                            st.dataframe(ndf2,use_container_width=True)
                            st.plotly_chart(px.bar(ndf2,x="end",y="亿",title="净利润（亿美元）",color_discrete_sequence=["#4CAF50"]),use_container_width=True)
                    update_ctx("sec_data",f"SEC {sd['company']}：营收{sd['revenues']}，净利润{sd['net_income']}"); st.success("✅ 已加入AI上下文")

# ==================== AI 对话 & 报告 ====================
if current_page == "🤖 AI 对话 & 报告":
    show_page_header("🤖 AI 对话 & 报告")
    st.subheader("🤖 AI 跨文件对话 & 报告导出")
    if st.session_state.op_history:
        with st.expander(f"📜 操作历史（{len(st.session_state.op_history)}步）"):
            for i,op in enumerate(reversed(st.session_state.op_history)):
                st.write(f"{len(st.session_state.op_history)-i}. [{op['time']}] {op['op']}")
    with st.expander("🗂️ AI当前可访问的上下文"):
        st.text(get_ctx_summary()[:3000])
    if df is not None:
        num_cols_c=df.select_dtypes(include='number').columns.tolist()
        cp=0
        if len(num_cols_c)>=2:
            cm2=df[num_cols_c].corr()
            for i in range(len(num_cols_c)):
                for j in range(i+1,len(num_cols_c)):
                    if abs(cm2.iloc[i,j])>=0.7: cp+=1
        st.info(f"🧠 完整数据理解模式：基于全量{len(df):,}行分析"+(f"，发现{cp}对强相关列" if cp>0 else ""))
    notes=st.text_input("补充说明",placeholder="如：这是2024年Q3财报，对标竞争对手XX")
    if notes: update_ctx("user_notes",notes)

    # AI推荐问题（如果有）
    if st.session_state.ai_suggestions:
        st.markdown("**🤖 AI推荐问题（点击直接提问）：**")
        sg_cols2=st.columns(len(st.session_state.ai_suggestions))
        for i,(col,q) in enumerate(zip(sg_cols2,st.session_state.ai_suggestions)):
            with col:
                if st.button(q[:28]+"..." if len(q)>28 else q,key=f"sg2_{i}",use_container_width=True):
                    st.session_state.pending_question=q; st.rerun()

    st.write("**快捷提问：**")
    q1,q2,q3,q4=st.columns(4)
    quick={"📊 综合分析":"请综合分析所有已加载数据，给出整体洞察和核心建议。",
           "📝 撰写报告":"请基于当前所有数据，撰写专业分析报告，含执行摘要、关键发现和建议。",
           "📑 PPT建议":"请根据当前数据，建议PPT哪些内容需要更新，给出具体修改文案。",
           "📈 市场对比":"请将Excel数据与已拉取的金融数据对比，找出差距和机会。"}
    for btn,(label,q) in zip([q1,q2,q3,q4],quick.items()):
        if btn.button(label,key=f"quick_{label}"):
            st.session_state.pending_question=q

    if st.session_state.chat_history:
        st.divider()
        for msg in st.session_state.chat_history:
            if msg["role"]=="user":
                st.markdown(f'<div class="chat-user">🧑 <b>你：</b><br>{msg["content"]}</div>',unsafe_allow_html=True)
            else:
                st.markdown(f'<div class="chat-ai">🤖 <b>AI：</b><br>{msg["content"]}</div>',unsafe_allow_html=True)

    st.divider()
    dq=st.session_state.pop("pending_question","")
    user_input=st.text_area("提问",value=dq,placeholder="例如：结合PPT战略和Excel销售数据，给出下季度增长建议...",height=90)
    cs,cc=st.columns([3,1])
    with cs:
        if st.button("🚀 发送",type="primary",use_container_width=True):
            if not user_input.strip(): st.warning("请输入问题")
            elif not api_key: st.error("请填入API Key")
            else:
                st.session_state.chat_history.append({"role":"user","content":user_input})
                with st.spinner("AI分析中..."):
                    reply=ask_ai(st.session_state.chat_history,df=df)
                st.session_state.chat_history.append({"role":"assistant","content":reply})
                # ③ 对话也做自检
                with st.spinner("AI自检中..."):
                    verify=ai_self_verify(reply,df)
                st.session_state.chat_history.append({"role":"assistant","content":f"🔍 **AI自检：**\n{verify}"})
                st.rerun()
    with cc:
        if st.button("🗑️ 清空",use_container_width=True):
            st.session_state.chat_history=[]; st.rerun()

    st.divider()
    st.subheader("📄 导出分析报告")
    if df is not None:
        rc1,rc2=st.columns(2)
        with rc1:
            if st.button("🤖 生成AI分析摘要",type="primary"):
                with st.spinner("AI生成报告摘要..."):
                    ai_summary=ask_ai([{"role":"user","content":"请对当前所有数据生成执行摘要：数据质量评估、关键发现3条、风险点2条、行动建议3条。格式清晰。"}],df=df)
                st.session_state.report_ai_summary=ai_summary; st.markdown(ai_summary)
        with rc2:
            ai_summary=st.session_state.get("report_ai_summary","（请先点击生成AI分析摘要）")
            chart_count=len(st.session_state.chart_history)
            report_md=generate_report_markdown(df,st.session_state.get("health_report"),ai_summary,
                                               st.session_state.file_name or "unknown.xlsx",chart_count)
            st.download_button("⬇️ 下载Markdown报告",data=report_md,
                               file_name=f"分析报告_{datetime.now().strftime('%Y%m%d_%H%M')}.md",
                               mime="text/markdown")
    if st.session_state.chat_history:
        chat_export="\n\n".join([f"{'你' if m['role']=='user' else 'AI'}：{m['content']}"
                                  for m in st.session_state.chat_history])
        st.download_button("⬇️ 导出对话记录",data=f"# AI对话记录\n\n{chat_export}",
                           file_name="AI对话记录.md",mime="text/markdown")

# ==================== 翻译 & 文本 ====================
if current_page == "🌍 翻译 & 文本":
    show_page_header("🌍 翻译 & 文本")
    lang = prefs.get("language","中文")
    st.subheader("🌍 翻译 & 文本处理" if lang=="中文" else "🌍 Translation & Text")
    st.caption("支持自由文本翻译、Excel 数据列批量翻译、AI报告多语言输出" if lang=="中文"
               else "Free text translation, batch column translation, multilingual reports")

    translate_mode = st.radio(
        "翻译模式" if lang=="中文" else "Mode",
        ["📝 自由文本翻译", "📊 Excel 列批量翻译", "📄 翻译分析报告"] if lang=="中文"
        else ["📝 Free Text", "📊 Batch Column", "📄 Translate Report"]
    )

    target_lang = st.selectbox(
        "目标语言" if lang=="中文" else "Target Language",
        list(SUPPORTED_LANGS.keys())
    )
    target_lang_name = SUPPORTED_LANGS[target_lang]

    if "自由文本" in translate_mode or "Free Text" in translate_mode:
        st.markdown("**输入要翻译的文本：**" if lang=="中文" else "**Enter text to translate:**")
        src_lang = st.selectbox(
            "源语言" if lang=="中文" else "Source",
            ["自动检测"] + list(SUPPORTED_LANGS.keys())
        )
        input_text = st.text_area(
            "原文" if lang=="中文" else "Source text",
            placeholder="在此输入任意文字，支持长文本..." if lang=="中文" else "Enter text here...",
            height=150
        )
        if st.button("🌍 开始翻译" if lang=="中文" else "🌍 Translate", type="primary"):
            if not input_text.strip():
                st.warning("请输入文本" if lang=="中文" else "Please enter text")
            elif not api_key:
                st.error("请填入 API Key" if lang=="中文" else "Please enter API Key")
            else:
                with st.spinner("翻译中..." if lang=="中文" else "Translating..."):
                    result = translate_text(input_text, target_lang_name,
                                            src_lang if src_lang!="自动检测" else "自动检测")
                st.markdown("**译文：**" if lang=="中文" else "**Translation:**")
                st.text_area("", value=result, height=150)
                st.download_button(
                    "⬇️ 下载译文" if lang=="中文" else "⬇️ Download",
                    data=result, file_name=f"translation_{target_lang_name}.txt", mime="text/plain"
                )

    elif "列批量" in translate_mode or "Batch" in translate_mode:
        if df is None:
            st.info("请先上传 Excel 文件" if lang=="中文" else "Please upload Excel first")
        else:
            text_cols = df.select_dtypes(include='object').columns.tolist()
            if not text_cols:
                st.warning("未找到文本列" if lang=="中文" else "No text columns found")
            else:
                col_to_translate = st.selectbox(
                    "选择要翻译的列" if lang=="中文" else "Select column", text_cols
                )
                st.info(f"将翻译列 [{col_to_translate}] 的 {df[col_to_translate].notna().sum()} 个非空值，"
                        f"结果写入新列 [{col_to_translate}_{target_lang_name}]" if lang=="中文"
                        else f"Will translate {df[col_to_translate].notna().sum()} values")

                # 预览前5条
                st.write("**原文预览（前5条）：**" if lang=="中文" else "**Preview (first 5):**")
                st.dataframe(df[[col_to_translate]].head(5), use_container_width=True)

                if st.button("🌍 开始批量翻译" if lang=="中文" else "🌍 Batch Translate", type="primary"):
                    if not api_key:
                        st.error("请填入 API Key" if lang=="中文" else "Please enter API Key")
                    else:
                        progress = st.progress(0, text="翻译中..." if lang=="中文" else "Translating...")
                        with st.spinner(""):
                            translated_df = translate_dataframe(df, col_to_translate, target_lang_name)
                        progress.progress(100, text="完成！" if lang=="中文" else "Done!")
                        st.session_state.df = translated_df
                        new_col = f"{col_to_translate}_{target_lang_name}"
                        st.success(f"✅ 已写入新列 [{new_col}]" if lang=="中文" else f"✅ Written to [{new_col}]")
                        st.dataframe(translated_df[[col_to_translate, new_col]].head(10), use_container_width=True)
                        out = io.BytesIO()
                        translated_df.to_excel(out, index=False, engine='openpyxl')
                        out.seek(0)
                        st.download_button(
                            "⬇️ 下载含译文的 Excel" if lang=="中文" else "⬇️ Download Excel",
                            data=out, file_name=f"translated_{st.session_state.file_name}",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )

    elif "报告" in translate_mode or "Report" in translate_mode:
        report_text = st.text_area(
            "粘贴要翻译的报告内容" if lang=="中文" else "Paste report content",
            placeholder="粘贴分析报告、AI结论等内容..." if lang=="中文" else "Paste report here...",
            height=200
        )
        if st.button("🌍 翻译报告" if lang=="中文" else "🌍 Translate Report", type="primary"):
            if not report_text.strip():
                st.warning("请输入内容" if lang=="中文" else "Please enter content")
            elif not api_key:
                st.error("请填入 API Key" if lang=="中文" else "Please enter API Key")
            else:
                with st.spinner("翻译中..." if lang=="中文" else "Translating..."):
                    translated = translate_text(report_text, target_lang_name)
                st.markdown(f"**{target_lang} 译文：**")
                st.markdown(translated)
                st.download_button(
                    "⬇️ 下载译文" if lang=="中文" else "⬇️ Download",
                    data=translated,
                    file_name=f"report_{target_lang_name}.md",
                    mime="text/markdown"
                )

# ==================== 分析模板市场 ====================
if current_page == "📦 分析模板市场":
    show_page_header("📦 分析模板市场")
    lang = prefs.get("language","中文")
    st.subheader("📦 分析模板市场" if lang=="中文" else "📦 Analysis Template Market")
    st.caption("选择行业模板，一键对你的数据进行专业分析；也可以保存自己的分析流程" if lang=="中文"
               else "Choose industry templates for instant analysis, or save your own")

    # 合并内置 + 自定义模板
    all_templates = dict(TEMPLATE_MARKET)
    if "custom_templates" in st.session_state:
        all_templates.update(st.session_state.custom_templates)

    # 标签筛选
    all_tags = sorted(set(tag for tmpl in all_templates.values() for tag in tmpl.get("tags",[])))
    selected_tag = st.selectbox(
        "按行业筛选" if lang=="中文" else "Filter by industry",
        ["全部 All"] + all_tags
    )

    # 展示模板卡片
    filtered = {k:v for k,v in all_templates.items()
                if selected_tag in ["全部 All","全部"] or selected_tag in v.get("tags",[])}

    if not filtered:
        st.info("没有找到匹配的模板" if lang=="中文" else "No templates found")
    else:
        # 每行3个
        keys = list(filtered.keys())
        for row_start in range(0, len(keys), 3):
            cols = st.columns(3)
            for i, col in enumerate(cols):
                idx = row_start + i
                if idx >= len(keys): break
                name = keys[idx]
                tmpl = filtered[name]
                with col:
                    is_custom = tmpl.get("custom", False)
                    custom_badge = " ⭐自定义" if is_custom else ""
                    st.markdown(f"""
<div class="guide-card">
    <div style="font-size:2rem">{tmpl['icon']}</div>
    <div style="font-weight:700;font-size:0.95rem;margin:6px 0">{name}{custom_badge}</div>
    <div style="font-size:0.8rem;color:#666;margin-bottom:8px">{tmpl['desc']}</div>
    <div style="font-size:0.75rem;color:#999">{' '.join(['#'+tg for tg in tmpl['tags']])}</div>
</div>""", unsafe_allow_html=True)
                    if st.button(f"▶ 应用此模板" if lang=="中文" else "▶ Apply",
                                 key=f"tmpl_{name}", use_container_width=True):
                        if df is None:
                            st.error("请先上传 Excel 文件" if lang=="中文" else "Please upload Excel first")
                        elif not api_key:
                            st.error("请填入 API Key" if lang=="中文" else "Please enter API Key")
                        else:
                            st.session_state[f"run_tmpl_{name}"] = True

                    # 运行模板
                    if st.session_state.get(f"run_tmpl_{name}") and df is not None and api_key:
                        st.session_state[f"run_tmpl_{name}"] = False
                        with st.spinner(f"AI 应用【{name}】模板分析中..." if lang=="中文" else f"Applying {name}..."):
                            reply = ask_ai([{"role":"user","content":tmpl["prompt"]}], df=df)
                        st.markdown(f'<div class="insight-box">💡 **{name} 分析结果：**<br>{reply}</div>',
                                    unsafe_allow_html=True)
                        with st.spinner("AI自检中..."):
                            verify = ai_self_verify(reply, df)
                        st.markdown(f'<div class="verify-box">🔍 <b>AI自检：</b><br>{verify}</div>',
                                    unsafe_allow_html=True)
                        # 可下载结果
                        st.download_button(
                            f"⬇️ 下载【{name}】分析报告" if lang=="中文" else f"⬇️ Download Report",
                            data=f"# {name} 分析报告\n\n{reply}\n\n---\n\n**AI自检：**\n{verify}",
                            file_name=f"{name}_分析报告.md", mime="text/markdown",
                            key=f"dl_tmpl_{name}"
                        )

    # 保存自定义模板
    st.divider()
    st.subheader("➕ 保存自定义模板" if lang=="中文" else "➕ Save Custom Template")
    with st.expander("点击展开，创建你自己的分析模板" if lang=="中文" else "Create your own template"):
        cname  = st.text_input("模板名称" if lang=="中文" else "Template Name",
                               placeholder="如：我的销售分析模板")
        cdesc  = st.text_input("模板描述" if lang=="中文" else "Description",
                               placeholder="简单描述这个模板适合什么场景")
        ctags  = st.text_input("标签（逗号分隔）" if lang=="中文" else "Tags (comma separated)",
                               placeholder="销售, 电商, 零售")
        cprompt= st.text_area("分析指令" if lang=="中文" else "Analysis Prompt",
                              placeholder="告诉 AI 如何分析数据，越具体越好...",
                              height=100)
        if st.button("💾 保存模板" if lang=="中文" else "💾 Save", type="primary"):
            if not cname.strip() or not cprompt.strip():
                st.warning("请填写模板名称和分析指令" if lang=="中文" else "Please fill in name and prompt")
            else:
                save_custom_template(cname.strip(), cdesc.strip(), cprompt.strip(), ctags.strip())
                st.success(f"✅ 模板【{cname}】已保存！" if lang=="中文" else f"✅ Template saved!")
                st.rerun()

    # 管理自定义模板
    if st.session_state.get("custom_templates"):
        st.divider()
        st.subheader("📋 我的自定义模板" if lang=="中文" else "📋 My Templates")
        for tname in list(st.session_state.custom_templates.keys()):
            cc1, cc2 = st.columns([4,1])
            with cc1: st.write(f"⭐ **{tname}** — {st.session_state.custom_templates[tname]['desc']}")
            with cc2:
                if st.button("删除" if lang=="中文" else "Delete", key=f"del_{tname}"):
                    del st.session_state.custom_templates[tname]; st.rerun()


# ==================== 数据合并 ====================
if current_page == "🔗 数据合并":
    show_page_header("🔗 数据合并")
    st.subheader("🔗 数据合并")
    st.caption("把多个 Excel 文件或多个 Sheet 合并成一张表，自动标注来源")

    merge_mode = st.radio("合并模式", ["📁 多个 Excel 文件合并", "📑 同一文件多 Sheet 合并"], horizontal=True)

    if merge_mode == "📁 多个 Excel 文件合并":
        st.info("上传多个 Excel 文件，选择合并方式后一键合并")
        uploaded_files = st.file_uploader("上传多个 Excel 文件（可一次选多个）",
                                          type=["xlsx","xls"], accept_multiple_files=True, key="merge_up")
        merge_type = st.radio("合并方式",
                              ["纵向堆叠（行数增加，列相同）","横向拼接（列数增加，行对齐）"],
                              horizontal=True)
        m_type = "vertical" if "纵向" in merge_type else "horizontal"

        if uploaded_files:
            st.write(f"已上传 {len(uploaded_files)} 个文件：{', '.join([f.name for f in uploaded_files])}")
            if st.button("🔗 开始合并", type="primary"):
                file_list = []
                for f in uploaded_files:
                    fb2 = f.read()
                    xl3 = pd.ExcelFile(io.BytesIO(fb2))
                    df3 = pd.read_excel(io.BytesIO(fb2), sheet_name=xl3.sheet_names[0])
                    file_list.append((f.name, df3))
                try:
                    merged = merge_excels(file_list, m_type)
                    st.success(f"✅ 合并完成！共 {len(merged):,} 行 × {len(merged.columns)} 列")
                    st.dataframe(merged.head(20), use_container_width=True)
                    out = io.BytesIO()
                    merged.to_excel(out, index=False, engine='openpyxl')
                    out.seek(0)
                    st.download_button("⬇️ 下载合并后的 Excel", data=out,
                                       file_name=f"merged_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    if st.button("🤖 AI分析合并后数据"):
                        reply = ask_ai_with_progress(
                            [{"role":"user","content":"请分析这份合并后的数据，找出各来源文件的主要差异和整体规律。"}],
                            steps=["读取合并数据","对比各来源","生成分析"],df=merged)
                        st.markdown(f'<div class="insight-box">💡 {reply}</div>',unsafe_allow_html=True)
                except Exception as e:
                    st.error(f"合并失败：{e}")

    else:  # 多 Sheet 合并
        if st.session_state.file_bytes is None:
            st.info("请先在顶部上传主 Excel 文件")
        else:
            xl4 = pd.ExcelFile(io.BytesIO(st.session_state.file_bytes))
            st.write(f"当前文件包含 {len(xl4.sheet_names)} 个 Sheet：{', '.join(xl4.sheet_names)}")
            merge_type2 = st.radio("合并方式",
                                   ["纵向堆叠（行数增加）","横向拼接（列数增加）"],
                                   horizontal=True, key="mt2")
            m_type2 = "vertical" if "纵向" in merge_type2 else "horizontal"
            if st.button("🔗 合并所有 Sheet", type="primary"):
                try:
                    merged2 = merge_sheets(st.session_state.file_bytes, m_type2)
                    st.success(f"✅ 合并完成！共 {len(merged2):,} 行 × {len(merged2.columns)} 列")
                    st.dataframe(merged2.head(20), use_container_width=True)
                    out2 = io.BytesIO()
                    merged2.to_excel(out2, index=False, engine='openpyxl')
                    out2.seek(0)
                    st.download_button("⬇️ 下载合并后的 Excel", data=out2,
                                       file_name=f"merged_sheets_{st.session_state.file_name}",
                                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                except Exception as e:
                    st.error(f"合并失败：{e}")

# ==================== 数据脱敏 ====================
if current_page == "🔒 数据脱敏":
    show_page_header("🔒 数据脱敏")
    st.subheader("🔒 数据脱敏")
    st.caption("自动检测手机号、身份证、邮箱、银行卡等敏感信息，一键打码保护隐私")

    if df is None:
        st.info("请先上传 Excel 文件")
    else:
        # 自动检测敏感列
        if st.button("🔍 自动检测敏感信息", type="primary"):
            with st.spinner("扫描敏感信息..."):
                sensitive = detect_sensitive_columns(df)
            st.session_state.sensitive_cols = sensitive

        if st.session_state.get("sensitive_cols") is not None:
            sensitive = st.session_state.sensitive_cols
            if not sensitive:
                st.success("✅ 未检测到明显的敏感信息（手机号、身份证、邮箱、银行卡）")
            else:
                st.markdown(f'<div class="mask-alert">⚠️ 检测到 {len(sensitive)} 列含有敏感信息，建议脱敏后再分享或上传：</div>',
                            unsafe_allow_html=True)
                st.divider()
                col_mask_selections = {}
                for col, hit_types in sensitive.items():
                    c1, c2, c3 = st.columns([2, 2, 1])
                    with c1: st.write(f"**列：{col}**")
                    with c2: st.write(f"检测到：{', '.join(hit_types)}")
                    with c3:
                        do_mask = st.checkbox("脱敏", value=True, key=f"mask_{col}")
                    if do_mask:
                        mask_type = st.selectbox(f"[{col}] 脱敏方式", hit_types, key=f"mtype_{col}")
                        col_mask_selections[col] = mask_type

                st.divider()
                # 手动添加脱敏列
                with st.expander("➕ 手动指定其他列脱敏"):
                    manual_col = st.selectbox("选择列", df.columns.tolist(), key="manual_mask_col")
                    manual_type = st.selectbox("脱敏方式", list(MASK_PATTERNS.keys()), key="manual_mask_type")
                    if st.button("添加"):
                        col_mask_selections[manual_col] = manual_type
                        st.success(f"已添加：列[{manual_col}] → {manual_type}")

                # 预览脱敏效果
                if col_mask_selections:
                    with st.expander("👁️ 预览脱敏效果（前5行）"):
                        preview_masked = mask_dataframe(df.head(5), col_mask_selections)
                        for col in col_mask_selections:
                            if col in df.columns:
                                prev_df = pd.DataFrame({
                                    "原始值": df[col].head(5).values,
                                    "脱敏后": preview_masked[col].head(5).values
                                })
                                st.write(f"**列：{col}**")
                                st.dataframe(prev_df, use_container_width=True)

                    if st.button("✅ 执行脱敏并下载", type="primary"):
                        push_op(f"数据脱敏（{', '.join(col_mask_selections.keys())}）")
                        masked_df = mask_dataframe(df, col_mask_selections)
                        st.session_state.df = masked_df
                        update_ctx("excel_summary", build_excel_summary(masked_df, st.session_state.file_name or ""))
                        st.success(f"✅ 已对 {len(col_mask_selections)} 列执行脱敏")
                        out3 = io.BytesIO()
                        masked_df.to_excel(out3, index=False, engine='openpyxl')
                        out3.seek(0)
                        st.download_button("⬇️ 下载脱敏后的 Excel", data=out3,
                                           file_name=f"masked_{st.session_state.file_name or 'data.xlsx'}",
                                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ==================== 新手教程 ====================
if current_page == "📖 新手教程":
    show_page_header("📖 新手教程")
    st.subheader("📖 新手教程 — 3分钟快速上手")
    st.caption("跟着步骤走，马上掌握这个工具的核心用法")

    # 示例数据下载
    st.markdown("### 第一步：获取示例数据")
    st.write("如果你没有 Excel 文件，可以先下载这份示例数据来体验工具：")
    sample_data = pd.DataFrame({
        "月份": ["1月","2月","3月","4月","5月","6月","7月","8月","9月","10月","11月","12月"],
        "销售额": [12500,13800,15200,14100,16800,18200,17500,19300,21000,20100,22500,25800],
        "成本":   [8200, 9100, 9800, 9200, 10500,11200,10800,11800,12500,12000,13200,15100],
        "利润":   [4300, 4700, 5400, 4900, 6300, 7000, 6700, 7500, 8500, 8100, 9300, 10700],
        "产品类别":["电子","服装","电子","家居","电子","服装","家居","电子","服装","家居","电子","服装"],
        "销售员": ["张三","李四","张三","王五","李四","张三","王五","李四","张三","王五","李四","张三"],
        "客户满意度":[4.2, 4.5, 4.1, 4.8, 4.3, 4.6, 4.7, 4.4, 4.9, 4.2, 4.8, 4.6],
    })
    out_sample = io.BytesIO()
    sample_data.to_excel(out_sample, index=False, engine='openpyxl')
    out_sample.seek(0)
    st.download_button("⬇️ 下载示例数据（月度销售报表）", data=out_sample,
                       file_name="示例数据_月度销售报表.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    st.divider()

    # 步骤引导
    steps_guide = [
        ("1️⃣", "配置 API Key",
         "在左侧边栏填入你的 SiliconFlow API Key。\n\n还没有？点这里免费注册：siliconflow.cn\n\n注册后在 API Keys 页面创建一个 Key，复制粘贴到侧边栏即可。",
         "推荐选择 DeepSeek-V3，效果最强，费用极低。"),
        ("2️⃣", "上传 Excel 文件",
         "点击顶部的【📊 主 Excel】上传框，选择你的文件（或上面下载的示例数据）。\n\n上传后工具会自动做以下事情：\n- 🏥 数据体检：检测缺失值、重复行、异常值\n- 🤖 推荐问题：AI 根据你的数据生成5个最相关的分析问题",
         "支持 .xlsx 和 .xls 格式，大小建议不超过50MB。"),
        ("3️⃣", "用 AI 分析数据",
         "有两种方式让 AI 分析你的数据：\n\n方式A（推荐新手）：点击顶部 AI 推荐的问题，直接获得专业分析\n\n方式B：切换到【🤖 AI 对话 & 报告】Tab，用中文自由提问，例如：\n- 哪个月利润最高？\n- 帮我分析各产品类别的销售差异\n- 这份数据有什么异常值？",
         "提问越具体，AI 回答越准确。"),
        ("4️⃣", "生成图表",
         "切换到【📈 可视化图表】Tab：\n1. 选择图表类型（柱状图/折线图/饼图等）\n2. 选择 X 轴和 Y 轴\n3. 点击【🎨 生成图表】\n\nAI 会自动解读图表含义，指出规律和异常。",
         "勾选【生成后自动AI解读】可以获得更多洞察。"),
        ("5️⃣", "写入公式",
         "切换到【✍️ 自然语言写公式】Tab，用中文描述你想要的计算：\n\n例如：\n- 计算每月利润率（利润除以销售额乘以100%）\n- 如果销售额超过20000标记为优秀，否则标记为普通\n\nAI 生成公式后，你可以看到模拟预览结果，确认无误再写入文件。",
         "写入后记得点【⬇️ 下载含公式的 Excel】保存。"),
        ("6️⃣", "导出分析报告",
         "切换到【🤖 AI 对话 & 报告】Tab，点击【🤖 生成AI分析摘要】，AI 会生成包含：\n- 数据质量评估\n- 关键发现3条\n- 风险点2条\n- 行动建议3条\n\n然后点【⬇️ 下载Markdown报告】，用 Word 或记事本打开即可。",
         "Markdown 文件可以直接复制内容到 Word、邮件或 PPT 里。"),
    ]

    for icon, title, content, tip in steps_guide:
        with st.expander(f"{icon} {title}", expanded=False):
            st.markdown(content)
            st.markdown(f'<div class="tutorial-step">💡 <b>小贴士：</b>{tip}</div>', unsafe_allow_html=True)

    st.divider()

    # 常见问题
    st.markdown("### ❓ 常见问题")
    faqs = [
        ("API Key 是什么，在哪里获取？",
         "API Key 是调用 AI 服务的凭证，相当于账号密码。去 [siliconflow.cn](https://siliconflow.cn) 注册账号，进入控制台 → API Keys → 创建，复制粘贴到侧边栏即可。新用户有免费额度。"),
        ("会不会泄露我的数据？",
         "你的数据只在你的浏览器和 SiliconFlow 的 AI 服务之间传输，用于生成分析结果。工具本身不保存任何数据，刷新页面后数据全部清除。建议对包含敏感信息的数据先用【🔒 数据脱敏】功能处理。"),
        ("AI 分析很慢怎么办？",
         "免费模型响应较慢（5-15秒），付费模型（DeepSeek-V3）速度更快（2-5秒）。如果一直转圈超过30秒，可能是模型繁忙，换一个模型试试，或者稍后重试。"),
        ("上传文件后页面报错怎么办？",
         "1. 确认文件是 .xlsx 或 .xls 格式\n2. 确认文件没有密码保护\n3. 确认文件大小不超过50MB\n4. 如果第一行是标题行（推荐），工具识别效果更好"),
        ("可以同时分析多个文件吗？",
         "可以。顶部有4个上传框，可以同时上传 Excel、Word、PPT。也可以用【🔗 数据合并】Tab 把多个 Excel 合并成一个再分析。"),
    ]
    for q, a in faqs:
        with st.expander(f"**Q: {q}**"):
            st.write(a)

    st.divider()
    st.markdown("**🎉 准备好了吗？上传你的第一个 Excel 文件开始吧！**")
