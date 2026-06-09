import streamlit as st
import pandas as pd
import re
import altair as alt
import io
from openai import OpenAI

# ================= 页面基础设置 =================
st.set_page_config(page_title="Facebook 投放自动化报告 (全局版)", layout="wide", initial_sidebar_state="expanded")

# ================= 🚀 终极无空白页 PDF 打印样式 =================
st.markdown("""
<style>
.pdf-table {
    width: 100%;
    border-collapse: collapse;
    margin-bottom: 20px;
    font-family: sans-serif;
    font-size: 14px;
    text-align: left;
}
.pdf-table th {
    background-color: #f0f2f6;
    color: #31333F;
    font-weight: 600;
    padding: 10px 12px;
    border-bottom: 1px solid #e6e6e9;
    white-space: nowrap;
}
.pdf-table td {
    padding: 8px 12px;
    border-bottom: 1px solid #e6e6e9;
    color: #31333F;
}
.pdf-table tr:hover { background-color: #f8f9fa; }

@media print {
    section[data-testid="stSidebar"] { display: none !important; }
    header { display: none !important; }
    [data-testid="stDownloadButton"] { display: none !important; }
    .stButton { display: none !important; } 
    .block-container { max-width: 100% !important; width: 100% !important; padding: 0 !important; }
    .pdf-table th, .pdf-table td { font-size: 12px; padding: 5px 8px; }
    .page-break-separator {
        page-break-before: always !important;
        break-before: page !important;
        display: block; width: 100%; height: 1px; visibility: hidden;
    }
    .pdf-table, [data-testid="stVegaLiteChart"] { page-break-inside: avoid !important; }
    .stTextArea textarea {
        border: none !important; background-color: transparent !important; color: #000 !important;
        padding: 0 !important; font-size: 14px !important; resize: none !important; overflow: hidden !important;
        page-break-inside: avoid !important;
    }
    hr { display: none !important; }
    @page { margin: 10mm; size: landscape; }
}
</style>
""", unsafe_allow_html=True)

st.title("📊 Facebook 广告投放自动化报告 (全局聚合版)")

# ================= 1. 侧边栏：上传数据 =================
st.sidebar.header("📁 上传数据源 (支持 CSV/Excel)")
st.sidebar.markdown("本次分析**不区分广告组**，请直接上传全局维度的数据报表：")

file_types = ['csv', 'xlsx', 'xls']
fb_day_file = st.sidebar.file_uploader("1. FB-分天", type=file_types)
fb_age_file = st.sidebar.file_uploader("2. FB-分年龄", type=file_types)
fb_gender_file = st.sidebar.file_uploader("3. FB-分性别", type=file_types)
fb_placement_file = st.sidebar.file_uploader("4. FB-分版位", type=file_types)
fb_creative_file = st.sidebar.file_uploader("5. FB-素材", type=file_types)
dt_day_file = st.sidebar.file_uploader("6. DT-分天留存", type=file_types)
dt_creative_file = st.sidebar.file_uploader("7. DT-分素材留存", type=file_types)

# ================= 💡 侧边栏：AI 智脑配置 =================
st.sidebar.markdown("---")
st.sidebar.header("🤖 AI 自动分析配置")
api_key = st.sidebar.text_input("🔑 API Key", type="password", help="在此输入 DeepSeek API Key")
api_base = st.sidebar.text_input("🌐 Base URL", value="https://api.deepseek.com/v1", help="DeepSeek 官方接口地址")
model_name = st.sidebar.text_input("🧠 模型名称", value="deepseek-chat", help="DeepSeek 模型名称")

# ================= 通用工具函数 =================

@st.cache_data(show_spinner=False)
def load_data(file_uploader):
    if file_uploader is None: return pd.DataFrame()
    file_extension = file_uploader.name.split('.')[-1].lower()
    bytes_data = file_uploader.getvalue()
    if file_extension in ['xls', 'xlsx']:
        try: return pd.read_excel(io.BytesIO(bytes_data))
        except Exception as e:
            st.error(f"⚠️ 无法读取 Excel 文件【{file_uploader.name}】。报错: {e}")
            return pd.DataFrame()
    elif file_extension == 'csv':
        encodings = ['utf-8-sig', 'utf-8', 'gbk', 'gb18030', 'utf-16', 'utf-16le', 'latin1']
        for enc in encodings:
            try:
                df = pd.read_csv(io.BytesIO(bytes_data), encoding=enc)
                if df.shape[1] == 1:
                    df_tab = pd.read_csv(io.BytesIO(bytes_data), encoding=enc, sep='\t')
                    if df_tab.shape[1] > 1: return df_tab
                return df
            except Exception:
                continue
        st.error(f"⚠️ 无法解析文件【{file_uploader.name}】的编码。")
        return pd.DataFrame()
    else: return pd.DataFrame()

def standardize_fb_df(df):
    if df.empty: return df
    df.columns = [str(c).strip() for c in df.columns]
    mapping = {
        'Reporting starts': '日期', '报告开始日期': '日期', '单日': '日期',
        'Ad name': '素材名', '广告名称': '素材名', '广告': '素材名',
        'Amount spent (USD)': '花费', '已花费金额 (USD)': '花费', '花费': '花费',
        'Impressions': '展示量', '展示次数': '展示量',
        'Clicks (all)': '点击量', '全部点击量': '点击量', '链接点击量': '点击量', '点击量': '点击量', '点击量（全部）': '点击量',
        'Age': '年龄', 'Gender': '性别', 
        'Platform': '平台', 'Placement': '版位', '版位': '版位'
    }
    df = df.rename(columns=mapping)
    if 'App installs' in df.columns: df = df.rename(columns={'App installs': '安装量'})
    elif '移动应用安装' in df.columns: df = df.rename(columns={'移动应用安装': '安装量'})
    elif '移动应用安装量' in df.columns: df = df.rename(columns={'移动应用安装量': '安装量'})
    elif '成效' in df.columns: df = df.rename(columns={'成效': '安装量'})
    elif 'Results' in df.columns: df = df.rename(columns={'Results': '安装量'})
    df = df.loc[:, ~df.columns.duplicated()]
    return df

def clean_percentage(val):
    if isinstance(val, str) and '%' in val:
        try: return float(val.replace('%', '')) / 100
        except ValueError: return 0.0
    return val

def clean_date(val):
    if isinstance(val, str):
        match = re.search(r'\d{4}-\d{2}-\d{2}', val)
        if match: return match.group(0)
        match = re.search(r'\d{4}/\d{2}/\d{2}', val)
        if match: return match.group(0).replace('/', '-')
    return val

def format_custom_table(df, dimensions, metrics):
    if df.empty: return df
    df = df.copy()
    for col in ['展示量', '点击量', '安装量']:
        if col in df.columns: df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0).astype(int)
    for col in ['花费']:
        if col in df.columns: df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0.0)
            
    if '点击量' in df.columns and '展示量' in df.columns:
        df['CTR'] = (df['点击量'] / df['展示量']).replace([float('inf'), -float('inf')], 0).fillna(0)
    if '安装量' in df.columns and '点击量' in df.columns:
        df['CVR'] = (df['安装量'] / df['点击量']).replace([float('inf'), -float('inf')], 0).fillna(0)
    if '花费' in df.columns and '安装量' in df.columns:
        df['CPI'] = df.apply(lambda row: row['花费'] / row['安装量'] if row['安装量'] > 0 else 0.0, axis=1)
        
    if '安装量占比' in metrics and '安装量' in df.columns:
        total = df['安装量'].sum()
        df['安装量占比'] = (df['安装量'] / total).fillna(0) if total > 0 else 0.0
        
    for col in metrics:
        if col not in df.columns: df[col] = "-"
            
    for col in ['花费', 'CPI']:
        if col in df.columns: df[col] = df[col].apply(lambda x: round(float(x), 2) if isinstance(x, (int, float)) else x)
            
    pct_cols = ['CTR', 'CVR', '安装量占比', '次日留存', 'ROI']
    for col in pct_cols:
        if col in df.columns: df[col] = df[col].apply(lambda x: f"{x:.2%}" if pd.notnull(x) and isinstance(x, (int, float)) else x)
            
    final_cols = dimensions + metrics
    return df[[c for c in final_cols if c in df.columns]]

def show_table(df):
    if df.empty: return
    display_df = df.copy()
    for col in ['花费', 'CPI']:
        if col in display_df.columns: display_df[col] = display_df[col].apply(lambda x: f"{x:.2f}" if isinstance(x, (int, float)) else x)
    html = display_df.to_html(index=False, classes='pdf-table', border=0, justify='left')
    st.markdown(html, unsafe_allow_html=True)

def draw_pie_chart_with_labels(df, category_col, value_col="安装量"):
    if df.empty or value_col not in df.columns or category_col not in df.columns: return None
    pie_data = df.groupby(category_col, as_index=False)[value_col].sum()
    pie_data = pie_data[pie_data[value_col] > 0]
    if pie_data.empty: return None
    
    total = pie_data[value_col].sum()
    pie_data['percent'] = pie_data[value_col] / total
    pie_data['percent_label'] = pie_data['percent'].apply(lambda x: f"{x:.1%}" if x > 0.03 else "")

    base = alt.Chart(pie_data).encode(theta=alt.Theta(f"{value_col}:Q", stack=True))
    pie = base.mark_arc(outerRadius=150, innerRadius=60).encode(
        color=alt.Color(f"{category_col}:N", legend=alt.Legend(title=category_col, orient='right')),
        tooltip=[category_col, value_col, alt.Tooltip('percent:Q', format='.1%', title='占比')]
    )
    text = base.mark_text(radius=100, size=16, color='white', fontStyle='bold', align='center', baseline='middle').encode(text='percent_label:N')
    return (pie + text).properties(height=350)

def draw_dual_axis_chart(chart_data):
    if chart_data.empty or '日期' not in chart_data.columns or '花费' not in chart_data.columns: return None
    base = alt.Chart(chart_data).encode(x=alt.X('日期:O', title='', axis=alt.Axis(labelAngle=-45)))
    bar = base.mark_bar(color='#5B9BD5', opacity=0.8, size=25).encode(
        y=alt.Y('花费:Q', title='花费 (USD)', axis=alt.Axis(titleColor='#5B9BD5'))
    )
    if 'ROI' in chart_data.columns and chart_data['ROI'].sum() > 0:
        line = base.mark_line(color='#ED7D31', strokeWidth=3).encode(
            y=alt.Y('ROI:Q', title='ROI', axis=alt.Axis(titleColor='#ED7D31', format='%'))
        )
        points = base.mark_circle(color='#ED7D31', size=70).encode(
            y=alt.Y('ROI:Q'),
            tooltip=[alt.Tooltip('日期:O'), alt.Tooltip('花费:Q'), alt.Tooltip('ROI:Q', format='.2%')]
        )
        return alt.layer(bar, line + points).resolve_scale(y='independent').properties(height=350)
    return bar.properties(height=350)

def get_ai_insight(df, context):
    try:
        client = OpenAI(api_key=api_key, base_url=api_base, timeout=25.0)
        # AI 优化：只取前20条核心数据并转为 CSV，杜绝 tabulate 包报错！
        lean_df = df.head(20) 
        data_str = lean_df.to_csv(index=False)
        
        prompt = f"""
        你是一位极其专业的 Facebook 广告投放资深优化师。请根据以下【{context}】的数据报表，进行深度分析。
        要求严格按照以下 3 段式结构输出（总字数控制在 100-150 字以内，切勿使用客套话，直接输出干货）：
        1. 核心结论：(一句话总结花钱最多、转化最好或最差的核心问题)
        2. 数据分析：(提炼支撑结论的核心数据，如成本CPI、次日留存、ROI表现等)
        3. 优化洞察：(明确给出具有实操性的下一步动作，如调整受众/版位预算、关停某素材、扩量等)
        
        待分析数据如下：\n{data_str}
        """
        response = client.chat.completions.create(
            model=model_name, messages=[{"role": "user", "content": prompt}], temperature=0.7
        )
        return response.choices[0].message.content
    except Exception as e:
        error_msg = str(e)
        if "insufficient" in error_msg.lower() or "402" in error_msg: return "⚠️ DeepSeek 提示余额不足，请联系管理员充值。"
        elif "401" in error_msg or "auth" in error_msg.lower(): return "⚠️ API Key 错误，请检查输入的 Key 是否正确。"
        else: return f"⚠️ AI 生成出错: {error_msg}"

def render_module_header(title):
    st.markdown('<div class="page-break-separator"></div>', unsafe_allow_html=True)
    st.markdown(f"""
    <div style="background-color:#f0f2f6; padding:12px; border-radius:8px; margin-bottom:15px;">
    <h3 style="color:#1f77b4; margin:0;">{title}</h3>
    </div>
    """, unsafe_allow_html=True)

# ================= 定义各层级需要的标准指标 =================
FULL_METRICS = ['安装量', 'CPI', '花费', '展示量', '点击量', 'CTR', 'CVR', '次日留存', 'ROI']
AGE_GENDER_METRICS = ['安装量', '花费', 'CPI', '安装量占比']
PLACEMENT_METRICS = ['安装量', 'CPI', '花费', '展示量', '点击量', 'CTR', 'CVR']

# ================= 核心数据全局处理 =================
if fb_day_file and dt_day_file:
    
    fb_day = standardize_fb_df(load_data(fb_day_file))
    dt_day = load_data(dt_day_file)
    fb_age = standardize_fb_df(load_data(fb_age_file))
    fb_gender = standardize_fb_df(load_data(fb_gender_file))
    fb_placement = standardize_fb_df(load_data(fb_placement_file))
    fb_creative = standardize_fb_df(load_data(fb_creative_file))
    dt_creative = load_data(dt_creative_file)
    
    agg_cols = [c for c in ['花费', '展示量', '点击量', '安装量'] if c in fb_day.columns]

    # --- 处理分天聚合 ---
    if not fb_day.empty and '日期' in fb_day.columns:
        fb_day['日期'] = fb_day['日期'].apply(clean_date)
        for c in agg_cols: fb_day[c] = pd.to_numeric(fb_day[c], errors='coerce').fillna(0).astype(float)
        fb_day = fb_day.groupby('日期', as_index=False)[agg_cols].sum()
        
    if not dt_day.empty:
        dt_day = dt_day.rename(columns={'次日留存率(%)': '次日留存', '实际ROI(%)': 'ROI'})
        if '日期' in dt_day.columns:
            dt_day['日期'] = dt_day['日期'].apply(clean_date)
            if '次日留存' in dt_day.columns: dt_day['次日留存'] = dt_day['次日留存'].apply(clean_percentage)
            if 'ROI' in dt_day.columns: dt_day['ROI'] = dt_day['ROI'].apply(clean_percentage)
            dt_cols = [c for c in ['日期', '次日留存', 'ROI'] if c in dt_day.columns]
            dt_day = dt_day.groupby('日期', as_index=False)[dt_cols[1:]].mean()

    daily_merged = pd.merge(fb_day, dt_day, on='日期', how='left') if not dt_day.empty and not fb_day.empty else fb_day

    # --- 计算全局统计 ---
    total_data = {'维度': '🔥 全局大盘汇总 (Total)'}
    if not fb_day.empty:
        for col in agg_cols: total_data[col] = fb_day[col].sum()
    if not dt_day.empty:
        if '次日留存' in dt_day.columns: total_data['次日留存'] = dt_day['次日留存'].mean()
        if 'ROI' in dt_day.columns: total_data['ROI'] = dt_day['ROI'].mean()
    final_summary = pd.DataFrame([total_data])

    # --- 处理受众与版位聚合 ---
    if not fb_age.empty and '年龄' in fb_age.columns:
        for c in agg_cols: fb_age[c] = pd.to_numeric(fb_age[c], errors='coerce').fillna(0).astype(float)
        fb_age = fb_age.groupby('年龄', as_index=False)[agg_cols].sum()

    if not fb_gender.empty and '性别' in fb_gender.columns:
        for c in agg_cols: fb_gender[c] = pd.to_numeric(fb_gender[c], errors='coerce').fillna(0).astype(float)
        fb_gender = fb_gender.groupby('性别', as_index=False)[agg_cols].sum()

    if not fb_placement.empty and '版位' in fb_placement.columns:
        for c in agg_cols: fb_placement[c] = pd.to_numeric(fb_placement[c], errors='coerce').fillna(0).astype(float)
        fb_placement = fb_placement.groupby('版位', as_index=False)[agg_cols].sum()

    # --- 处理素材聚合 ---
    creative_merged = pd.DataFrame()
    if not fb_creative.empty:
        for c in agg_cols: fb_creative[c] = pd.to_numeric(fb_creative[c], errors='coerce').fillna(0).astype(float)
        fb_c_agg = fb_creative.groupby('素材名', as_index=False)[agg_cols].sum() if '素材名' in fb_creative.columns else fb_creative
        
        if not dt_creative.empty:
            dt_creative = standardize_fb_df(dt_creative)  # 同意重命名‘广告’至‘素材名’
            dt_creative = dt_creative.rename(columns={'次日留存率(%)': '次日留存', '实际ROI(%)': 'ROI'})
            if '素材名' in dt_creative.columns:
                if '次日留存' in dt_creative.columns: dt_creative['次日留存'] = dt_creative['次日留存'].apply(clean_percentage)
                if 'ROI' in dt_creative.columns: dt_creative['ROI'] = dt_creative['ROI'].apply(clean_percentage)
                dt_cols = [c for c in ['素材名', '次日留存', 'ROI'] if c in dt_creative.columns]
                dt_c_agg = dt_creative.groupby('素材名', as_index=False)[dt_cols[1:]].mean()
                creative_merged = pd.merge(fb_c_agg, dt_c_agg, on='素材名', how='left')
            else: creative_merged = fb_c_agg
        else: creative_merged = fb_c_agg

    st.success("✅ 全局数据已聚合完成！请确认左侧边栏已填写 API Key，点击获取全局大盘 AI 分析。")
    generate_all = st.button("🧠 一键获取大盘深度分析报告", type="primary", use_container_width=True)
    
    if generate_all:
        if not api_key:
            st.error("⚠️ 请先在左侧边栏填入 API Key！")
            st.stop()
        else: st.session_state["trigger_ai"] = True

    is_trigger_ai = st.session_state.get("trigger_ai", False)

    # ================= 渲染模块一：大盘总览 =================
    st.header("🏆 一、全局大盘总览")
    df_summary_show = format_custom_table(final_summary, ['维度'], FULL_METRICS)
    show_table(df_summary_show)
    
    key_sum = "input_summary_global"
    if key_sum not in st.session_state: st.session_state[key_sum] = ""
    if is_trigger_ai:
        with st.spinner("🤖 AI 正在诊断全局表现..."):
            st.session_state[key_sum] = get_ai_insight(df_summary_show, "全局数据汇总")
    st.text_area("✍️ 大盘核心结论：", key=key_sum, height=130)

    # ================= 渲染模块二：分天趋势 =================
    if not daily_merged.empty:
        render_module_header("📅 二、大盘分天趋势")
        chart_data = daily_merged.copy()
        dual_chart = draw_dual_axis_chart(chart_data)
        if dual_chart: st.altair_chart(dual_chart, use_container_width=True)
        
        df_daily_show = format_custom_table(daily_merged.sort_values('日期', ascending=False), ['日期'], FULL_METRICS)
        show_table(df_daily_show)
        
        key_daily = "input_daily_global"
        if key_daily not in st.session_state: st.session_state[key_daily] = ""
        if is_trigger_ai:
            with st.spinner("🤖 AI 正在分析时间周期趋势..."):
                st.session_state[key_daily] = get_ai_insight(df_daily_show.head(7), "最近7天大盘趋势变化")
        st.text_area("✍️ 分天趋势洞察：", key=key_daily, height=130)

    # ================= 渲染模块三：受众画像 =================
    if not fb_age.empty or not fb_gender.empty:
        render_module_header("👥 三、受众画像分析")
        df_audience_feed = pd.DataFrame()
        
        if not fb_age.empty:
            st.markdown("##### 🟢 分年龄占比分布")
            pie_age = draw_pie_chart_with_labels(fb_age, '年龄', '安装量')
            if pie_age: st.altair_chart(pie_age, use_container_width=True)
            df_age_show = format_custom_table(fb_age, ['年龄'], AGE_GENDER_METRICS)
            show_table(df_age_show)
            df_audience_feed = pd.concat([df_audience_feed, df_age_show])

        if not fb_gender.empty:
            st.markdown("##### 🟣 分性别占比分布")
            pie_gender = draw_pie_chart_with_labels(fb_gender, '性别', '安装量')
            if pie_gender: st.altair_chart(pie_gender, use_container_width=True)
            df_gender_show = format_custom_table(fb_gender, ['性别'], AGE_GENDER_METRICS)
            show_table(df_gender_show)
            df_audience_feed = pd.concat([df_audience_feed, df_gender_show])
            
        key_aud = "input_aud_global"
        if key_aud not in st.session_state: st.session_state[key_aud] = ""
        if is_trigger_ai:
            with st.spinner("🤖 AI 正在提炼主力受众结构..."):
                st.session_state[key_aud] = get_ai_insight(df_audience_feed, "受众年龄与性别画像对比")
        st.text_area("✍️ 受众画像洞察：", key=key_aud, height=130)

    # ================= 渲染模块四：版位表现 =================
    if not fb_placement.empty:
        render_module_header("📱 四、全局版位效率表现")
        df_placement_show = format_custom_table(fb_placement.sort_values(by='花费', ascending=False), ['版位'], PLACEMENT_METRICS)
        show_table(df_placement_show)
        
        key_pla = "input_pla_global"
        if key_pla not in st.session_state: st.session_state[key_pla] = ""
        if is_trigger_ai:
            with st.spinner("🤖 AI 正在诊断版位资源倾斜情况..."):
                st.session_state[key_pla] = get_ai_insight(df_placement_show.head(5), "消耗Top5的核心版位效率差异")
        st.text_area("✍️ 版位表现洞察：", key=key_pla, height=130)

    # ================= 渲染模块五：核心素材 =================
    if not creative_merged.empty:
        render_module_header("🖼️ 五、全局核心素材打通明细")
        creative_merged = creative_merged.sort_values(by='花费', ascending=False)
        df_creative_show = format_custom_table(creative_merged, ['素材名'], FULL_METRICS)
        show_table(df_creative_show)
        
        key_cre = "input_cre_global"
        if key_cre not in st.session_state: st.session_state[key_cre] = ""
        if is_trigger_ai:
            with st.spinner("🤖 AI 正在筛选优质高潜素材..."):
                st.session_state[key_cre] = get_ai_insight(df_creative_show.head(8), "全局跑量Top8的素材转化与回收表现")
        st.text_area("✍️ 素材跑量与回本洞察：", key=key_cre, height=130)

    if is_trigger_ai:
        st.session_state["trigger_ai"] = False

else:
    st.info("👋 欢迎使用全局分析工具！请在左侧上传报表 (支持 CSV/Excel)。它能自动对齐各类数据，提炼宏观结论。")