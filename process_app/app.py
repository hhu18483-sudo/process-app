"""
工艺文件自动生成系统 - Streamlit Web应用
部署: Streamlit Cloud
使用: 手机/电脑浏览器打开即可
"""

import os
import sys
import tempfile
import hashlib
from datetime import datetime
from pathlib import Path

import streamlit as st
from process_engine import (
    extract_pdf_text,
    extract_drawing_info,
    analyze_process_steps,
    determine_final_step_type,
    generate_process_file,
)

# ─── 页面配置 ───
st.set_page_config(
    page_title="工艺文件自动生成系统",
    page_icon="🏭",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ─── 样式 ───
st.markdown("""
<style>
    .main-header {
        text-align: center;
        padding: 1.5rem 0 0.5rem 0;
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        color: white;
        border-radius: 12px;
        margin-bottom: 2rem;
    }
    .main-header h1 { font-size: 2rem; margin: 0; }
    .main-header p { font-size: 0.95rem; margin: 0.5rem 0 0 0; opacity: 0.9; }
    .step-box {
        background: #f8f9fa;
        border-left: 4px solid #667eea;
        padding: 1rem;
        border-radius: 8px;
        margin: 0.5rem 0;
    }
    .stButton > button {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%) !important;
        color: white !important;
        font-size: 1.1rem !important;
        padding: 0.6rem 2rem !important;
        border: none !important;
        border-radius: 8px !important;
        width: 100% !important;
    }
    .success-banner {
        background: #d4edda;
        border: 1px solid #c3e6cb;
        color: #155724;
        padding: 1rem;
        border-radius: 8px;
        text-align: center;
        font-size: 1.1rem;
    }
    .info-card {
        background: #e8f0fe;
        border-radius: 8px;
        padding: 1rem;
        margin: 0.5rem 0;
    }
    @media (max-width: 768px) {
        .main-header h1 { font-size: 1.4rem; }
    }
</style>
""", unsafe_allow_html=True)

# ─── 页面标题 ───
st.markdown("""
<div class="main-header">
    <h1>🏭 工艺文件自动生成系统</h1>
    <p>上传PDF图纸 → AI自动提取信息 → 自动编排工序 → 导出工艺Excel文件</p>
</div>
""", unsafe_allow_html=True)

# ─── 初始化 session_state ───
for key, default in {
    "step": 1,
    "project_info": {},
    "uploaded_files": None,
    "generated_file": None,
    "generated_name": "",
    "drawings_info": [],
}.items():
    if key not in st.session_state:
        st.session_state[key] = default

TEMPLATE_PATH = os.path.join(os.path.dirname(__file__), "工艺模板.xls")

# ═══════════════════════════════════
# 第1步：填写项目基本信息
# ═══════════════════════════════════

st.markdown("### 📝 第一步：填写项目信息")

col1, col2, col3 = st.columns(3)
with col1:
    work_number = st.text_input(
        "工作号 *", "",
        placeholder="例: 171126611",
        help="对应明细表中的工作号"
    )
with col2:
    project_name = st.text_input(
        "项目名称 *", "",
        placeholder="例: 大觉山齿轨车",
        help="对应工艺卡片的'产品名称'"
    )
with col3:
    plan_source = st.text_input(
        "计划来源 *", "",
        placeholder="例: 新下计划",
        help="明细表头的'计划来源'"
    )

col4, col5 = st.columns(2)
with col4:
    plan_name = st.text_input(
        "计划名称 *", "",
        placeholder="例: 关于新增前照灯支架事宜",
        help="计划的具体名称"
    )
with col5:
    author = st.text_input(
        "编制人员 *", "",
        placeholder="例: 小六",
        help="工艺文件编制人"
    )

# ─── 上传图纸 ───
st.markdown("---")
st.markdown("### 📁 第二步：上传PDF图纸")
st.caption("支持批量上传，每份PDF对应一行BOM、一张工艺卡片")

uploaded_files = st.file_uploader(
    "拖拽文件到此处或点击浏览",
    type=["pdf"],
    accept_multiple_files=True,
    label_visibility="collapsed",
)

if uploaded_files:
    st.session_state.uploaded_files = uploaded_files
    st.info(f"📎 已选择 **{len(uploaded_files)}** 份图纸")

    # 显示文件列表
    with st.expander("查看已上传文件列表"):
        for i, f in enumerate(uploaded_files, 1):
            st.write(f"{i}. {f.name} ({f.size // 1024} KB)")

# ─── 生成按钮 ───
st.markdown("---")
gen_col1, gen_col2, gen_col3 = st.columns([1, 2, 1])
with gen_col2:
    generate_btn = st.button(
        "🚀 开始生成工艺文件",
        disabled=not (work_number and project_name and plan_source and plan_name and author and uploaded_files),
        use_container_width=True,
    )

# ═══════════════════════════════════
# 处理逻辑
# ═══════════════════════════════════

if generate_btn:
    st.markdown("---")
    st.markdown("### ⚙️ 处理中...")

    progress = st.progress(0, text="准备中...")
    status_area = st.empty()

    project_info = {
        "work_number": work_number.strip(),
        "project_name": project_name.strip(),
        "plan_source": plan_source.strip(),
        "plan_name": plan_name.strip(),
        "author": author.strip(),
        "date": datetime.now().strftime("%Y.%m.%d"),
    }
    st.session_state.project_info = project_info

    # ── 处理每份PDF ──
    pdf_files = []
    for f in uploaded_files:
        f.seek(0)
        pdf_files.append((f.name, f.read()))

    total = len(pdf_files)
    drawings_info = []
    errors = []

    for idx, (fname, fbytes) in enumerate(pdf_files, 1):
        progress_val = int(idx / total * 80)
        progress.progress(progress_val / 100, text=f"正在分析: {fname}")
        status_area.info(f"🔍 正在识别: {fname} ...")

        try:
            # 提取PDF文本
            text = extract_pdf_text(fbytes)
            if not text or len(text) < 5:
                errors.append(f"❌ {fname}: 无法提取文字内容（可能是扫描件或图片型PDF）")
                continue

            # 提取图纸信息
            info = extract_drawing_info(text)
            if not info.get("drawing_number"):
                info["drawing_number"] = os.path.splitext(fname)[0][:20]

            # 分析工序
            steps = analyze_process_steps(text, info.get("drawing_name", ""))

            # 末工序类型
            final_type = determine_final_step_type(
                info.get("drawing_name", ""), text
            )
            if steps:
                steps[-1]["name"] = final_type

            info["steps"] = steps
            info["filename"] = fname
            info["step_count"] = len(steps)
            drawings_info.append(info)

            status_area.success(
                f"✅ {fname}: 图号={info['drawing_number']}, "
                f"名称={info['drawing_name']}, "
                f"材质={info.get('material', '待确认')}, "
                f"工序={len(steps)}道"
            )

        except Exception as e:
            errors.append(f"❌ {fname}: {str(e)}")

    # ── 显示错误 ──
    if errors:
        st.markdown("#### ⚠️ 处理警告")
        for err in errors:
            st.warning(err)

    if not drawings_info:
        st.error("未能成功识别任何图纸信息，请确认PDF包含文字层（非扫描件）")
        st.stop()

    # ── 生成工艺文件 ──
    progress.progress(0.85, text="正在生成工艺Excel文件...")
    status_area.info("📝 正在按模板格式生成工艺文件...")

    try:
        output_path = os.path.join(tempfile.gettempdir(), "工艺输出.xls")
        from process_engine import fill_excel_template

        fill_excel_template(
            TEMPLATE_PATH,
            output_path,
            project_info,
            drawings_info,
            [d["steps"] for d in drawings_info],
        )

        # 生成最终文件名
        out_name = (
            f"{project_info['work_number']} "
            f"{project_info['project_name']} "
            f"{project_info['plan_source']} "
            f"{project_info['plan_name']} "
            f"{project_info['author']} "
            f"{project_info['date']}.xls"
        )

        progress.progress(1.0, text="完成！")
        status_area.success(f"✅ 工艺文件生成完毕！共 {len(drawings_info)} 张图纸，{sum(d['step_count'] for d in drawings_info)} 道工序")

        # ── 读取文件提供下载 ──
        with open(output_path, "rb") as f:
            st.session_state.generated_data = f.read()
        st.session_state.generated_name = out_name
        st.session_state.drawings_info = drawings_info
        st.session_state.step = 3

    except Exception as e:
        st.error(f"生成工艺文件时出错: {str(e)}")
        st.stop()

# ═══════════════════════════════════
# 结果显示 + 下载
# ═══════════════════════════════════

if st.session_state.get("generated_data") and st.session_state.get("drawings_info"):
    st.markdown("---")
    st.markdown("### ✅ 工艺文件生成完毕")

    drawings_info = st.session_state.drawings_info

    # 摘要
    col_a, col_b, col_c, col_d = st.columns(4)
    with col_a:
        st.metric("图纸数量", f"{len(drawings_info)} 份")
    with col_b:
        st.metric("工序总计", f"{sum(d['step_count'] for d in drawings_info)} 道")
    with col_c:
        st.metric("BOM行数", f"{len(drawings_info)} 行")
    with col_d:
        st.metric("模板格式", "✅ 已保留")

    # 详情表
    st.markdown("#### 📋 识别结果明细")
    table_data = []
    for i, d in enumerate(drawings_info, 1):
        table_data.append({
            "序号": i,
            "图号": d.get("drawing_number", "?"),
            "名称": d.get("drawing_name", "?"),
            "材质规格": d.get("material", "?"),
            "板厚": d.get("thickness", ""),
            "工序数": d.get("step_count", 0),
            "末工序": d.get("steps", [{}])[-1].get("name", "") if d.get("steps") else "",
        })
    st.dataframe(table_data, use_container_width=True, hide_index=True)

    # 每份图纸的工序预览
    with st.expander("🔍 查看每张图纸的工序详情"):
        for i, d in enumerate(drawings_info, 1):
            st.markdown(f"**{i}. {d.get('drawing_number', '?')} - {d.get('drawing_name', '?')}**")
            if d.get("steps"):
                for s in d["steps"]:
                    name = s.get("name", "")
                    seq = s.get("seq", "")
                    content = s.get("content", "")
                    if content or name:
                        st.text(f"  {seq:>4}  {name:<6}  {content}")
            st.markdown("")

    # 下载按钮
    st.markdown("#### ⬇ 下载工艺文件")
    st.download_button(
        label=f"📥 下载 {st.session_state.generated_name}",
        data=st.session_state.generated_data,
        file_name=st.session_state.generated_name,
        mime="application/vnd.ms-excel",
        use_container_width=True,
    )

    # 提示
    st.markdown(f"""
    <div class="info-card">
        <strong>📌 使用说明：</strong><br>
        • 下载后用 Excel 打开，核对并补充 <strong>数量、单位、备注</strong> 等字段<br>
        • 模板格式（列宽、行高、字体）已自动保留<br>
        • 如某道工序不合适，可在 Excel 中直接修改<br>
        • 确认无误后打印或存档
    </div>
    """, unsafe_allow_html=True)

    # 重新开始
    if st.button("🔄 处理新的批次", use_container_width=True):
        for key in list(st.session_state.keys()):
            del st.session_state[key]
        st.rerun()

# ─── 底部 ───
st.markdown("---")
st.markdown("""
<div style="text-align: center; color: #999; font-size: 0.85rem;">
    工艺文件自动生成系统 v1.0 · 按工艺模板格式输出 · 格式不变
</div>
""", unsafe_allow_html=True)
