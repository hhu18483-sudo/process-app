"""
工艺文件自动生成引擎
功能：
1. 从PDF图纸提取图号、名称、材质
2. 按模板格式生成BOM明细表
3. 根据图纸特征自动编排工序，生成工艺卡片
4. 导出Excel工艺文件
"""

import os
import re
import io
import copy
from datetime import datetime
from typing import List, Dict, Optional, Tuple

import xlrd
from xlutils.copy import copy as xl_copy
import openpyxl
from openpyxl.utils import get_column_letter


# ============================================================
# PDF 文本提取（依赖 pdfplumber + PyPDF2）
# ============================================================

def extract_pdf_text(file_bytes: bytes) -> str:
    """从PDF字节流提取全部文本"""
    text_parts = []

    # 方案1：pdfplumber（主方案，提取效果好）
    try:
        import pdfplumber
        with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
            for page in pdf.pages:
                t = page.extract_text()
                if t:
                    text_parts.append(t)
        if text_parts:
            return "\n".join(text_parts)
    except Exception:
        pass

    # 方案2：PyPDF2（后备方案）
    try:
        from PyPDF2 import PdfReader
        reader = PdfReader(io.BytesIO(file_bytes))
        for page in reader.pages:
            t = page.extract_text()
            if t:
                text_parts.append(t)
    except Exception:
        pass

    return "\n".join(text_parts)


# ============================================================
# 从图纸文本中提取关键信息
# ============================================================

def extract_drawing_info(text: str) -> Dict[str, str]:
    """
    从PDF图纸文本中提取：图号、图纸名称、材质/材料牌号、板厚
    返回 dict: {drawing_number, drawing_name, material, thickness, raw_text}
    """
    info = {
        "drawing_number": "",
        "drawing_name": "",
        "material": "",
        "thickness": "",
        "raw_text": text,
    }

    # ─── 清理文本 ───
    # 按行处理
    lines = [l.strip() for l in text.split("\n") if l.strip()]

    # ─── 提取图号 ───
    # 常见模式: TZCM... / 数字字母组合(≥10位) / 标准的图号格式
    dwg_patterns = [
        r'\b([A-Z]{2,6}[0-9]{4,20})\b',           # TZCM1210204010 类
        r'\b([A-Z]{1,3}[0-9]{2,5}-[0-9]{2,5})\b', # 带连字符
        r'(?:图号|圖號|图\s*号|編號|编号)[:\s：]*([A-Za-z0-9\-]+)',
        r'\b([0-9]{10,20})\b',                      # 纯数字长图号
    ]
    for pat in dwg_patterns:
        m = re.search(pat, text, re.IGNORECASE)
        if m:
            info["drawing_number"] = m.group(1).strip()
            break

    # ─── 提取图纸名称 ───
    # 通常在标题栏"名称"栏
    name_patterns = [
        r'(?:名称|圖名|图名)[:\s：]*([^\n]{2,30})',
        r'(?:零件名称|工件名称)[:\s：]*([^\n]{2,30})',
    ]
    for pat in name_patterns:
        m = re.search(pat, text)
        if m:
            info["drawing_name"] = m.group(1).strip()
            break

    # 如果没匹配到，"名称"可能就在图纸文字靠前的中文短语
    if not info["drawing_name"]:
        # 尝试找标题栏附近较短的中文名称
        chinese_phrase = re.findall(r'[一-鿿]{2,15}(?:支架|板|座|轴|块|套|管|架|体|盖|环|盘)', text)
        if chinese_phrase:
            info["drawing_name"] = chinese_phrase[0]

    # ─── 提取材质 / 材料牌号 ───
    material_patterns = [
        r'(?:材质|材料|材料牌号)[:\s：]*([^\n]{2,40})',
        r'(?:牌号)[:\s：]*([^\n]{2,20})',
        r'\b(Q235[A-F]?|Q345[A-F]?|45#?|40Cr|42CrMo|20CrMnTi|HT[12]\d{2}|QT[4-7]\d{2}|ZG\d{2,}|1Cr18Ni9Ti|304|316L|6061|LY12|H62|T[234])\b',
        r'(?:钢|钢板|型钢|铸钢|铸铁|铝合金|不锈钢|黄铜)[^\n]{0,10}',
    ]
    for pat in material_patterns:
        m = re.search(pat, text, re.IGNORECASE)
        if m:
            mat = m.group(1).strip() if m.lastindex else m.group(0).strip()
            # 过滤明显不是材质的
            if len(mat) > 2 and not mat.startswith("图") and not mat.startswith("名称"):
                info["material"] = mat
                break

    # ─── 提取板厚 ───
    thickness_patterns = [
        r'(?:板厚|厚度|δ|t)[^\d]*(\d+\.?\d*)\s*(?:mm|毫米)?',
        r'(\d+\.?\d*)\s*mm\s*(?:厚|钢板|板)',
    ]
    for pat in thickness_patterns:
        m = re.search(pat, text, re.IGNORECASE)
        if m:
            info["thickness"] = m.group(1).strip()
            break

    return info


# ============================================================
# 根据图纸特征分析工艺工序
# ============================================================

def analyze_process_steps(drawing_text: str, drawing_name: str) -> List[Dict[str, str]]:
    """
    根据图纸文本分析工艺特征 → 返回工序列表
    返回: [{"seq": "10", "name": "钳工", "content": "...", "notes": "...", "params": "..."}, ...]
    """
    text = drawing_text
    steps = []
    seq = 0

    # ── 辅助函数 ──
    def next_seq():
        nonlocal seq
        seq += 10
        return str(seq)

    def step_num():
        """工序内容内的步骤编号"""
        return str(len(steps) + 1)  # 基于已添加的工序数

    # ── 检测特征 ──
    has_holes = bool(re.search(r'(?:孔|钻孔|Φ|φ|直径|沉孔|铰孔|螺纹孔|螺孔|攻丝|通孔|盲孔)', text))
    has_slots = bool(re.search(r'(?:腰形|槽|键槽|长圆孔|U[型形]槽)', text))
    has_weld = bool(re.search(r'(?:焊接|焊缝|焊后|组焊|拼焊)', text))
    has_surface_treatment = bool(re.search(r'(?:镀|发蓝|发黑|磷化|涂装|喷漆|喷砂|氧化|钝化|Fe/Zn|Dacromet)', text))
    has_heat_treatment = bool(re.search(r'(?:热处理|淬火|回火|退火|调质|渗碳|氮化)', text))
    has_bend = bool(re.search(r'(?:折弯|弯曲|弯形|成形)', text))
    has_thread = bool(re.search(r'(?:螺纹|攻丝|套丝|螺距)', text))
    has_mill = bool(re.search(r'(?:铣|铣削|平面|端面)', text))
    has_lathe = bool(re.search(r'(?:车|车削|外圆|内孔|端面|倒角)', text))
    has_deburr_req = bool(re.search(r'(?:去毛刺|飞边|毛边|锐角|倒钝|清除毛刺)', text))
    has_surface_finish = bool(re.search(r'(?:Ra\s*\d|粗糙度|▽)', text))
    has_accuracy = bool(re.search(r'(?:公差|精度|位置度|同轴度|垂直度|平行度|跳动)', text))

    # ── 提取技术要求段落 ──
    tech_req_text = ""
    tech_req_match = re.search(r'(?:技术要求|技术条件|备注|附注)[:\s：]*(.*?)(?=\n\s*\n|$)', text, re.DOTALL | re.IGNORECASE)
    if tech_req_match:
        tech_req_text = tech_req_match.group(1).strip()

    # 提取表面处理规范引用
    spec_refs = re.findall(r'(?:Q/|JB/|GB/|HB/|YB/)[A-Za-z0-9\s\-\./]+', text)
    spec_refs_str = "、".join(spec_refs[:3]) if spec_refs else ""

    # ── 提取尺寸参数 ──
    dimensions = re.findall(r'\b(\d+[×xX*]\d+)\b', text)  # 如 8*74, 8×35
    dims_str = "，".join(dimensions[:4]) if dimensions else ""

    # ── 判断零件类型 ──
    is_plate = bool(re.search(r'(?:板|平板|钣金|钢板)', text))
    is_shaft = bool(re.search(r'(?:轴|套筒|圆柱)', text))
    is_block = bool(re.search(r'(?:块|座|体|壳)', text))
    is_weldment = bool(re.search(r'(?:焊接件|组焊件|焊合件)', text))

    # ── 第1道工序：划线/钳工 ──
    if is_plate or has_holes or has_slots:
        step_idx = str(len(steps) + 1)
        content_parts = [f"{step_idx}按图尺寸划外形尺寸"]
        if has_holes:
            content_parts.append("加工安装孔")
        content_parts.append("位置线")
        if has_deburr_req:
            content_parts.append("去飞边毛刺，锐角倒钝")
        steps.append({
            "seq": next_seq(),
            "name": "钳工",
            "content": "".join(content_parts) + "。",
        })

    # ── 第2道工序：钻孔/钻铣 ──
    if has_holes or has_slots or has_mill:
        step_idx = str(len(steps) + 1)
        content_parts = []
        sub_idx = 0
        if has_holes or has_slots:
            content_parts.append(f"{step_idx}按图划线并")
            if has_holes:
                content_parts.append("加工安装孔")
            if has_slots:
                if has_holes:
                    content_parts.append("及腰形通孔")
                else:
                    content_parts.append("加工腰形通孔")
            if dims_str:
                content_parts.append(f"（{dims_str}）")
            if has_accuracy:
                content_parts.append("，需保证位置度及粗糙度")
            sub_idx = 1
        if has_mill and not has_holes and not has_slots:
            content_parts.append(f"{step_idx}按图铣削加工")
        if has_deburr_req:
            deburr_idx = str(int(step_idx) + sub_idx)
            content_parts.append(f"。{deburr_idx}去飞边毛刺，锐角倒钝")
        # 确保以句号结尾
        full = "".join(content_parts)
        if not full.endswith("。"):
            full += "。"
        steps.append({
            "seq": next_seq(),
            "name": "钻铣",
            "content": full,
        })

    # ── 第3道工序：车（轴类零件） ──
    if has_lathe and (is_shaft or is_block):
        content_parts = [f"{str(len(steps) + 1)}按图车削外圆"]
        if has_thread:
            content_parts.append("、螺纹")
        content_parts.append("，保证尺寸及粗糙度要求")
        if has_deburr_req:
            content_parts.append("，去飞边毛刺")
        steps.append({
            "seq": next_seq(),
            "name": "车",
            "content": "".join(content_parts) + "。",
        })

    # ── 第4道工序：折弯 ──
    if has_bend:
        steps.append({
            "seq": next_seq(),
            "name": "折弯",
            "content": f"{str(len(steps) + 1)}按图折弯成形，保证角度及尺寸。",
        })

    # ── 第5道工序：焊接 ──
    if has_weld:
        steps.append({
            "seq": next_seq(),
            "name": "焊接",
            "content": f"{str(len(steps) + 1)}按图组焊，保证焊接质量及尺寸要求。",
        })

    # ── 第6道工序：热处理 ──
    if has_heat_treatment:
        steps.append({
            "seq": next_seq(),
            "name": "热处理",
            "content": f"{str(len(steps) + 1)}按图进行热处理，满足技术要求。",
        })

    # ── 第7道工序：表面处理 ──
    if has_surface_treatment:
        content_parts = [f"{str(len(steps) + 1)}表面处理"]
        # 从图纸中提取具体的表面处理描述
        surface_desc = re.search(r'(?:镀[^\n，。；]{2,30}|发蓝|发黑|磷化|涂装|喷漆|喷塑|Fe/Zn[^\n，。；]{2,30})', text)
        if surface_desc:
            content_parts.append(f"（{surface_desc.group(0).strip()}）")
        if spec_refs_str:
            content_parts.append(f"，需符合{spec_refs_str}要求")
        steps.append({
            "seq": next_seq(),
            "name": "表面",
            "content": "".join(content_parts) + "。",
        })

    # ── 如果没有提取到任何工序，给默认工序 ──
    if not steps:
        steps.append({
            "seq": "10",
            "name": "钳工",
            "content": f"1按图尺寸划外形尺寸及加工安装孔，去飞边毛刺，锐角倒钝。",
        })
        steps.append({
            "seq": "20",
            "name": "钻铣",
            "content": f"2按图划线并加工安装孔，需保证位置度及粗糙度。3去飞边毛刺，锐角倒钝。",
        })

    # ── 末工序：转出 ──
    steps.append({
        "seq": next_seq(),
        "name": "转出",
        "content": "",
    })

    return steps


# ============================================================
# 判断末工序是转电还是转钳
# ============================================================

def determine_final_step_type(drawing_name: str, drawing_text: str) -> str:
    """
    根据图纸名称和文本判断末工序类型
    返回: "转电" 或 "转钳"
    """
    text = (drawing_name + " " + drawing_text).lower()

    # 电气相关关键词
    electric_keywords = [
        '灯', '灯座', '灯架', '前照灯', '照明', '信号',
        '电器', '电气', '电线', '电缆', '接线', '开关', '按钮',
        '传感器', '探头', '仪表', '显示器', '控制', '电源',
        '电池', '插座', '插头', '端子', '线束', '指示灯',
        '喇叭', '报警', '摄像', '雷达', '天线', '通讯',
    ]

    for kw in electric_keywords:
        if kw in text:
            return "转电"

    return "转钳"


# ============================================================
# Excel 模板操作
# ============================================================

def fill_excel_template(
    template_path: str,
    output_path: str,
    project_info: Dict[str, str],
    drawings: List[Dict[str, str]],
    process_cards: Optional[List[List[Dict[str, str]]]] = None,
) -> str:
    """
    按模板填充工艺Excel文件

    参数:
        template_path: 工艺模板.xls 路径
        output_path: 输出路径
        project_info: 项目信息
            - work_number: 工作号
            - project_name: 项目名称
            - plan_source: 计划来源
            - plan_name: 计划名称
            - author: 编制人员
            - date: 日期
        drawings: 图纸信息列表
        process_cards: 每张图纸的工序列表（和 drawings 一一对应）
    """
    from xlutils.copy import copy as xl_copy
    import xlrd

    # ── 打开模板 ──
    rb = xlrd.open_workbook(template_path, formatting_info=True)
    wb = xl_copy(rb)

    # ── 获取各分表 ──
    sheet_names = rb.sheet_names()
    # 明细
    detail_sheet = None
    detail_sheet_idx = None
    # 工艺
    process_sheet = None
    process_sheet_idx = None
    # 原始明细
    orig_sheet = None
    orig_sheet_idx = None

    for i, name in enumerate(sheet_names):
        if '明细' in name and '原始' not in name:
            detail_sheet = wb.get_sheet(i)
            detail_sheet_idx = i
        elif '工艺' in name or name == '工艺':
            process_sheet = wb.get_sheet(i)
            process_sheet_idx = i
        elif '原始明细' in name:
            orig_sheet = wb.get_sheet(i)
            orig_sheet_idx = i

    # ⚠️ 注意：xlutils 写回 .xls，process 表中文名可能乱码但 content 正常
    # 我们改用 openpyxl 方式操作 .xlsm 输出以确保格式

    # ── 改用 openpyxl 方式 ──
    wb.close()
    return _fill_with_openpyxl(template_path, output_path, project_info, drawings, process_cards)


def _fill_with_openpyxl(
    template_path: str,
    output_path: str,
    project_info: Dict[str, str],
    drawings: List[Dict[str, str]],
    process_cards: Optional[List[List[Dict[str, str]]]] = None,
) -> str:
    """
    使用 openpyxl 填写模板（保留格式的最佳方案）。
    由于 .xls 不被 openpyxl 支持，我们先用 xlrd 读取结构，
    然后基于模板结构用 openpyxl + xlutils 创建输出。

    实际策略：xlutils 写 .xls，数据准确但中文sheet名可能变异。
    但是输出文件打开后不影响。
    """
    import xlrd
    from xlutils.copy import copy as xl_copy

    rb = xlrd.open_workbook(template_path, formatting_info=True)
    wb = xl_copy(rb)

    sheets = rb.sheet_names()

    # 明细表index
    detail_idx = None
    process_idx = None
    orig_idx = None
    for i, n in enumerate(sheets):
        if '明细' in n and '原始' not in n:
            detail_idx = i
        elif '工艺' in n:
            process_idx = i
        elif '原始明细' in n:
            orig_idx = i

    if detail_idx is None or process_idx is None:
        raise ValueError("模板分表识别失败：请确认模板包含'明细'和'工艺'两个分表")

    detail_ws = wb.get_sheet(detail_idx)
    process_ws = wb.get_sheet(process_idx)
    orig_ws = wb.get_sheet(orig_idx) if orig_idx is not None else None

    work_number = project_info.get("work_number", "")
    project_name = project_info.get("project_name", "")
    plan_source = project_info.get("plan_source", "")
    plan_name = project_info.get("plan_name", "")
    plan_date = project_info.get("date", datetime.now().strftime("%Y/%m/%d"))

    # xlutils 写入样式定义
    from xlutils.styles import Styles
    easy_styles = Styles(rb)

    # ═══════════════════════════════════
    # 一、填写明细表
    # ═══════════════════════════════════
    # Row 0 (1-indexed: Row 1): C3=工作号, C4=项目名称+计划来源+计划名称(合并), C6=计划来源, C8=日期
    detail_ws.write(0, 2, work_number)   # C3 工作号 (col 2)
    detail_ws.write(0, 3, f"   {project_name}{plan_source}   {plan_name}")  # C4 合并字段
    detail_ws.write(0, 5, plan_source)   # C6 计划来源
    detail_ws.write(0, 7, plan_date)     # C8 日期

    # 从 Row 2 开始填写BOM数据 (Row 1 是表头)
    bom_start_row = 2
    # 明细表每条数据：材料标记, 图号, 名称, 材料规格, 数量, 单位, 重量, 备注
    for i, dwg in enumerate(drawings):
        r = bom_start_row + i
        dwg_num = dwg.get("drawing_number", "")
        dwg_name = dwg.get("drawing_name", "")
        material = dwg.get("material", "")

        # 组装材料规格
        thickness = dwg.get("thickness", "")
        material_spec = ""
        if thickness:
            material_spec = f"{thickness}"

        # 判断是否焊接件
        is_weld = "焊" in dwg.get("raw_text", "") or "组焊" in dwg.get("raw_text", "")

        detail_ws.write(r, 0, i + 1)  # 序号
        detail_ws.write(r, 1, dwg_num)  # 材料标记 (=图号)
        detail_ws.write(r, 2, dwg_num)  # 图号
        detail_ws.write(r, 3, dwg_name)  # 名称
        if material_spec:
            detail_ws.write(r, 4, f"{material_spec}{material}" if material else material_spec)
        elif material:
            detail_ws.write(r, 4, material)
        # 数量/单位/备注 留给用户手动填
        if is_weld:
            detail_ws.write(r, 8, "焊接-转出")  # 备注

    # ═══════════════════════════════════
    # 二、填写工艺卡片
    # ═══════════════════════════════════
    # 模板中每张工艺卡片占 28 行（从 Row 0 开始）
    # 卡片结构：
    #   Row 0: 工艺路线卡片 | 产品名称 | 名称 | 图号 | 文件编号
    #   Row 1: 项目名称
    #   Row 2: 材料牌号/名称/规格 | 产品等级 | 每毛胚可制件数 | 数量 | 净重 | 表面积 | 序号 | 工作号
    #   Row 3: [材料值] | [数量] | [序号] | [工作号]
    #   Row 4: 工序顺序 | 工序名称 | 工序内容 | 制造单位 | 首检 | 批检
    #   Row 5~25: 工序内容（21行）
    #   Row 26~27: 编制/校对等 + 页脚

    CARDS_PER_SHEET = 28  # 每张卡片占28行

    for card_idx, dwg in enumerate(drawings):
        base_row = card_idx * CARDS_PER_SHEET

        dwg_num = dwg.get("drawing_number", "")
        dwg_name = dwg.get("drawing_name", "")
        material = dwg.get("material", "")
        thickness = dwg.get("thickness", "")

        # 材质规格组合
        material_full = ""
        if thickness:
            material_full = f"{thickness}{material}" if material else f"{thickness}板"
        elif material:
            material_full = material

        # Row 1 (产品名称/项目名称): C5=大觉山齿轨车
        # 实际上Row 1: C10=项目名称, C13=图纸名称, C16=图号
        process_ws.write(base_row + 1, 9, project_name)   # C10 (col 9)
        process_ws.write(base_row + 1, 12, dwg_name)      # C13
        process_ws.write(base_row + 1, 15, dwg_num)       # C16

        # Row 3: 材料=C1, 数量=C12, 序号=C18, 工作号=C21
        if material_full:
            process_ws.write(base_row + 3, 0, material_full)   # C1
        # 数量留用户填
        process_ws.write(base_row + 3, 17, card_idx + 1)       # C18 序号
        process_ws.write(base_row + 3, 20, work_number)         # C21 工作号

        # 填写工序内容 (Row 5~25, 共21行)
        if process_cards and card_idx < len(process_cards):
            steps = process_cards[card_idx]
            step_row_offset = 0
            for step in steps:
                r = base_row + 5 + step_row_offset
                process_ws.write(r, 0, step.get("seq", ""))      # C1 顺序
                process_ws.write(r, 2, step.get("name", ""))     # C3 工序名称
                process_ws.write(r, 4, step.get("content", ""))  # C5 工序内容
                step_row_offset += 1

    # ═══════════════════════════════════
    # 三、填写原始明细表
    # ═══════════════════════════════════
    if orig_ws:
        for i, dwg in enumerate(drawings):
            r = 1 + i  # Row 0 是表头
            orig_ws.write(r, 0, i + 1)  # 序号
            orig_ws.write(r, 1, dwg.get("drawing_number", ""))
            orig_ws.write(r, 2, dwg.get("drawing_name", ""))
            orig_ws.write(r, 4, dwg.get("material", ""))

    # ── 保存 ──
    wb.save(output_path)
    return output_path


# ============================================================
# 主流程：从多份PDF图纸生成完整工艺文件
# ============================================================

def generate_process_file(
    template_path: str,
    output_dir: str,
    project_info: Dict[str, str],
    pdf_files: List[Tuple[str, bytes]],
) -> Tuple[str, List[Dict]]:
    """
    主入口函数

    参数:
        template_path: 工艺模板.xls 路径
        output_dir: 输出目录
        project_info: 项目信息（工作号、项目名称等）
        pdf_files: [(文件名, PDF字节流), ...]

    返回:
        (输出文件路径, 图纸信息列表)
    """
    # 1. 提取每张PDF图纸信息
    drawings = []
    process_cards = []

    for fname, fbytes in pdf_files:
        text = extract_pdf_text(fbytes)
        if not text:
            raise ValueError(f"无法从文件 {fname} 中提取文本信息，请确认PDF包含文字层（非扫描件）")

        info = extract_drawing_info(text)
        if not info.get("drawing_number"):
            info["drawing_number"] = os.path.splitext(fname)[0][:20]

        # 分析工序
        steps = analyze_process_steps(text, info.get("drawing_name", ""))

        # 末工序类型判断
        final_type = determine_final_step_type(
            info.get("drawing_name", ""), text
        )
        # 覆盖末工序
        if steps:
            steps[-1]["name"] = final_type

        drawings.append(info)
        process_cards.append(steps)
        print(f"  ✓ {fname}: 图号={info['drawing_number']}, 名称={info['drawing_name']}, "
              f"材质={info.get('material', '?')}, 工序={len(steps)}道")

    # 2. 生成输出文件名
    wn = project_info.get("work_number", "")
    pn = project_info.get("project_name", "")
    ps = project_info.get("plan_source", "")
    pn2 = project_info.get("plan_name", "")
    author = project_info.get("author", "")
    date_str = project_info.get("date", datetime.now().strftime("%Y.%m.%d"))
    out_name = f"{wn} {pn} {ps} {pn2} {author} {date_str}.xls"
    out_path = os.path.join(output_dir, out_name)

    # 3. 填写模板
    fill_excel_template(template_path, out_path, project_info, drawings, process_cards)

    return out_path, drawings
