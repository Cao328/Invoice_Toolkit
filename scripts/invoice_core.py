# -*- coding: utf-8 -*-
"""
发票信息提取与 Excel 生成核心模块
支持：增值税电子普通发票、全电发票（数电票）、通行费电子发票
提取字段：发票代码、发票号码、开票日期、税率、价税合计、费用分类
"""
import re
import os
import io
import tempfile

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill


def extract_info(pdf_path):
    """
    从 PDF 发票中提取：发票代码、发票号码、开票日期、税率、价税合计、原始文本
    返回 dict: {inv_code, inv_no, date, tax_rate, amount, text}
    """
    text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            t = page.extract_text()
            if t:
                text += t + "\n"

    # 发票代码：匹配 "发票代码:" 后的数字串（传统发票有，全电发票无）
    inv_code = None
    m = re.search(r'发票代码[：:]\s*(\d+)', text)
    if m:
        inv_code = m.group(1)

    # 发票号码：匹配 "发票号码:" 后的数字串（不限位数，支持 20 位全电票和 8 位通行费）
    inv_no = None
    m = re.search(r'发票号码[：:]\s*(\d+)', text)
    if m:
        inv_no = m.group(1)
    else:
        m = re.search(r'\b(\d{20})\b', text)
        if m:
            inv_no = m.group(1)

    # 开票日期：支持 "2025年11月26日" / "2025-08-07" / "2025/08/07"
    date_raw = None
    m = re.search(r'开票日期[：:]\s*(\d{4})[年\-/](\d{1,2})[月\-/](\d{1,2})日?', text)
    if m:
        date_raw = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"

    # 税率：优先取百分号税率；若文本含"不征税"则标注
    tax_rate = None
    if '不征税' in text:
        tax_rate = '不征税'
    else:
        m = re.search(r'(\d+(?:\.\d+)?)%', text)
        if m:
            tax_rate = m.group(1) + '%'

    # 价税合计金额：优先匹配 "价税合计...¥xxx" 再退回通用 ¥xxx
    amount = None
    m = re.search(r'价税合计[^¥￥]*[¥￥]\s*(\d+\.?\d{0,2})', text)
    if m:
        amount = float(m.group(1))
    else:
        m = re.search(r'[¥￥]\s*(\d+\.?\d{0,2})', text)
        if m:
            amount = float(m.group(1))

    return {
        "inv_code": inv_code,
        "inv_no": inv_no,
        "date": date_raw,
        "tax_rate": tax_rate,
        "amount": amount,
        "text": text,
    }


def classify(fname, text, amount):
    """
    根据文件名和发票文本关键词进行费用分类，按优先级匹配。
    通行费优先于租赁费（通行费 PDF 项目名含"经营租赁"前缀但实际属于交通费）。
    餐费金额 > 500 元自动归为招待费。
    """
    cats = [
        ("交通费", ["通行费", "火车", "飞机", "机票", "航班", "出租", "打车",
                     "滴滴", "滴滴出行", "客运", "客运服务", "运输服务",
                     "汽油", "燃油", "油品", "车用乙醇汽油"]),
        ("餐费", ["餐饮", "餐费", "餐服务", "就餐", "饭店", "餐厅"]),
        ("住宿费", ["住宿", "酒店客房", "房费", "住宿费"]),
        ("办公费", ["办公", "纸张", "文具", "电脑", "耗材", "办公用品"]),
        ("文印费", ["打印", "复印", "文印", "装订", "印刷", "印刷费"]),
        ("邮费", ["快递", "邮寄", "邮费", "邮政", "ems"]),
        ("培训费", ["培训", "培训费", "课程", "学习"]),
        ("设计费", ["设计费", "设计服务"]),
        ("咨询费", ["咨询", "咨询费", "顾问"]),
        ("技术服务费", ["技术服务", "技术开发", "技术咨询"]),
        ("工程费", ["工程", "工程款", "施工"]),
        ("设备费", ["设备", "设备购置", "仪器"]),
        ("材料费", ["材料", "材料费", "原料"]),
        ("软件费", ["软件", "软件费", "软件购买"]),
        ("办公家具", ["家具", "办公家具", "桌椅"]),
        ("图书", ["图书", "书籍", "书刊"]),
        ("福利费", ["福利", "福利费", "员工福利"]),
        ("保险费", ["保险", "保险费", "保费"]),
        ("会费", ["会费", "会员费", "协会"]),
        ("租车费", ["租车", "租车费", "车辆租赁"]),
        ("维修费", ["维修", "维修费", "修理"]),
        ("租赁费", ["租赁", "租金", "场地租赁"]),
        ("通讯费", ["通讯", "话费", "通讯费", "电话费"]),
        ("物业费", ["物业", "物业费", "物业管理"]),
    ]
    for cat, kws in cats:
        for kw in kws:
            if kw in text or kw in fname:
                if cat == "餐费" and amount is not None and amount > 500:
                    return "招待费"
                return cat
    return "其他"


def process_pdf(pdf_path):
    """
    处理单个 PDF 文件，返回一行数据 dict。
    """
    fname = os.path.basename(pdf_path)
    info = extract_info(pdf_path)
    cat = classify(fname, info["text"], info["amount"])
    return {
        "file": fname,
        "inv_code": info["inv_code"] or "无",
        "inv_no": info["inv_no"] or "未识别",
        "date": info["date"] or "未识别",
        "tax_rate": info["tax_rate"] or "未识别",
        "amount": round(info["amount"], 2) if info["amount"] is not None else 0,
        "cat": cat,
    }


def process_pdfs(pdf_paths):
    """
    批量处理 PDF 列表，返回 rows 列表。
    """
    rows = []
    for p in pdf_paths:
        try:
            rows.append(process_pdf(p))
        except Exception as e:
            fname = os.path.basename(p)
            rows.append({
                "file": fname, "inv_code": "无", "inv_no": "读取失败",
                "date": "未识别", "tax_rate": "未识别", "amount": 0, "cat": "其他",
            })
    return rows


def generate_excel(rows, output_path=None):
    """
    根据提取的 rows 数据生成带样式的 Excel 统计表。
    若 output_path 为 None，则写入临时文件并返回路径。
    返回 (output_path, total_amount)
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "发票统计表"
    headers = ["序号", "文件名", "发票代码", "发票号码", "开票日期", "税率", "费用名称", "价税合计(元)"]
    ws.append(headers)

    thin = Side(border_style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    total = 0.0
    for i, r in enumerate(rows, 1):
        ws.append([i, r["file"], r["inv_code"], r["inv_no"], r["date"],
                    r["tax_rate"], r["cat"], round(r["amount"], 2)])
        total += r["amount"]
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=i + 1, column=col_idx)
            cell.border = border
            if col_idx in (1, 3, 4, 5, 6, 8):
                cell.alignment = Alignment(horizontal="center")
            if col_idx == 8:
                cell.number_format = '#,##0.00'

    summary_row = len(rows) + 2
    ws.append(["合计", "", "", "", "", "", "", round(total, 2)])
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=summary_row, column=col_idx)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        cell.border = border
        cell.alignment = Alignment(horizontal="center")
    ws.cell(row=summary_row, column=8).number_format = '#,##0.00'

    widths = {"A": 8, "B": 30, "C": 16, "D": 24, "E": 14, "F": 10, "G": 16, "H": 16}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    if output_path is None:
        fd, output_path = tempfile.mkstemp(suffix=".xlsx", prefix="invoice_summary_")
        os.close(fd)
    wb.save(output_path)
    return output_path, round(total, 2)
