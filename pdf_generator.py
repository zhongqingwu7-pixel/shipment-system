"""
PDF发货单生成模块
使用ReportLab生成符合A4打印标准的发货单PDF
"""

import os
from datetime import datetime
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import mm, cm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer,
    Image, PageBreak, KeepTogether
)
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT

OUTPUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'uploads')

FONT_NAME = 'SimSun'
FONT_PATH = None

for font_path_candidate in [
    '/System/Library/Fonts/STHeiti Light.ttc',
    '/System/Library/Fonts/PingFang.ttc',
    '/System/Library/Fonts/STSongti.ttc',
    '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
    '/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc',
    'C:/Windows/Fonts/simsun.ttc',
    'C:/Windows/Fonts/msyh.ttc',
]:
    if os.path.exists(font_path_candidate):
        FONT_PATH = font_path_candidate
        if font_path_candidate.endswith('.ttc'):
            try:
                pdfmetrics.registerFont(TTFont(FONT_NAME, font_path_candidate, subfontIndex=0))
            except Exception:
                try:
                    pdfmetrics.registerFont(TTFont(FONT_NAME, font_path_candidate, subfontIndex=1))
                except Exception:
                    FONT_NAME = 'Helvetica'
                    FONT_PATH = None
        else:
            try:
                pdfmetrics.registerFont(TTFont(FONT_NAME, font_path_candidate))
            except Exception:
                FONT_NAME = 'Helvetica'
                FONT_PATH = None
        break
else:
    FONT_NAME = 'Helvetica'

FONT_BOLD = FONT_NAME


def generate_order_pdf(order_data, items_data, supplier_data, customer_data):
    """
    生成发货单PDF
    参数:
        order_data: dict - 订单主信息
        items_data: list[dict] - 货品明细列表
        supplier_data: dict - 发货方(供应商)信息
        customer_data: dict - 收货方(客户)信息
    返回: PDF文件路径
    """
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    order_no = order_data.get('order_no', 'unknown')
    pdf_path = os.path.join(OUTPUT_DIR, f'{order_no}.pdf')

    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=A4,
        topMargin=15*mm,
        bottomMargin=15*mm,
        leftMargin=20*mm,
        rightMargin=20*mm,
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'TitleCN', parent=styles['Title'],
        fontName=FONT_NAME, fontSize=22,
        spaceAfter=6*mm, alignment=TA_CENTER,
    )
    subtitle_style = ParagraphStyle(
        'SubtitleCN', parent=styles['Normal'],
        fontName=FONT_NAME, fontSize=10,
        alignment=TA_CENTER, spaceAfter=4*mm,
    )
    normal_style = ParagraphStyle(
        'NormalCN', parent=styles['Normal'],
        fontName=FONT_NAME, fontSize=10,
        leading=18,
    )
    small_style = ParagraphStyle(
        'SmallCN', parent=styles['Normal'],
        fontName=FONT_NAME, fontSize=9,
        leading=16,
    )
    header_style = ParagraphStyle(
        'HeaderCN', parent=styles['Normal'],
        fontName=FONT_NAME, fontSize=10,
        leading=18,
    )

    elements = []

    elements.append(Paragraph('发 货 单', title_style))
    elements.append(Paragraph(
        f'发货单号: {order_no} &nbsp;&nbsp; 开单日期: {order_data.get("order_date", "")} &nbsp;&nbsp; 制单人: {order_data.get("creator", "")}',
        subtitle_style
    ))
    elements.append(Spacer(1, 2*mm))

    company_info = [
        [Paragraph(f'<b>发货方(供应商):</b>', header_style),
         Paragraph(f'<b>收货方(客户):</b>', header_style)],
        [Paragraph(f'{supplier_data.get("name", "")}', normal_style),
         Paragraph(f'{customer_data.get("name", "")}', normal_style)],
        [Paragraph(f'地址: {supplier_data.get("address", "")}', small_style),
         Paragraph(f'地址: {customer_data.get("address", "")}', small_style)],
        [Paragraph(f'联系人: {supplier_data.get("contact", "")} &nbsp; 电话: {supplier_data.get("phone", "")}', small_style),
         Paragraph(f'联系人: {customer_data.get("contact", "")} &nbsp; 电话: {customer_data.get("phone", "")}', small_style)],
    ]

    if supplier_data.get('tax_id') or customer_data.get('tax_id'):
        tax_row = [
            Paragraph(f'税号: {supplier_data.get("tax_id", "")}', small_style),
            Paragraph(f'税号: {customer_data.get("tax_id", "")}', small_style),
        ]
        company_info.append(tax_row)

    company_table = Table(company_info, colWidths=[doc.width/2.0]*2)
    company_table.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('LEFTPADDING', (0, 0), (-1, -1), 4),
        ('RIGHTPADDING', (0, 0), (-1, -1), 4),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
        ('BOX', (0, 0), (-1, -1), 0.5, colors.black),
        ('INNERGRID', (0, 0), (-1, -1), 0.25, colors.grey),
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#E8E8E8')),
    ]))
    elements.append(company_table)
    elements.append(Spacer(1, 4*mm))

    header_row = ['序号', '产品编码', '产品名称', '规格', '单位', '发货数量', '单价', '小计']
    col_widths = [12*mm, 28*mm, 50*mm, 28*mm, 14*mm, 24*mm, 22*mm, 28*mm]

    table_data = [header_row]

    total_quantity = 0
    total_amount = 0

    for idx, item in enumerate(items_data, 1):
        qty = float(item.get('quantity', 0))
        price = float(item.get('unit_price', 0))
        subtotal = round(qty * price, 2)
        total_quantity += qty
        total_amount += subtotal
        table_data.append([
            str(idx),
            item.get('product_code', ''),
            item.get('product_name', ''),
            item.get('product_spec', ''),
            item.get('product_unit', ''),
            f'{qty:.2f}',
            f'¥{price:.2f}',
            f'¥{subtotal:.2f}',
        ])

    empty_rows = max(0, 5 - len(items_data))
    for _ in range(empty_rows):
        table_data.append(['', '', '', '', '', '', '', ''])

    total_row = [
        '', '', '', '', '',
        f'合计: {total_quantity:.2f}',
        '',
        f'¥{total_amount:.2f}'
    ]
    table_data.append(total_row)

    detail_table = Table(table_data, colWidths=col_widths, repeatRows=1)
    detail_table.setStyle(TableStyle([
        ('FONTNAME', (0, 0), (-1, -1), FONT_NAME),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#E8E8E8')),
        ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#FFF2CC')),
        ('TOPPADDING', (0, 0), (-1, -1), 4),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
        ('SPAN', (0, -1), (4, -1)),
    ]))
    elements.append(detail_table)
    elements.append(Spacer(1, 4*mm))

    if order_data.get('tracking_no') or order_data.get('remark'):
        extra_info = []
        if order_data.get('tracking_no'):
            extra_info.append(f'物流单号: {order_data["tracking_no"]}')
        if order_data.get('remark'):
            extra_info.append(f'备注: {order_data["remark"]}')
        extra_text = ' &nbsp;&nbsp; '.join(extra_info)
        elements.append(Paragraph(extra_text, small_style))
        elements.append(Spacer(1, 4*mm))

    bottom_info = [
        [Paragraph('发货单位(盖章):', normal_style),
         Paragraph('收货单位(盖章):', normal_style)],
        [Paragraph('经办人签字:', normal_style),
         Paragraph('经办人签字:', normal_style)],
        [Paragraph(f'日期: {order_data.get("order_date", "")}', normal_style),
         Paragraph(f'日期: {order_data.get("order_date", "")}', normal_style)],
    ]
    bottom_table = Table(bottom_info, colWidths=[doc.width/2.0]*2)
    bottom_table.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('LEFTPADDING', (0, 0), (-1, -1), 4),
        ('TOPPADDING', (0, 0), (-1, -1), 8),
        ('LINEABOVE', (0, -1), (-1, -1), 0.5, colors.grey),
    ]))
    elements.append(bottom_table)

    doc.build(elements)
    return pdf_path
