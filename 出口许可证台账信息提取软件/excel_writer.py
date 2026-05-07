"""
Excel输出模块 - 根据模板格式生成出口许可证台账
"""

import os
import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter


# Sheet 2: 出口许可证台账 的列定义
SHEET2_COLUMNS = [
    '出口许可证号', '整车', '发票号', '合同号', '客户',
    '报关口岸', '目的国', '车型', '备件质检报告编号（若没有填无）',
    'hscode', '申请数量', '剩余数量', '运输方式', '币种', '单价',
    '提供资料时间', '要求下证时间', '申请时间', '申请表号', '下证时间',
    '跟单员', '录入人', '申请人',
]

# Sheet 2 列宽
SHEET2_COL_WIDTHS = {
    '出口许可证号': 18, '整车': 8, '发票号': 20, '合同号': 18, '客户': 30,
    '报关口岸': 12, '目的国': 12, '车型': 30, '备件质检报告编号（若没有填无）': 20,
    'hscode': 16, '申请数量': 10, '剩余数量': 10, '运输方式': 12, '币种': 8, '单价': 12,
    '提供资料时间': 14, '要求下证时间': 14, '申请时间': 14, '申请表号': 16, '下证时间': 14,
    '跟单员': 10, '录入人': 10, '申请人': 10,
}

# Sheet 1: 25年出口许可证台账 的列定义
SHEET1_COLUMNS = [
    '序号', '出口许可证编号', '发票号', '合同号', '客户',
    '报关口岸', '目的国', '车型', 'hscode', '申请数量',
    '剩余数量', '提供资料时间', '申请时间', '下证时间',
    '单证有效期', '跟单员要求下证时间', '跟单员',
]

# 表头样式
HEADER_FONT = Font(name='微软雅黑', size=10, bold=True)
HEADER_FILL = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
HEADER_ALIGNMENT = Alignment(horizontal='center', vertical='center', wrap_text=True)
DATA_FONT = Font(name='微软雅黑', size=9)
DATA_ALIGNMENT = Alignment(horizontal='center', vertical='center', wrap_text=True)
THIN_BORDER = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin'),
)


def create_output_excel(data_rows, output_path):
    """
    创建输出Excel文件，包含两个工作表（与模板一致）

    Args:
        data_rows: list of dicts, 每行数据（从 extractor 获取）
        output_path: 输出文件路径
    """
    wb = Workbook()

    # ========== Sheet 1: 25年出口许可证台账 ==========
    ws1 = wb.active
    ws1.title = '25年出口许可证台账'
    ws1.sheet_properties.tabColor = '4472C4'

    # 写入表头
    for col_idx, col_name in enumerate(SHEET1_COLUMNS, 1):
        cell = ws1.cell(row=1, column=col_idx, value=col_name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = HEADER_ALIGNMENT
        cell.border = THIN_BORDER

    # 写入数据
    for row_idx, row_data in enumerate(data_rows, 2):
        # 序号
        cell = ws1.cell(row=row_idx, column=1, value=row_idx - 1)
        cell.font = DATA_FONT
        cell.alignment = DATA_ALIGNMENT
        cell.border = THIN_BORDER

        # 其他列
        col_map = {
            '出口许可证编号': 2, '发票号': 3, '合同号': 4, '客户': 5,
            '报关口岸': 6, '目的国': 7, '车型': 8, 'hscode': 9,
            '申请数量': 10, '剩余数量': 11, '提供资料时间': 12,
            '申请时间': 13, '下证时间': 14, '单证有效期': 15,
            '跟单员要求下证时间': 16, '跟单员': 17,
        }
        for key, col_idx in col_map.items():
            val = row_data.get(key, '')
            cell = ws1.cell(row=row_idx, column=col_idx, value=val if val else None)
            cell.font = DATA_FONT
            cell.alignment = DATA_ALIGNMENT
            cell.border = THIN_BORDER

    # 设置列宽
    col_widths_1 = {1: 6, 2: 18, 3: 20, 4: 18, 5: 30, 6: 12, 7: 12,
                    8: 30, 9: 16, 10: 10, 11: 10, 12: 14, 13: 14,
                    14: 14, 15: 14, 16: 16, 17: 10}
    for col, width in col_widths_1.items():
        ws1.column_dimensions[get_column_letter(col)].width = width

    # ========== Sheet 2: 出口许可证台账 ==========
    ws2 = wb.create_sheet('出口许可证台账')
    ws2.sheet_properties.tabColor = '70AD47'

    # 写入表头
    for col_idx, col_name in enumerate(SHEET2_COLUMNS, 1):
        cell = ws2.cell(row=1, column=col_idx, value=col_name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = HEADER_ALIGNMENT
        cell.border = THIN_BORDER

    # 写入数据
    for row_idx, row_data in enumerate(data_rows, 2):
        col_map = {
            '出口许可证号': 1, '整车': 2, '发票号': 3, '合同号': 4, '客户': 5,
            '报关口岸': 6, '目的国': 7, '车型': 8, '备件质检报告编号': 9,
            'hscode': 10, '申请数量': 11, '剩余数量': 12, '运输方式': 13,
            '币种': 14, '单价': 15, '提供资料时间': 16, '要求下证时间': 17,
            '申请时间': 18, '申请表号': 19, '下证时间': 20, '跟单员': 21,
            '录入人': 22, '申请人': 23,
        }
        for key, col_idx in col_map.items():
            val = row_data.get(key, '')
            cell = ws2.cell(row=row_idx, column=col_idx, value=val if val else None)
            cell.font = DATA_FONT
            cell.alignment = DATA_ALIGNMENT
            cell.border = THIN_BORDER

    # 设置列宽
    for col_name, width in SHEET2_COL_WIDTHS.items():
        col_idx = SHEET2_COLUMNS.index(col_name) + 1
        ws2.column_dimensions[get_column_letter(col_idx)].width = width

    # 保存
    wb.save(output_path)
    return output_path


def append_to_template(template_path, data_rows, output_path):
    """
    在模板基础上追加数据（保留模板已有数据）

    Args:
        template_path: 模板Excel路径
        data_rows: 要追加的数据行
        output_path: 输出文件路径
    """
    wb = load_workbook(template_path)

    # 找到 Sheet 2
    if '出口许可证台账' in wb.sheetnames:
        ws2 = wb['出口许可证台账']
    else:
        raise ValueError("模板中未找到'出口许可证台账'工作表")

    # 找到最后一行
    max_row = ws2.max_row

    # 写入数据
    for row_idx, row_data in enumerate(data_rows, max_row + 1):
        col_map = {
            '出口许可证号': 1, '整车': 2, '发票号': 3, '合同号': 4, '客户': 5,
            '报关口岸': 6, '目的国': 7, '车型': 8, '备件质检报告编号': 9,
            'hscode': 10, '申请数量': 11, '剩余数量': 12, '运输方式': 13,
            '币种': 14, '单价': 15, '提供资料时间': 16, '要求下证时间': 17,
            '申请时间': 18, '申请表号': 19, '下证时间': 20, '跟单员': 21,
            '录入人': 22, '申请人': 23,
        }
        for key, col_idx in col_map.items():
            val = row_data.get(key, '')
            cell = ws2.cell(row=row_idx, column=col_idx, value=val if val else None)
            cell.font = DATA_FONT
            cell.alignment = DATA_ALIGNMENT

    # 同样处理 Sheet 1
    if '25年出口许可证台账' in wb.sheetnames:
        ws1 = wb['25年出口许可证台账']
        max_row_1 = ws1.max_row

        for row_idx, row_data in enumerate(data_rows, max_row_1 + 1):
            cell = ws1.cell(row=row_idx, column=1, value=row_idx - 1)
            cell.font = DATA_FONT
            cell.alignment = DATA_ALIGNMENT

            col_map = {
                '出口许可证编号': 2, '发票号': 3, '合同号': 4, '客户': 5,
                '报关口岸': 6, '目的国': 7, '车型': 8, 'hscode': 9,
                '申请数量': 10, '剩余数量': 11, '提供资料时间': 12,
                '申请时间': 13, '下证时间': 14, '单证有效期': 15,
                '跟单员要求下证时间': 16, '跟单员': 17,
            }
            for key, col_idx in col_map.items():
                val = row_data.get(key, '')
                cell = ws1.cell(row=row_idx, column=col_idx, value=val if val else None)
                cell.font = DATA_FONT
                cell.alignment = DATA_ALIGNMENT

    wb.save(output_path)
    return output_path
