"""
数据提取模块 - 从订舱委托书(xlsx)和合同(pdf)中提取信息
"""

import os
import re
import sys
import tempfile
from openpyxl import load_workbook


def extract_from_booking_xlsx(xlsx_path):
    """
    从订舱委托书 xlsx 文件中提取结构化数据

    订舱委托书格式 (openpyxl cell positions):
    Row 3 (A3-N3): A3=委托日期, B3=日期, F3=预计船期, G3=日期, K3=发票号, L3=发票号值
    Row 4: F4=合同号, G4=合同号值, K4=运输方式, L4=运输方式值
    Row 5: F5=收汇方式, G5=值
    Row 6: F6=启运港/目的港, G6=值, K6=可否转船/分批, L6=值
    Row 7: F7=提单类型, G7=值, K7=运费支付, L7=值
    Row 8: F8=价格条款, G8=值
    Row 9: A9=发货人, B9=发货人详细信息
    Row 14: 货物表头
    Row 15+: 货物明细
    Row 17: D17=报关口岸, F17=总数量
    """
    wb = load_workbook(xlsx_path, data_only=True)
    ws = wb.active

    # Read all cell values into a dict keyed by (row, col)
    cells = {}
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            if cell.value is not None:
                cells[(cell.row, cell.column)] = str(cell.value).strip()

    data = {
        '发票号': '',
        '合同号': '',
        '委托日期': '',
        '预计船期': '',
        '运输方式': '',
        '收汇方式': '',
        '启运港目的港': '',
        '可否转船分批': '',
        '提单类型': '',
        '运费支付': '',
        '价格条款': '',
        '发货人': '',
        '收货人': '',
        '通知方': '',
        '唛头': '',
        '报关口岸': '',
        '总数量': '',
        '货物明细': [],  # list of dicts with 车型, 品名, hscode, 数量
    }

    # Extract field values based on known labels
    # 委托日期 (Row 3): label at A3, value at B3
    data['委托日期'] = cells.get((3, 2), '')

    # 发票号 (Row 3): label at K3, value at L3
    data['发票号'] = cells.get((3, 12), '')

    # 合同号 (Row 4): label at F4, value at G4
    data['合同号'] = cells.get((4, 7), '')

    # 运输方式 (Row 4): label at K4, value at L4
    data['运输方式'] = cells.get((4, 12), '')

    # 预计船期 (Row 3): label at F3, value at G3
    data['预计船期'] = cells.get((3, 7), '')

    # 收汇方式 (Row 5)
    data['收汇方式'] = cells.get((5, 7), '')

    # 启运港/目的港 (Row 6)
    data['启运港目的港'] = cells.get((6, 7), '')

    # 可否转船/分批 (Row 6)
    data['可否转船分批'] = cells.get((6, 12), '')

    # 提单类型 (Row 7)
    data['提单类型'] = cells.get((7, 7), '')

    # 运费支付 (Row 7)
    data['运费支付'] = cells.get((7, 12), '')

    # 价格条款 (Row 8)
    data['价格条款'] = cells.get((8, 7), '')

    # 发货人 (Row 9)
    shipper_label = cells.get((9, 1), '')
    shipper_value = cells.get((9, 2), '')
    data['发货人'] = f"{shipper_label} {shipper_value}".strip()

    # 收货人 (Row 10)
    consignee_label = cells.get((10, 1), '')
    consignee_value = cells.get((10, 2), '')
    data['收货人'] = f"{consignee_label} {consignee_value}".strip()

    # 通知方 (Row 11)
    notify_label = cells.get((11, 1), '')
    notify_value = cells.get((11, 2), '')
    data['通知方'] = f"{notify_label} {notify_value}".strip()

    # 唛头 (Row 12)
    data['唛头'] = cells.get((12, 2), '')

    # 报关口岸 (Row 17/row 16 in 1-indexed): D17
    customs = cells.get((17, 4), '')
    # Remove "报关口岸：" prefix if present
    customs = re.sub(r'报关口岸[：:]', '', customs).strip()
    data['报关口岸'] = customs

    # 总数量 (Row 17): F17
    data['总数量'] = cells.get((17, 6), '')

    # 货物明细 (Row 15 onwards, after header row 14)
    # Data rows start at row 15, with columns: B=公告型号, C=中文品名, D=HS CODE, F=数量
    found_total = False
    for r in range(15, ws.max_row + 1):
        # Check if this row has TOTAL or is past the goods section
        cell_a = str(cells.get((r, 1), '') or '')
        model = str(cells.get((r, 2), '') or '')

        # Once we hit TOTAL, stop completely
        if 'TOTAL' in cell_a.upper():
            break

        # Skip empty model rows
        if not model:
            continue

        # Disassembly section indicators
        if '拆装' in cell_a or model.startswith('拆') or '公告型号' == cell_a:
            break
        if '报关口岸' in cell_a or '唛头' in cell_a or '特殊要求' in cell_a:
            break

        hs_code = str(cells.get((r, 4), '') or '')
        qty = str(cells.get((r, 6), '') or '')
        name_cn = str(cells.get((r, 3), '') or '')

        if model:
            data['货物明细'].append({
                '车型': model,
                '品名': name_cn,
                'hscode': hs_code,
                '数量': qty,
            })

    wb.close()
    return data


def extract_customer_from_shipper(shipper_text):
    """从发货人信息中提取客户名称"""
    if 'FAW TRUCKS INTERNATIONAL' in shipper_text.upper():
        return '一汽解放集团国际汽车有限公司'
    # 默认返回
    return shipper_text


def extract_destination_country(port_str):
    """
    从 启运港/目的港 中提取目的国
    例如: "天津/瓜亚基尔（厄瓜多尔）" -> "厄瓜多尔"
          "青岛/肯尼亚" -> "肯尼亚"
          "天津/MANTA（厄瓜多尔）" -> "厄瓜多尔"
    """
    if not port_str:
        return ''

    # Try to extract country from （）after port
    m = re.search(r'[（(]([^）)]+)[）)]', port_str)
    if m:
        return m.group(1)

    # Otherwise take the part after /
    parts = port_str.split('/')
    if len(parts) >= 2:
        dest = parts[-1].strip()
        return dest

    return port_str


def extract_price_from_contract_text(text_lines):
    """
    从合同OCR文本中提取价格信息
    查找 "Unit Price" 附近的行，提取币种和单价
    """
    currency = ''
    unit_price = ''

    # Helper: extract reasonable price numbers from text
    def find_price_numbers(text):
        """Find numbers that could be unit prices (100-999999), excluding model numbers"""
        results = []
        # Match standalone numbers using word boundary (excludes "202" from "2025FAWT0350")
        nums = re.findall(r'\b(\d+(?:,\d{3})*(?:\.\d+)?)\b', text)
        for n in nums:
            try:
                v = float(n.replace(',', ''))
                if 100 < v < 999999:
                    results.append((n, v))
            except ValueError:
                continue
        return results

    for i, line in enumerate(text_lines):
        line_stripped = line.strip()
        line_upper = line_stripped.upper()

        # Detect the price table header
        if 'UNIT PRICE' in line_upper or 'Unit Price' in line:
            # Check if currency is in this line
            for c in ['USD', 'CNY', 'RMB', 'EUR']:
                if c in line_upper:
                    currency = c
                    break
            if not currency:
                currency = 'USD'

            # Look at surrounding lines for price value
            for j in range(i, min(i + 8, len(text_lines))):
                prices = find_price_numbers(text_lines[j])
                if prices:
                    unit_price = prices[0][0]
                    break
            break

    # Fallback: check lines near "FOB" or price terms
    if not unit_price:
        for i, line in enumerate(text_lines):
            if 'FOB' in line.upper() or 'PRICE' in line.upper():
                for j in range(max(0, i - 2), min(len(text_lines), i + 5)):
                    prices = find_price_numbers(text_lines[j])
                    if prices:
                        unit_price = prices[0][0]
                        if not currency:
                            currency = 'USD'
                        break
                if unit_price:
                    break

    # If still no currency found, default to USD if we found price
    if unit_price and not currency:
        currency = 'USD'

    return currency, unit_price


def ocr_pdf_with_windows(pdf_path, progress_callback=None):
    """
    使用 Windows.Media.Ocr 对PDF进行OCR
    返回所有页面的文本行列表
    """
    import asyncio
    import fitz
    import winrt.windows.media.ocr as ocr
    import winrt.windows.graphics.imaging as imaging
    import winrt.windows.storage as storage
    import winrt.windows.globalization as globalization

    async def _ocr_page(img_bytes):
        """OCR单页图片"""
        tmp = tempfile.NamedTemporaryFile(suffix='.png', delete=False)
        tmp.write(img_bytes)
        tmp.close()
        try:
            file = await storage.StorageFile.get_file_from_path_async(tmp.name)
            stream = await file.open_read_async()
            decoder = await imaging.BitmapDecoder.create_async(stream)
            software_bitmap = await decoder.get_software_bitmap_async(
                imaging.BitmapPixelFormat.BGRA8,
                imaging.BitmapAlphaMode.PREMULTIPLIED
            )
            lang = globalization.Language("zh-CN")
            engine = ocr.OcrEngine.try_create_from_language(lang)
            result = await engine.recognize_async(software_bitmap)
            lines = [line.text for line in result.lines] if result and result.lines else []
            return lines
        finally:
            try:
                os.unlink(tmp.name)
            except:
                pass

    async def _main():
        doc = fitz.open(pdf_path)
        all_lines = []
        total = doc.page_count

        for i in range(total):
            if progress_callback:
                progress_callback(f"正在OCR合同第 {i+1}/{total} 页...")
            page = doc[i]
            pix = page.get_pixmap(matrix=fitz.Matrix(3, 3))
            img_bytes = pix.tobytes("png")
            lines = await _ocr_page(img_bytes)
            all_lines.extend(lines)

        doc.close()
        return all_lines

    try:
        return asyncio.run(_main())
    except Exception as e:
        raise RuntimeError(f"OCR识别失败: {str(e)}")


def extract_contract_info(pdf_path, progress_callback=None):
    """
    从合同PDF中提取价格信息
    """
    text_lines = ocr_pdf_with_windows(pdf_path, progress_callback)
    currency, unit_price = extract_price_from_contract_text(text_lines)
    return {
        '币种': currency,
        '单价': unit_price,
    }


def process_subfolder(folder_path, progress_callback=None):
    """
    处理单个子文件夹，提取其中的 xlsx 和 pdf 信息
    返回提取的数据字典
    """
    def _cb(msg):
        if progress_callback:
            progress_callback(msg)

    # Find xlsx file (订舱委托书)
    xlsx_files = [f for f in os.listdir(folder_path)
                  if f.lower().endswith('.xlsx') and not f.startswith('~$')]
    pdf_files = [f for f in os.listdir(folder_path)
                 if f.lower().endswith('.pdf')]

    if not xlsx_files:
        raise FileNotFoundError(f"文件夹 {folder_path} 中未找到xlsx文件")
    if not pdf_files:
        raise FileNotFoundError(f"文件夹 {folder_path} 中未找到PDF文件")

    xlsx_path = os.path.join(folder_path, xlsx_files[0])
    pdf_path = os.path.join(folder_path, pdf_files[0])

    _cb(f"正在处理订舱委托书: {xlsx_files[0]}")
    booking_data = extract_from_booking_xlsx(xlsx_path)

    _cb(f"正在识别合同: {pdf_files[0]}")
    contract_data = extract_contract_info(pdf_path, _cb)

    # 提取客户名称
    customer = extract_customer_from_shipper(booking_data['发货人'])

    # 提取目的国
    dest_country = extract_destination_country(booking_data['启运港目的港'])

    # 提取运输方式（去掉"运输方式："等前缀）
    transport = booking_data['运输方式']

    # 组合结果
    result_rows = []
    for item in booking_data['货物明细']:
        row = {
            '出口许可证号': '',  # 需要手动填写
            '整车': '',
            '发票号': booking_data['发票号'],
            '合同号': booking_data['合同号'],
            '客户': customer,
            '报关口岸': booking_data['报关口岸'],
            '目的国': dest_country,
            '车型': item['车型'],
            '备件质检报告编号': '无',  # 若无则填"无"
            'hscode': item['hscode'],
            '申请数量': item['数量'],
            '剩余数量': item['数量'],  # 初始与申请数量相同
            '运输方式': transport,
            '币种': contract_data['币种'],
            '单价': contract_data['单价'],
            '提供资料时间': booking_data['委托日期'],
            '要求下证时间': booking_data['预计船期'],
            '申请时间': '',  # 手动填写
            '申请表号': '',  # 手动填写
            '下证时间': '',  # 手动填写
            '跟单员': '',   # 手动填写
            '录入人': '',   # 手动填写
            '申请人': '',   # 手动填写
        }
        result_rows.append(row)

    return result_rows
