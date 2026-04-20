from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, Border, Side
from typing import Optional


def create_complex_header_excel(
    output_path: str,
    sheet_name: str = "财务报表",
    header_rows: int = 3,
):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    header_font = Font(bold=True, size=11)
    
    if header_rows == 2:
        _create_two_level_header(ws, thin_border, center_align, header_font)
        _add_sample_data_2level(ws, start_row=3)
    else:
        _create_three_level_header(ws, thin_border, center_align, header_font)
        _add_sample_data_3level(ws, start_row=4)
    
    for col in range(1, ws.max_column + 1):
        ws.column_dimensions[chr(64 + col)].width = 14
    
    wb.save(output_path)
    print(f"Demo Excel created: {output_path}")
    print(f"Header rows: {header_rows}")
    print(f"Sheet name: {sheet_name}")


def _create_two_level_header(
    ws,
    border: Border,
    alignment: Alignment,
    font: Font,
):
    ws.merge_cells('A1:A2')
    ws['A1'] = "部门"
    ws['A1'].font = font
    ws['A1'].alignment = alignment
    ws['A1'].border = border
    
    ws.merge_cells('B1:B2')
    ws['B1'] = "产品类别"
    ws['B1'].font = font
    ws['B1'].alignment = alignment
    ws['B1'].border = border
    
    ws.merge_cells('C1:D1')
    ws['C1'] = "2025年1月"
    ws['C1'].font = font
    ws['C1'].alignment = alignment
    ws['C1'].border = border
    
    ws.merge_cells('E1:F1')
    ws['E1'] = "2025年2月"
    ws['E1'].font = font
    ws['E1'].alignment = alignment
    ws['E1'].border = border
    
    ws.merge_cells('G1:H1')
    ws['G1'] = "2025年3月"
    ws['G1'].font = font
    ws['G1'].alignment = alignment
    ws['G1'].border = border
    
    ws['C2'] = "预算"
    ws['C2'].font = font
    ws['C2'].alignment = alignment
    ws['C2'].border = border
    
    ws['D2'] = "实际"
    ws['D2'].font = font
    ws['D2'].alignment = alignment
    ws['D2'].border = border
    
    ws['E2'] = "预算"
    ws['E2'].font = font
    ws['E2'].alignment = alignment
    ws['E2'].border = border
    
    ws['F2'] = "实际"
    ws['F2'].font = font
    ws['F2'].alignment = alignment
    ws['F2'].border = border
    
    ws['G2'] = "预算"
    ws['G2'].font = font
    ws['G2'].alignment = alignment
    ws['G2'].border = border
    
    ws['H2'] = "实际"
    ws['H2'].font = font
    ws['H2'].alignment = alignment
    ws['H2'].border = border


def _create_three_level_header(
    ws,
    border: Border,
    alignment: Alignment,
    font: Font,
):
    ws.merge_cells('A1:A3')
    ws['A1'] = "部门"
    ws['A1'].font = font
    ws['A1'].alignment = alignment
    ws['A1'].border = border
    
    ws.merge_cells('B1:B3')
    ws['B1'] = "产品类别"
    ws['B1'].font = font
    ws['B1'].alignment = alignment
    ws['B1'].border = border
    
    ws.merge_cells('C1:F1')
    ws['C1'] = "2025年"
    ws['C1'].font = font
    ws['C1'].alignment = alignment
    ws['C1'].border = border
    
    ws.merge_cells('G1:J1')
    ws['G1'] = "2026年"
    ws['G1'].font = font
    ws['G1'].alignment = alignment
    ws['G1'].border = border
    
    ws.merge_cells('C2:D2')
    ws['C2'] = "1月"
    ws['C2'].font = font
    ws['C2'].alignment = alignment
    ws['C2'].border = border
    
    ws.merge_cells('E2:F2')
    ws['E2'] = "2月"
    ws['E2'].font = font
    ws['E2'].alignment = alignment
    ws['E2'].border = border
    
    ws.merge_cells('G2:H2')
    ws['G2'] = "1月"
    ws['G2'].font = font
    ws['G2'].alignment = alignment
    ws['G2'].border = border
    
    ws.merge_cells('I2:J2')
    ws['I2'] = "2月"
    ws['I2'].font = font
    ws['I2'].alignment = alignment
    ws['I2'].border = border
    
    headers_row3 = [
        "预算", "实际",
        "预算", "实际",
        "预算", "实际",
        "预算", "实际",
    ]
    for col, header in enumerate(headers_row3, 3):
        cell = ws.cell(row=3, column=col, value=header)
        cell.font = font
        cell.alignment = alignment
        cell.border = border


def _add_sample_data_2level(ws, start_row: int):
    data = [
        ["销售部", "电子产品", 100000, 95000, 110000, 105000, 120000, 115000],
        ["销售部", "服装鞋帽", 80000, 85000, 85000, 90000, 90000, 95000],
        ["销售部", "家居用品", 60000, 55000, 65000, 60000, 70000, 68000],
        ["市场部", "电子产品", 50000, 52000, 55000, 58000, 60000, 62000],
        ["市场部", "服装鞋帽", 40000, 38000, 42000, 40000, 45000, 43000],
        ["市场部", "家居用品", 30000, 32000, 35000, 37000, 40000, 42000],
        ["财务部", "电子产品", 20000, 20000, 20000, 20000, 20000, 20000],
        ["财务部", "服装鞋帽", 15000, 15000, 15000, 15000, 15000, 15000],
        ["财务部", "家居用品", 10000, 10000, 10000, 10000, 10000, 10000],
    ]
    
    for row_idx, row_data in enumerate(data, start_row):
        for col_idx, value in enumerate(row_data, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)


def _add_sample_data_3level(ws, start_row: int):
    data = [
        ["销售部", "电子产品", 100000, 95000, 110000, 105000, 120000, 115000, 130000, 125000],
        ["销售部", "服装鞋帽", 80000, 85000, 85000, 90000, 90000, 95000, 95000, 100000],
        ["销售部", "家居用品", 60000, 55000, 65000, 60000, 70000, 68000, 75000, 72000],
        ["市场部", "电子产品", 50000, 52000, 55000, 58000, 60000, 62000, 65000, 67000],
        ["市场部", "服装鞋帽", 40000, 38000, 42000, 40000, 45000, 43000, 48000, 46000],
        ["市场部", "家居用品", 30000, 32000, 35000, 37000, 40000, 42000, 45000, 47000],
        ["财务部", "电子产品", 20000, 20000, 20000, 20000, 20000, 20000, 20000, 20000],
        ["财务部", "服装鞋帽", 15000, 15000, 15000, 15000, 15000, 15000, 15000, 15000],
        ["财务部", "家居用品", 10000, 10000, 10000, 10000, 10000, 10000, 10000, 10000],
    ]
    
    for row_idx, row_data in enumerate(data, start_row):
        for col_idx, value in enumerate(row_data, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)


if __name__ == "__main__":
    import sys
    
    output_file = "demo_complex_header.xlsx"
    header_rows = 3
    
    if len(sys.argv) >= 2:
        output_file = sys.argv[1]
    if len(sys.argv) >= 3:
        header_rows = int(sys.argv[2])
    
    create_complex_header_excel(
        output_path=output_file,
        header_rows=header_rows,
    )
    
    print("\nExpected flattened headers (using '_' separator):")
    if header_rows == 2:
        print("  1. 部门")
        print("  2. 产品类别")
        print("  3. 2025年1月_预算")
        print("  4. 2025年1月_实际")
        print("  5. 2025年2月_预算")
        print("  6. 2025年2月_实际")
        print("  7. 2025年3月_预算")
        print("  8. 2025年3月_实际")
    else:
        print("  1. 部门")
        print("  2. 产品类别")
        print("  3. 2025年_1月_预算")
        print("  4. 2025年_1月_实际")
        print("  5. 2025年_2月_预算")
        print("  6. 2025年_2月_实际")
        print("  7. 2026年_1月_预算")
        print("  8. 2026年_1月_实际")
        print("  9. 2026年_2月_预算")
        print("  10. 2026年_2月_实际")
