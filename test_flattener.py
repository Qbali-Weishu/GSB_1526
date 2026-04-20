import pytest
import os
import tempfile
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, Border, Side

from excel_flattener import MultiHeaderFlattener, flatten_multi_header_excel


class TestMultiHeaderFlattener:
    @pytest.fixture
    def temp_dir(self):
        with tempfile.TemporaryDirectory() as td:
            yield td

    def _create_simple_two_level_excel(self, output_path: str):
        wb = Workbook()
        ws = wb.active
        
        ws.merge_cells('A1:A2')
        ws['A1'] = "姓名"
        
        ws.merge_cells('B1:C1')
        ws['B1'] = "2025年"
        
        ws['B2'] = "1月"
        ws['C2'] = "2月"
        
        ws['A3'] = "张三"
        ws['B3'] = 100
        ws['C3'] = 200
        
        ws['A4'] = "李四"
        ws['B4'] = 150
        ws['C4'] = 250
        
        wb.save(output_path)

    def _create_three_level_excel(self, output_path: str):
        wb = Workbook()
        ws = wb.active
        
        ws.merge_cells('A1:A3')
        ws['A1'] = "部门"
        
        ws.merge_cells('B1:E1')
        ws['B1'] = "2025年"
        
        ws.merge_cells('B2:C2')
        ws['B2'] = "1月"
        
        ws.merge_cells('D2:E2')
        ws['D2'] = "2月"
        
        ws['B3'] = "预算"
        ws['C3'] = "实际"
        ws['D3'] = "预算"
        ws['E3'] = "实际"
        
        ws['A4'] = "销售部"
        ws['B4'] = 1000
        ws['C4'] = 950
        ws['D4'] = 1100
        ws['E4'] = 1050
        
        ws['A5'] = "市场部"
        ws['B5'] = 800
        ws['C5'] = 850
        ws['D5'] = 900
        ws['E5'] = 950
        
        wb.save(output_path)

    def _create_two_level_with_column_merge(self, output_path: str):
        wb = Workbook()
        ws = wb.active
        
        ws.merge_cells('A1:A2')
        ws['A1'] = "产品"
        
        ws.merge_cells('B1:C1')
        ws['B1'] = "2025年1月"
        
        ws.merge_cells('D1:E1')
        ws['D1'] = "2025年2月"
        
        ws['B2'] = "预算"
        ws['C2'] = "实际"
        ws['D2'] = "预算"
        ws['E2'] = "实际"
        
        ws['A3'] = "产品A"
        ws['B3'] = 10000
        ws['C3'] = 9500
        ws['D3'] = 11000
        ws['E3'] = 10500
        
        wb.save(output_path)

    def test_two_level_header_flattening(self, temp_dir):
        input_path = os.path.join(temp_dir, "input.xlsx")
        output_path = os.path.join(temp_dir, "output.xlsx")
        
        self._create_simple_two_level_excel(input_path)
        
        headers = flatten_multi_header_excel(
            input_path=input_path,
            output_path=output_path,
            header_rows=2,
            header_separator="_"
        )
        
        expected_headers = ["姓名", "2025年_1月", "2025年_2月"]
        assert headers == expected_headers, f"Expected {expected_headers}, got {headers}"
        
        wb = load_workbook(output_path)
        ws = wb.active
        
        assert ws['A1'].value == "姓名"
        assert ws['B1'].value == "2025年_1月"
        assert ws['C1'].value == "2025年_2月"
        
        assert ws['A2'].value == "张三"
        assert ws['B2'].value == 100
        assert ws['C2'].value == 200
        
        assert ws['A3'].value == "李四"
        assert ws['B3'].value == 150
        assert ws['C3'].value == 250
        
        wb.close()

    def test_three_level_header_flattening(self, temp_dir):
        input_path = os.path.join(temp_dir, "input_3level.xlsx")
        output_path = os.path.join(temp_dir, "output_3level.xlsx")
        
        self._create_three_level_excel(input_path)
        
        headers = flatten_multi_header_excel(
            input_path=input_path,
            output_path=output_path,
            header_rows=3,
            header_separator="_"
        )
        
        expected_headers = [
            "部门",
            "2025年_1月_预算",
            "2025年_1月_实际",
            "2025年_2月_预算",
            "2025年_2月_实际"
        ]
        assert headers == expected_headers, f"Expected {expected_headers}, got {headers}"
        
        wb = load_workbook(output_path)
        ws = wb.active
        
        assert ws['A1'].value == "部门"
        assert ws['B1'].value == "2025年_1月_预算"
        assert ws['C1'].value == "2025年_1月_实际"
        assert ws['D1'].value == "2025年_2月_预算"
        assert ws['E1'].value == "2025年_2月_实际"
        
        assert ws['A2'].value == "销售部"
        assert ws['B2'].value == 1000
        assert ws['C2'].value == 950
        assert ws['D2'].value == 1100
        assert ws['E2'].value == 1050
        
        assert ws['A3'].value == "市场部"
        assert ws['B3'].value == 800
        assert ws['C3'].value == 850
        assert ws['D3'].value == 900
        assert ws['E3'].value == 950
        
        wb.close()

    def test_two_level_with_column_merge(self, temp_dir):
        input_path = os.path.join(temp_dir, "input_col_merge.xlsx")
        output_path = os.path.join(temp_dir, "output_col_merge.xlsx")
        
        self._create_two_level_with_column_merge(input_path)
        
        headers = flatten_multi_header_excel(
            input_path=input_path,
            output_path=output_path,
            header_rows=2,
            header_separator="_"
        )
        
        expected_headers = [
            "产品",
            "2025年1月_预算",
            "2025年1月_实际",
            "2025年2月_预算",
            "2025年2月_实际"
        ]
        assert headers == expected_headers, f"Expected {expected_headers}, got {headers}"
        
        wb = load_workbook(output_path)
        ws = wb.active
        
        assert ws['A1'].value == "产品"
        assert ws['B1'].value == "2025年1月_预算"
        assert ws['C1'].value == "2025年1月_实际"
        assert ws['D1'].value == "2025年2月_预算"
        assert ws['E1'].value == "2025年2月_实际"
        
        assert ws['A2'].value == "产品A"
        assert ws['B2'].value == 10000
        assert ws['C2'].value == 9500
        assert ws['D2'].value == 11000
        assert ws['E2'].value == 10500
        
        wb.close()

    def test_custom_separator(self, temp_dir):
        input_path = os.path.join(temp_dir, "input_sep.xlsx")
        output_path = os.path.join(temp_dir, "output_sep.xlsx")
        
        self._create_simple_two_level_excel(input_path)
        
        headers = flatten_multi_header_excel(
            input_path=input_path,
            output_path=output_path,
            header_rows=2,
            header_separator="｜"
        )
        
        expected_headers = ["姓名", "2025年｜1月", "2025年｜2月"]
        assert headers == expected_headers, f"Expected {expected_headers}, got {headers}"

    def test_data_integrity_no_offset(self, temp_dir):
        input_path = os.path.join(temp_dir, "input_data.xlsx")
        output_path = os.path.join(temp_dir, "output_data.xlsx")
        
        wb = Workbook()
        ws = wb.active
        
        ws.merge_cells('A1:A2')
        ws['A1'] = "序号"
        
        ws.merge_cells('B1:E1')
        ws['B1'] = "数据"
        
        ws['B2'] = "A"
        ws['C2'] = "B"
        ws['D2'] = "C"
        ws['E2'] = "D"
        
        for i in range(1, 11):
            row = i + 2
            ws.cell(row=row, column=1, value=i)
            ws.cell(row=row, column=2, value=f"A{i}")
            ws.cell(row=row, column=3, value=f"B{i}")
            ws.cell(row=row, column=4, value=f"C{i}")
            ws.cell(row=row, column=5, value=f"D{i}")
        
        wb.save(input_path)
        
        flatten_multi_header_excel(
            input_path=input_path,
            output_path=output_path,
            header_rows=2
        )
        
        wb_out = load_workbook(output_path)
        ws_out = wb_out.active
        
        assert ws_out['A1'].value == "序号"
        assert ws_out['B1'].value == "数据_A"
        assert ws_out['C1'].value == "数据_B"
        assert ws_out['D1'].value == "数据_C"
        assert ws_out['E1'].value == "数据_D"
        
        for i in range(1, 11):
            row = i + 1
            assert ws_out.cell(row=row, column=1).value == i
            assert ws_out.cell(row=row, column=2).value == f"A{i}"
            assert ws_out.cell(row=row, column=3).value == f"B{i}"
            assert ws_out.cell(row=row, column=4).value == f"C{i}"
            assert ws_out.cell(row=row, column=5).value == f"D{i}"
        
        wb_out.close()

    def test_with_demo_script_output(self, temp_dir):
        from generate_demo_excel import create_complex_header_excel
        
        input_path = os.path.join(temp_dir, "demo_input.xlsx")
        output_path = os.path.join(temp_dir, "demo_output.xlsx")
        
        create_complex_header_excel(
            output_path=input_path,
            header_rows=3
        )
        
        headers = flatten_multi_header_excel(
            input_path=input_path,
            output_path=output_path,
            header_rows=3
        )
        
        expected_headers = [
            "部门",
            "产品类别",
            "2025年_1月_预算",
            "2025年_1月_实际",
            "2025年_2月_预算",
            "2025年_2月_实际",
            "2026年_1月_预算",
            "2026年_1月_实际",
            "2026年_2月_预算",
            "2026年_2月_实际",
        ]
        
        assert headers[:6] == expected_headers[:6], f"First 6 headers: {headers[:6]}"
        
        wb = load_workbook(output_path)
        ws = wb.active
        
        assert ws['A2'].value == "销售部"
        assert ws['B2'].value == "电子产品"
        assert ws['C2'].value == 100000
        assert ws['D2'].value == 95000
        
        wb.close()


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
