import pytest
import os
import tempfile
from openpyxl import Workbook, load_workbook

from excel_flattener import (
    MultiHeaderFlattener,
    flatten_multi_header_excel,
    InvalidHeaderRowsError,
    SheetNotFoundError,
)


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

    def _create_multi_sheet_excel(self, output_path: str):
        wb = Workbook()
        
        ws1 = wb.active
        ws1.title = "Sheet1"
        ws1.merge_cells('A1:A2')
        ws1['A1'] = "部门"
        ws1['A3'] = "销售部"
        
        ws2 = wb.create_sheet("Sheet2")
        ws2.merge_cells('A1:A2')
        ws2['A1'] = "产品"
        ws2['A3'] = "产品A"
        
        ws3 = wb.create_sheet("Sheet3")
        ws3.merge_cells('A1:A2')
        ws3['A1'] = "地区"
        ws3['A3'] = "北京"
        
        wb.save(output_path)

    def _create_excel_with_empty_columns(self, output_path: str):
        wb = Workbook()
        ws = wb.active
        
        ws.merge_cells('A1:A2')
        ws['A1'] = "部门"
        
        ws['C1'] = "2025年"
        ws['C2'] = "预算"
        
        ws['E1'] = "2025年"
        ws['E2'] = "实际"
        
        ws['A3'] = "销售部"
        ws['C3'] = 1000
        ws['E3'] = 950
        
        wb.save(output_path)

    def test_two_level_header_flattening(self, temp_dir):
        input_path = os.path.join(temp_dir, "input.xlsx")
        output_path = os.path.join(temp_dir, "output.xlsx")
        
        self._create_simple_two_level_excel(input_path)
        
        result = flatten_multi_header_excel(
            input_path=input_path,
            output_path=output_path,
            header_rows=2,
            header_separator="_"
        )
        
        assert isinstance(result, dict)
        headers = list(result.values())[0]
        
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
        
        wb.close()

    def test_three_level_header_flattening(self, temp_dir):
        input_path = os.path.join(temp_dir, "input_3level.xlsx")
        output_path = os.path.join(temp_dir, "output_3level.xlsx")
        
        self._create_three_level_excel(input_path)
        
        result = flatten_multi_header_excel(
            input_path=input_path,
            output_path=output_path,
            header_rows=3,
            header_separator="_"
        )
        
        headers = list(result.values())[0]
        
        expected_headers = [
            "部门",
            "2025年_1月_预算",
            "2025年_1月_实际",
            "2025年_2月_预算",
            "2025年_2月_实际"
        ]
        assert headers == expected_headers, f"Expected {expected_headers}, got {headers}"

    def test_custom_separator(self, temp_dir):
        input_path = os.path.join(temp_dir, "input_sep.xlsx")
        output_path = os.path.join(temp_dir, "output_sep.xlsx")
        
        self._create_simple_two_level_excel(input_path)
        
        result = flatten_multi_header_excel(
            input_path=input_path,
            output_path=output_path,
            header_rows=2,
            header_separator="｜"
        )
        
        headers = list(result.values())[0]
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

    def test_invalid_header_rows_zero(self, temp_dir):
        input_path = os.path.join(temp_dir, "input.xlsx")
        output_path = os.path.join(temp_dir, "output.xlsx")
        
        self._create_simple_two_level_excel(input_path)
        
        with pytest.raises(InvalidHeaderRowsError) as exc_info:
            flatten_multi_header_excel(
                input_path=input_path,
                output_path=output_path,
                header_rows=0
            )
        
        assert ">= 1" in str(exc_info.value)

    def test_invalid_header_rows_negative(self, temp_dir):
        input_path = os.path.join(temp_dir, "input.xlsx")
        output_path = os.path.join(temp_dir, "output.xlsx")
        
        self._create_simple_two_level_excel(input_path)
        
        with pytest.raises(InvalidHeaderRowsError):
            flatten_multi_header_excel(
                input_path=input_path,
                output_path=output_path,
                header_rows=-1
            )

    def test_invalid_header_rows_exceeds_sheet_rows(self, temp_dir):
        input_path = os.path.join(temp_dir, "input.xlsx")
        output_path = os.path.join(temp_dir, "output.xlsx")
        
        self._create_simple_two_level_excel(input_path)
        
        with pytest.raises(InvalidHeaderRowsError) as exc_info:
            flatten_multi_header_excel(
                input_path=input_path,
                output_path=output_path,
                header_rows=100
            )
        
        assert "has only" in str(exc_info.value)

    def test_file_not_found(self, temp_dir):
        input_path = os.path.join(temp_dir, "non_existent.xlsx")
        output_path = os.path.join(temp_dir, "output.xlsx")
        
        with pytest.raises(FileNotFoundError):
            flatten_multi_header_excel(
                input_path=input_path,
                output_path=output_path,
                header_rows=2
            )

    def test_sheet_not_found(self, temp_dir):
        input_path = os.path.join(temp_dir, "input.xlsx")
        output_path = os.path.join(temp_dir, "output.xlsx")
        
        self._create_simple_two_level_excel(input_path)
        
        with pytest.raises(SheetNotFoundError) as exc_info:
            flatten_multi_header_excel(
                input_path=input_path,
                output_path=output_path,
                header_rows=2,
                sheet_names="NonExistentSheet"
            )
        
        assert "not found" in str(exc_info.value)

    def test_multi_sheet_all(self, temp_dir):
        input_path = os.path.join(temp_dir, "multi_sheet.xlsx")
        output_path = os.path.join(temp_dir, "output.xlsx")
        
        self._create_multi_sheet_excel(input_path)
        
        result = flatten_multi_header_excel(
            input_path=input_path,
            output_path=output_path,
            header_rows=2,
            sheet_names="all"
        )
        
        assert "Sheet1" in result
        assert "Sheet2" in result
        assert "Sheet3" in result
        assert result["Sheet1"] == ["部门"]
        assert result["Sheet2"] == ["产品"]
        assert result["Sheet3"] == ["地区"]
        
        wb = load_workbook(output_path)
        assert "Sheet1" in wb.sheetnames
        assert "Sheet2" in wb.sheetnames
        assert "Sheet3" in wb.sheetnames
        wb.close()

    def test_multi_sheet_specific(self, temp_dir):
        input_path = os.path.join(temp_dir, "multi_sheet.xlsx")
        output_path = os.path.join(temp_dir, "output.xlsx")
        
        self._create_multi_sheet_excel(input_path)
        
        result = flatten_multi_header_excel(
            input_path=input_path,
            output_path=output_path,
            header_rows=2,
            sheet_names=["Sheet1", "Sheet3"]
        )
        
        assert "Sheet1" in result
        assert "Sheet3" in result
        assert "Sheet2" not in result
        
        wb = load_workbook(output_path)
        assert "Sheet1" in wb.sheetnames
        assert "Sheet3" in wb.sheetnames
        wb.close()

    def test_single_sheet_by_name(self, temp_dir):
        input_path = os.path.join(temp_dir, "multi_sheet.xlsx")
        output_path = os.path.join(temp_dir, "output.xlsx")
        
        self._create_multi_sheet_excel(input_path)
        
        result = flatten_multi_header_excel(
            input_path=input_path,
            output_path=output_path,
            header_rows=2,
            sheet_names="Sheet2"
        )
        
        assert len(result) == 1
        assert "Sheet2" in result
        assert result["Sheet2"] == ["产品"]

    def test_empty_columns_get_default_names(self, temp_dir):
        input_path = os.path.join(temp_dir, "empty_cols.xlsx")
        output_path = os.path.join(temp_dir, "output.xlsx")
        
        self._create_excel_with_empty_columns(input_path)
        
        result = flatten_multi_header_excel(
            input_path=input_path,
            output_path=output_path,
            header_rows=2
        )
        
        headers = list(result.values())[0]
        
        assert headers[0] == "部门"
        assert headers[1] == "Column_2"
        assert headers[2] == "2025年_预算"
        assert headers[3] == "Column_4"
        assert headers[4] == "2025年_实际"
        
        wb = load_workbook(output_path)
        ws = wb.active
        
        assert ws['B1'].value == "Column_2"
        assert ws['D1'].value == "Column_4"
        wb.close()

    def test_with_demo_script_output(self, temp_dir):
        from generate_demo_excel import create_complex_header_excel
        
        input_path = os.path.join(temp_dir, "demo_input.xlsx")
        output_path = os.path.join(temp_dir, "demo_output.xlsx")
        
        create_complex_header_excel(
            output_path=input_path,
            header_rows=3
        )
        
        result = flatten_multi_header_excel(
            input_path=input_path,
            output_path=output_path,
            header_rows=3
        )
        
        headers = list(result.values())[0]
        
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
        
        assert len(headers) == len(expected_headers)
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
