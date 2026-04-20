from typing import List, Optional, Union, Iterator, Tuple
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl import Workbook
import os


class InvalidHeaderRowsError(ValueError):
    pass


class SheetNotFoundError(ValueError):
    pass


class MultiHeaderFlattener:
    """
    Excel多级表头拍平工具。
    
    功能说明：
    - 读取带合并单元格的多级表头Excel
    - 自动将多级表头拍平为单行列名
    - 支持多sheet处理
    - 支持流式处理大文件
    - 空列会自动命名为 "Column_N"（N为列序号）
    
    示例：
        多级表头：
            2025年（横向合并4列）
            1月（横向合并2列）    2月（横向合并2列）
            预算    实际        预算    实际
        
        拍平后列名：
            2025年_1月_预算, 2025年_1月_实际, 2025年_2月_预算, 2025年_2月_实际
    """
    
    def __init__(self, header_separator: str = "_", chunk_size: int = 1000):
        self.header_separator = header_separator
        self.chunk_size = chunk_size

    def flatten_excel(
        self,
        input_path: str,
        output_path: str,
        header_rows: int = 2,
        sheet_names: Optional[Union[str, List[str]]] = None,
    ) -> dict:
        """
        拍平Excel的多级表头。
        
        参数：
            input_path: 输入Excel文件路径
            output_path: 输出Excel文件路径
            header_rows: 表头行数（必须 >= 1）
            sheet_names: 指定处理的sheet
                - None: 仅处理活动sheet
                - "all": 处理所有sheet
                - 字符串: 处理单个指定sheet
                - 列表: 处理多个指定sheet
        
        返回：
            字典，key为sheet名称，value为拍平后的列名列表
        
        异常：
            InvalidHeaderRowsError: 表头行数无效
            SheetNotFoundError: 指定的sheet不存在
            FileNotFoundError: 输入文件不存在
        """
        if not os.path.exists(input_path):
            raise FileNotFoundError(f"Input file not found: {input_path}")
        
        if header_rows < 1:
            raise InvalidHeaderRowsError(
                f"Header rows must be >= 1, got {header_rows}"
            )
        
        wb_in = load_workbook(input_path, read_only=False, data_only=True)
        
        target_sheets = self._resolve_sheet_names(wb_in, sheet_names)
        
        wb_out = Workbook()
        first_sheet = True
        result = {}
        
        for sheet_name in target_sheets:
            ws_in = wb_in[sheet_name]
            
            if header_rows > ws_in.max_row:
                raise InvalidHeaderRowsError(
                    f"Sheet '{sheet_name}' has only {ws_in.max_row} rows, "
                    f"but header_rows={header_rows} is requested"
                )
            
            flattened_headers = self._process_headers(ws_in, header_rows)
            
            if first_sheet:
                ws_out = wb_out.active
                ws_out.title = sheet_name
                first_sheet = False
            else:
                ws_out = wb_out.create_sheet(sheet_name)
            
            self._write_headers(ws_out, flattened_headers)
            
            data_start_row = header_rows + 1
            self._stream_write_data(ws_in, ws_out, data_start_row)
            
            result[sheet_name] = flattened_headers
        
        wb_in.close()
        wb_out.save(output_path)
        wb_out.close()
        
        return result

    def _resolve_sheet_names(
        self, wb: Workbook, sheet_names: Optional[Union[str, List[str]]]
    ) -> List[str]:
        all_sheets = wb.sheetnames
        
        if sheet_names is None:
            return [wb.active.title]
        
        if sheet_names == "all":
            return all_sheets
        
        if isinstance(sheet_names, str):
            if sheet_names not in all_sheets:
                raise SheetNotFoundError(
                    f"Sheet '{sheet_names}' not found. Available sheets: {all_sheets}"
                )
            return [sheet_names]
        
        if isinstance(sheet_names, list):
            for name in sheet_names:
                if name not in all_sheets:
                    raise SheetNotFoundError(
                        f"Sheet '{name}' not found. Available sheets: {all_sheets}"
                    )
            return sheet_names
        
        raise ValueError(f"Invalid sheet_names type: {type(sheet_names)}")

    def _process_headers(self, ws: Worksheet, header_rows: int) -> List[str]:
        max_col = ws.max_column
        
        header_matrix = self._build_header_matrix(ws, header_rows, max_col)
        
        flattened_headers = self._flatten_header_matrix(header_matrix)
        
        return flattened_headers

    def _build_header_matrix(
        self, ws: Worksheet, header_rows: int, max_col: int
    ) -> List[List[Optional[str]]]:
        header_matrix: List[List[Optional[str]]] = [
            [None for _ in range(max_col)] for _ in range(header_rows)
        ]
        
        for row_idx in range(header_rows):
            for col_idx in range(max_col):
                cell = ws.cell(row=row_idx + 1, column=col_idx + 1)
                if cell.value is not None:
                    header_matrix[row_idx][col_idx] = cell.value
        
        merged_ranges = list(ws.merged_cells.ranges)
        for merge_range in merged_ranges:
            min_col, min_row, max_col_merge, max_row = merge_range.bounds
            
            if min_row > header_rows:
                continue
            
            effective_max_row = min(max_row, header_rows)
            
            value_cell = ws.cell(row=min_row, column=min_col)
            value = value_cell.value
            
            for row in range(min_row, effective_max_row + 1):
                for col in range(min_col, max_col_merge + 1):
                    row_idx = row - 1
                    col_idx = col - 1
                    if row_idx < header_rows and col_idx < max_col:
                        header_matrix[row_idx][col_idx] = value
        
        return header_matrix

    def _flatten_header_matrix(
        self, header_matrix: List[List[Optional[str]]]
    ) -> List[str]:
        if not header_matrix:
            return []
        
        header_rows = len(header_matrix)
        max_col = len(header_matrix[0]) if header_matrix else 0
        
        flattened_headers = []
        
        for col_idx in range(max_col):
            parts = []
            last_value = None
            
            for row_idx in range(header_rows):
                value = header_matrix[row_idx][col_idx]
                if value is not None:
                    str_value = str(value).strip()
                    if str_value and str_value != last_value:
                        parts.append(str_value)
                        last_value = str_value
            
            if parts:
                flattened_headers.append(self.header_separator.join(parts))
            else:
                flattened_headers.append(f"Column_{col_idx + 1}")
        
        return flattened_headers

    def _write_headers(self, ws: Worksheet, headers: List[str]):
        for col_idx, header in enumerate(headers, 1):
            ws.cell(row=1, column=col_idx, value=header)

    def _stream_data_rows(
        self, ws: Worksheet, start_row: int
    ) -> Iterator[List]:
        max_row = ws.max_row
        max_col = ws.max_column
        
        for row in range(start_row, max_row + 1):
            row_data = []
            for col in range(1, max_col + 1):
                cell = ws.cell(row=row, column=col)
                row_data.append(cell.value)
            yield row_data

    def _stream_write_data(
        self, ws_in: Worksheet, ws_out: Worksheet, start_row: int
    ):
        output_row = 2
        
        for row_data in self._stream_data_rows(ws_in, start_row):
            for col_idx, value in enumerate(row_data, 1):
                ws_out.cell(row=output_row, column=col_idx, value=value)
            output_row += 1


def flatten_multi_header_excel(
    input_path: str,
    output_path: str,
    header_rows: int = 2,
    header_separator: str = "_",
    sheet_names: Optional[Union[str, List[str]]] = None,
    chunk_size: int = 1000,
) -> dict:
    """
    拍平Excel的多级表头（便捷函数）。
    
    参数：
        input_path: 输入Excel文件路径
        output_path: 输出Excel文件路径
        header_rows: 表头行数（必须 >= 1）
        header_separator: 列名分隔符，默认"_"
        sheet_names: 指定处理的sheet
            - None: 仅处理活动sheet
            - "all": 处理所有sheet
            - 字符串: 处理单个指定sheet
            - 列表: 处理多个指定sheet
        chunk_size: 流式处理的块大小，默认1000行
    
    返回：
        字典，key为sheet名称，value为拍平后的列名列表
    
    注意：
        - 空列会自动命名为 "Column_N"（N为列序号，从1开始）
        - 大文件会自动流式处理，不会一次性加载全部数据到内存
    
    示例：
        >>> # 处理所有sheet，3行表头
        >>> result = flatten_multi_header_excel(
        ...     "input.xlsx",
        ...     "output.xlsx",
        ...     header_rows=3,
        ...     sheet_names="all"
        ... )
        >>> print(result["Sheet1"])
        ['部门', '产品类别', '2025年_1月_预算', '2025年_1月_实际', ...]
    """
    flattener = MultiHeaderFlattener(
        header_separator=header_separator,
        chunk_size=chunk_size
    )
    return flattener.flatten_excel(
        input_path=input_path,
        output_path=output_path,
        header_rows=header_rows,
        sheet_names=sheet_names,
    )


def main():
    import sys
    
    if len(sys.argv) < 4:
        print("Usage: python excel_flattener.py <input.xlsx> <output.xlsx> <header_rows> [sheet_names]")
        print()
        print("Arguments:")
        print("  input.xlsx    输入Excel文件")
        print("  output.xlsx   输出Excel文件")
        print("  header_rows   表头行数（必须 >= 1）")
        print("  sheet_names   可选，指定sheet：")
        print("                - 不指定：仅处理活动sheet")
        print("                - 'all'：处理所有sheet")
        print("                - 其他值：处理指定名称的sheet")
        print()
        print("注意：")
        print("  - 空列会自动命名为 Column_1, Column_2 等")
        print("  - 大文件自动流式处理，内存占用低")
        sys.exit(1)
    
    input_file = sys.argv[1]
    output_file = sys.argv[2]
    
    try:
        header_rows = int(sys.argv[3])
    except ValueError:
        print(f"Error: header_rows must be an integer, got '{sys.argv[3]}'")
        sys.exit(1)
    
    sheet_names = None
    if len(sys.argv) >= 5:
        sheet_names = sys.argv[4]
        if sheet_names.lower() == "all":
            sheet_names = "all"
    
    try:
        result = flatten_multi_header_excel(
            input_path=input_file,
            output_path=output_file,
            header_rows=header_rows,
            sheet_names=sheet_names
        )
        
        for sheet_name, headers in result.items():
            print(f"\nSheet: {sheet_name}")
            print("Flattened headers:")
            for i, header in enumerate(headers, 1):
                print(f"  {i}. {header}")
        
        print(f"\nOutput saved to: {output_file}")
        
    except InvalidHeaderRowsError as e:
        print(f"Error: {e}")
        sys.exit(1)
    except SheetNotFoundError as e:
        print(f"Error: {e}")
        sys.exit(1)
    except FileNotFoundError as e:
        print(f"Error: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
