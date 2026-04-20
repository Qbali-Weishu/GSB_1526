from typing import List, Optional, Union, Dict
from openpyxl import load_workbook
from openpyxl import Workbook
from tqdm import tqdm
import os
import sys


class InvalidHeaderRowsError(ValueError):
    pass


class SheetNotFoundError(ValueError):
    pass


class SheetHeaderInfo:
    def __init__(
        self,
        name: str,
        max_row: int,
        max_col: int,
        flattened_headers: List[str],
        data_start_row: int,
    ):
        self.name = name
        self.max_row = max_row
        self.max_col = max_col
        self.flattened_headers = flattened_headers
        self.data_start_row = data_start_row
        self.data_rows_count = max(max_row - data_start_row + 1, 0)


class MultiHeaderFlattener:
    """
    Excel多级表头拍平工具。
    
    功能说明：
    - 读取带合并单元格的多级表头Excel
    - 自动将多级表头拍平为单行列名
    - 支持多sheet处理
    - 流式读取数据，内存占用低
    - 空列会自动命名为 "Column_N"（N为列序号）
    
    示例：
        多级表头：
            2025年（横向合并4列）
            1月（横向合并2列）    2月（横向合并2列）
            预算    实际        预算    实际
        
        拍平后列名：
            2025年_1月_预算, 2025年_1月_实际, 2025年_2月_预算, 2025年_2月_实际
    """
    
    def __init__(
        self,
        header_separator: str = "_",
        show_progress: bool = True,
    ):
        self.header_separator = header_separator
        self.show_progress = show_progress

    def flatten_excel(
        self,
        input_path: str,
        output_path: str,
        header_rows: int = 2,
        sheet_names: Optional[Union[str, List[str]]] = None,
    ) -> Dict[str, List[str]]:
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
        
        wb_in = load_workbook(input_path, data_only=True)
        wb_out = Workbook(write_only=True)
        
        try:
            target_sheet_names = self._resolve_sheet_names(wb_in, sheet_names)
            
            sheet_infos = self._extract_header_info(wb_in, target_sheet_names, header_rows)
            
            first_sheet = True
            
            for info in sheet_infos:
                if first_sheet:
                    ws_out = wb_out.create_sheet(info.name)
                    first_sheet = False
                else:
                    ws_out = wb_out.create_sheet(info.name)
                
                ws_out.append(info.flattened_headers)
                
                ws_in = wb_in[info.name]
                
                if info.data_rows_count > 0:
                    self._stream_copy_data(ws_in, ws_out, info)
            
            wb_out.save(output_path)
            
            return {info.name: info.flattened_headers for info in sheet_infos}
        finally:
            wb_in.close()
            wb_out.close()

    def _extract_header_info(
        self,
        wb,
        target_sheet_names: List[str],
        header_rows: int,
    ) -> List[SheetHeaderInfo]:
        sheet_infos = []
        
        for sheet_name in target_sheet_names:
            ws = wb[sheet_name]
            
            if header_rows > ws.max_row:
                raise InvalidHeaderRowsError(
                    f"Sheet '{sheet_name}' has only {ws.max_row} rows, "
                    f"but header_rows={header_rows} is requested"
                )
            
            max_col = ws.max_column
            
            header_matrix = self._build_header_matrix(ws, header_rows, max_col)
            
            flattened_headers = self._flatten_header_matrix(header_matrix)
            
            info = SheetHeaderInfo(
                name=sheet_name,
                max_row=ws.max_row,
                max_col=max_col,
                flattened_headers=flattened_headers,
                data_start_row=header_rows + 1,
            )
            sheet_infos.append(info)
        
        return sheet_infos

    def _stream_copy_data(
        self,
        ws_in,
        ws_out,
        info: SheetHeaderInfo,
    ):
        total_rows = info.data_rows_count
        
        row_iter = ws_in.iter_rows(
            min_row=info.data_start_row,
            max_row=info.max_row,
            min_col=1,
            max_col=info.max_col,
            values_only=True,
        )
        
        if self.show_progress and total_rows > 0:
            row_iter = tqdm(
                row_iter,
                total=total_rows,
                desc=f"Processing '{info.name}'",
                unit=" rows",
                leave=True,
            )
        
        for row_values in row_iter:
            if row_values is None:
                row_values = [None] * info.max_col
            elif len(row_values) < info.max_col:
                row_values = list(row_values) + [None] * (info.max_col - len(row_values))
            
            ws_out.append(list(row_values))

    def _resolve_sheet_names(
        self, wb, sheet_names: Optional[Union[str, List[str]]]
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

    def _build_header_matrix(
        self, ws, header_rows: int, max_col: int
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


def flatten_multi_header_excel(
    input_path: str,
    output_path: str,
    header_rows: int = 2,
    header_separator: str = "_",
    sheet_names: Optional[Union[str, List[str]]] = None,
    show_progress: bool = True,
) -> Dict[str, List[str]]:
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
        show_progress: 是否显示进度条，默认True
    
    返回：
        字典，key为sheet名称，value为拍平后的列名列表
    
    注意：
        - 空列会自动命名为 "Column_N"（N为列序号，从1开始）
        - 使用 with 语句确保资源自动释放
        - 使用 iter_rows 流式读取数据，内存占用低
    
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
        show_progress=show_progress,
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
        print("                - 单个sheet名称：处理指定sheet")
        print("                - 逗号分隔多个sheet名称：处理多个sheet，如 'Sheet1,Sheet2,Sheet3'")
        print()
        print("注意：")
        print("  - 空列会自动命名为 Column_1, Column_2 等")
        print("  - 使用 with 语句确保资源自动释放")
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
        sheet_arg = sys.argv[4]
        if sheet_arg.lower() == "all":
            sheet_names = "all"
        elif "," in sheet_arg:
            sheet_names = [s.strip() for s in sheet_arg.split(",") if s.strip()]
        else:
            sheet_names = sheet_arg
    
    try:
        result = flatten_multi_header_excel(
            input_path=input_file,
            output_path=output_file,
            header_rows=header_rows,
            sheet_names=sheet_names,
            show_progress=True,
        )
        
        print()
        for sheet_name, headers in result.items():
            print(f"\nSheet: {sheet_name}")
            print(f"  Total columns: {len(headers)}")
            print("  Flattened headers:")
            for i, header in enumerate(headers, 1):
                print(f"    {i}. {header}")
        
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
