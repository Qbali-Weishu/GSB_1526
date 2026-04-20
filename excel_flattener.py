from typing import List, Optional
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet


class MultiHeaderFlattener:
    def __init__(self, header_separator: str = "_"):
        self.header_separator = header_separator

    def flatten_excel(
        self,
        input_path: str,
        output_path: str,
        header_rows: int = 2,
        sheet_name: Optional[str] = None,
    ) -> List[str]:
        wb = load_workbook(input_path)
        
        if sheet_name:
            ws = wb[sheet_name]
        else:
            ws = wb.active
        
        max_col = ws.max_column
        max_row = ws.max_row
        
        header_matrix = self._build_header_matrix(ws, header_rows, max_col)
        
        flattened_headers = self._flatten_header_matrix(header_matrix)
        
        data_start_row = header_rows + 1
        data_rows = self._extract_data(ws, data_start_row, max_row, max_col)
        
        self._write_flattened_excel(
            output_path,
            flattened_headers,
            data_rows,
            original_sheet_name=ws.title
        )
        
        wb.close()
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
        
        for row_idx in range(header_rows):
            for col_idx in range(1, max_col):
                if header_matrix[row_idx][col_idx] is None:
                    if header_matrix[row_idx][col_idx - 1] is not None:
                        header_matrix[row_idx][col_idx] = header_matrix[row_idx][col_idx - 1]
        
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

    def _extract_data(
        self, ws: Worksheet, start_row: int, end_row: int, max_col: int
    ) -> List[List]:
        data = []
        for row in range(start_row, end_row + 1):
            row_data = []
            for col in range(1, max_col + 1):
                cell = ws.cell(row=row, column=col)
                row_data.append(cell.value)
            data.append(row_data)
        return data

    def _write_flattened_excel(
        self,
        output_path: str,
        headers: List[str],
        data_rows: List[List],
        original_sheet_name: str = "Sheet1",
    ):
        from openpyxl import Workbook
        
        wb = Workbook()
        ws = wb.active
        ws.title = original_sheet_name
        
        for col_idx, header in enumerate(headers, 1):
            ws.cell(row=1, column=col_idx, value=header)
        
        for row_idx, row_data in enumerate(data_rows, 2):
            for col_idx, value in enumerate(row_data, 1):
                ws.cell(row=row_idx, column=col_idx, value=value)
        
        wb.save(output_path)
        wb.close()


def flatten_multi_header_excel(
    input_path: str,
    output_path: str,
    header_rows: int = 2,
    header_separator: str = "_",
    sheet_name: Optional[str] = None,
) -> List[str]:
    flattener = MultiHeaderFlattener(header_separator=header_separator)
    return flattener.flatten_excel(
        input_path=input_path,
        output_path=output_path,
        header_rows=header_rows,
        sheet_name=sheet_name,
    )


if __name__ == "__main__":
    import sys
    
    if len(sys.argv) < 4:
        print("Usage: python excel_flattener.py <input.xlsx> <output.xlsx> <header_rows>")
        sys.exit(1)
    
    input_file = sys.argv[1]
    output_file = sys.argv[2]
    header_rows = int(sys.argv[3])
    
    headers = flatten_multi_header_excel(
        input_path=input_file,
        output_path=output_file,
        header_rows=header_rows
    )
    
    print("Flattened headers:")
    for i, header in enumerate(headers, 1):
        print(f"  {i}. {header}")
    print(f"\nOutput saved to: {output_file}")
