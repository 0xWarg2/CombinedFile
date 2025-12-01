#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script để gộp tất cả file Excel từ các file ZIP trong một folder.
"""

import argparse
import os
import sys
import zipfile
import tempfile
import shutil
import re
from pathlib import Path
from datetime import datetime
from typing import List, Tuple, Optional, Union
import warnings
warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.workbook import Workbook as WorkbookType
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, Alignment, Border, Fill, PatternFill, Protection
from openpyxl.utils import get_column_letter
from copy import copy


def parse_date(date_str: str) -> Optional[datetime]:
    """Parse ngày tháng từ định dạng dd/mm/yyyy."""
    if not date_str or pd.isna(date_str):
        return None
    try:
        # Thử parse định dạng dd/mm/yyyy
        return datetime.strptime(str(date_str).strip(), "%d/%m/%Y")
    except ValueError:
        try:
            # Thử parse nếu là datetime object
            if isinstance(date_str, datetime):
                return date_str
            # Thử parse các định dạng khác
            return pd.to_datetime(date_str)
        except:
            return None


def extract_all_dates_from_row(row_data: List) -> List[datetime]:
    """
    Trích xuất tất cả các ngày tháng từ một dòng (row 4).
    Tìm tất cả các cell có chứa ngày tháng hợp lệ.
    """
    dates = []
    if not row_data:
        return dates
    
    for cell_value in row_data:
        if not cell_value:
            continue
        
        cell_str = str(cell_value).strip()
        
        # Thử parse trực tiếp cell value
        parsed_date = parse_date(cell_str)
        if parsed_date:
            dates.append(parsed_date)
            continue
        
        # Nếu cell chứa text, tìm tất cả các pattern ngày tháng dd/mm/yyyy
        # Pattern để tìm ngày tháng dd/mm/yyyy hoặc d/m/yyyy
        date_patterns = [
            r'\b(\d{1,2})/(\d{1,2})/(\d{4})\b',  # dd/mm/yyyy hoặc d/m/yyyy
            r'\b(\d{1,2})-(\d{1,2})-(\d{4})\b',  # dd-mm-yyyy
        ]
        
        for pattern in date_patterns:
            matches = re.findall(pattern, cell_str)
            for match in matches:
                try:
                    day, month, year = match
                    date_str = f"{day.zfill(2)}/{month.zfill(2)}/{year}"
                    parsed_date = parse_date(date_str)
                    if parsed_date:
                        dates.append(parsed_date)
                except:
                    continue
    
    return dates


def find_excel_files(directory: Path) -> List[Path]:
    """Tìm tất cả file Excel (.xlsx) trong thư mục (đệ quy)."""
    excel_files = []
    excel_files.extend(directory.rglob('*.xlsx'))
    return excel_files


def read_excel_header_rows(file_path: Path, keep_format: bool = False) -> Tuple[List, List, List, List, int, Optional[WorkbookType], Optional[Worksheet]]:
    """
    Đọc các dòng header (1-3, 4, 5-6) từ file Excel.
    Trả về: (rows_1_3, row_4, rows_5_6, header_row, data_start_row, wb, ws)
    Nếu keep_format=True, trả về workbook và worksheet để copy format.
    """
    wb = load_workbook(file_path, data_only=not keep_format)
    ws = wb.active
    
    rows_1_3 = []
    row_4 = None
    rows_5_6 = []
    
    # Đọc dòng 1-3
    for row_num in range(1, 4):
        row_data = []
        for cell in ws[row_num]:
            row_data.append(cell.value)
        rows_1_3.append(row_data)
    
    # Đọc dòng 4 (thời gian)
    row_4 = [cell.value for cell in ws[4]]
    
    # Đọc dòng 5-6
    for row_num in range(5, 7):
        row_data = []
        for cell in ws[row_num]:
            row_data.append(cell.value)
        rows_5_6.append(row_data)
    
    if keep_format:
        return rows_1_3, row_4, rows_5_6, rows_5_6[-1], 7, wb, ws
    else:
        wb.close()
        return rows_1_3, row_4, rows_5_6, rows_5_6[-1], 7, None, None


def copy_cell_style(source_cell, target_cell):
    """Copy tất cả style từ cell nguồn sang cell đích."""
    try:
        if source_cell.has_style:
            if source_cell.font:
                target_cell.font = copy(source_cell.font)
            if source_cell.border:
                target_cell.border = copy(source_cell.border)
            if source_cell.fill and source_cell.fill.start_color.index != '00000000':
                target_cell.fill = copy(source_cell.fill)
            if source_cell.number_format:
                target_cell.number_format = source_cell.number_format
            if source_cell.protection:
                target_cell.protection = copy(source_cell.protection)
            if source_cell.alignment:
                target_cell.alignment = copy(source_cell.alignment)
    except Exception as e:
        # Nếu có lỗi khi copy style, bỏ qua
        pass


def normalize_row_3(row_3: List) -> str:
    """Normalize dòng 3 để dùng làm key cho nhóm sheet."""
    if not row_3:
        return ""
    # Chuyển tất cả giá trị thành string và join lại
    normalized = [str(cell).strip() if cell is not None else '' for cell in row_3]
    return '|'.join(normalized)


def read_first_excel_file(file_path: Path) -> Tuple[pd.DataFrame, List, List, str, List, List, List, Optional[WorkbookType], Optional[Worksheet], str]:
    """
    Đọc file Excel đầu tiên.
    Trả về: (dataframe, rows_1_3, row_4, timestamp_str, dates_in_row, rows_5_6, header_row, wb, ws, row_3_key)
    wb và ws được trả về để copy format sau này.
    row_3_key là key để nhóm các file có cùng dòng 3.
    """
    print(f"Đang đọc file đầu tiên: {file_path.name}")
    
    # Đọc header rows bằng openpyxl (giữ format)
    rows_1_3, row_4, rows_5_6, header_row, data_start, wb, ws = read_excel_header_rows(file_path, keep_format=True)
    
    # Tạo key từ dòng 3
    row_3_key = normalize_row_3(rows_1_3[2]) if len(rows_1_3) > 2 else ""
    
    # Parse tất cả timestamp từ dòng 4
    dates_in_row = extract_all_dates_from_row(row_4) if row_4 else []
    timestamp_str = str(row_4[0]).strip() if row_4 and row_4[0] else None
    
    # Đọc dữ liệu từ dòng 7 trở đi bằng pandas
    df = pd.read_excel(file_path, sheet_name=0, header=None, skiprows=6)
    
    # Đặt tên cột từ header_row (dòng 6)
    if header_row:
        # Lọc bỏ None values và tạo column names
        column_names = [str(val) if val is not None else f'Column_{i+1}' 
                       for i, val in enumerate(header_row)]
        # Đảm bảo số cột khớp
        if len(column_names) > len(df.columns):
            column_names = column_names[:len(df.columns)]
        elif len(column_names) < len(df.columns):
            column_names.extend([f'Column_{i+1}' for i in range(len(column_names), len(df.columns))])
        df.columns = column_names
    
    print(f"  → Đã đọc {len(df)} dòng dữ liệu từ file đầu tiên (Dòng 3: {row_3_key[:50]}...)")
    return df, rows_1_3, row_4, timestamp_str, dates_in_row, rows_5_6, header_row, wb, ws, row_3_key


def read_subsequent_excel_file(file_path: Path, expected_header: List, 
                               expected_rows_1_3: List, expected_rows_5_6: List,
                               zip_file_name: str = None) -> Tuple[pd.DataFrame, str, List, str]:
    """
    Đọc file Excel thứ 2 trở đi.
    Bỏ qua dòng 1-6, chỉ đọc dữ liệu từ dòng 7.
    Trả về: (dataframe, timestamp_str, dates_in_row, row_3_key)
    """
    print(f"Đang đọc file: {file_path.name}")
    
    # Đọc header rows để validate và lấy timestamp
    rows_1_3, row_4, rows_5_6, _, _, _, _ = read_excel_header_rows(file_path)
    
    # Tạo key từ dòng 3
    row_3_key = normalize_row_3(rows_1_3[2]) if len(rows_1_3) > 2 else ""
    
    # Validate header rows (normalize để so sánh chính xác hơn)
    def normalize_row(row):
        """Normalize row để so sánh: loại bỏ None, trim whitespace"""
        if not row:
            return []
        return [str(cell).strip() if cell is not None else '' for cell in row]
    
    normalized_rows_1_3 = [normalize_row(row) for row in rows_1_3]
    normalized_expected_1_3 = [normalize_row(row) for row in expected_rows_1_3]
    normalized_rows_5_6 = [normalize_row(row) for row in rows_5_6]
    normalized_expected_5_6 = [normalize_row(row) for row in expected_rows_5_6]
    
    # Tạo thông báo với tên file ZIP nếu có
    file_info = f"{zip_file_name} > {file_path.name}" if zip_file_name else file_path.name
    
    if normalized_rows_1_3 != normalized_expected_1_3:
        warnings.warn(f"ZIP: {file_info} - Dòng 1-3 khác với file đầu tiên!", UserWarning)
    
    if normalized_rows_5_6 != normalized_expected_5_6:
        warnings.warn(f"ZIP: {file_info} - Dòng 5-6 khác với file đầu tiên!", UserWarning)
    
    # Parse tất cả timestamp từ dòng 4
    dates_in_row = extract_all_dates_from_row(row_4) if row_4 else []
    timestamp_str = str(row_4[0]).strip() if row_4 and row_4[0] else None
    
    # Đọc dữ liệu từ dòng 7 trở đi (skiprows=6)
    df = pd.read_excel(file_path, sheet_name=0, header=None, skiprows=6)
    
    # Đặt tên cột từ expected header
    if expected_header:
        column_names = [str(val) if val is not None else f'Column_{i+1}' 
                       for i, val in enumerate(expected_header)]
        if len(column_names) > len(df.columns):
            column_names = column_names[:len(df.columns)]
        elif len(column_names) < len(df.columns):
            column_names.extend([f'Column_{i+1}' for i in range(len(column_names), len(df.columns))])
        df.columns = column_names
    
    print(f"  → Đã đọc {len(df)} dòng dữ liệu (Dòng 3: {row_3_key[:50]}...)")
    return df, timestamp_str, dates_in_row, row_3_key


def merge_dataframes(df_list: List[pd.DataFrame]) -> pd.DataFrame:
    """Gộp tất cả DataFrame lại với nhau."""
    if not df_list:
        return pd.DataFrame()
    
    # Gộp với union của tất cả cột
    merged_df = pd.concat(df_list, ignore_index=True, sort=False)

    # Sắp xếp theo cột ngày (nếu tìm được cột phù hợp)
    # Ưu tiên các cột có tên chứa "ngày", "date", "time", "thời gian"
    sort_column = None
    best_non_null = 0
    for col in merged_df.columns:
        if not isinstance(col, str):
            continue
        col_lower = col.lower()
        if any(kw in col_lower for kw in ['ngày', 'date', 'time', 'thời gian']):
            try:
                dt_series = pd.to_datetime(merged_df[col], errors='coerce', dayfirst=True)
                non_null_count = dt_series.notna().sum()
                if non_null_count > best_non_null:
                    best_non_null = non_null_count
                    sort_column = col
            except Exception:
                continue

    if sort_column is not None and best_non_null > 0:
        # Sắp xếp theo cột ngày đã phát hiện
        merged_df = merged_df.sort_values(
            by=sort_column,
            key=lambda s: pd.to_datetime(s, errors='coerce', dayfirst=True)
        ).reset_index(drop=True)
    
    # Đánh số lại STT nếu có cột STT
    if 'STT' in merged_df.columns:
        merged_df['STT'] = range(1, len(merged_df) + 1)
    elif 'stt' in merged_df.columns:
        merged_df['stt'] = range(1, len(merged_df) + 1)
    
    return merged_df


def write_sheet_data(ws, merged_df: pd.DataFrame, 
                     rows_1_3: List, rows_5_6: List, 
                     earliest_date: Optional[datetime], latest_date: Optional[datetime],
                     original_row_4: List,
                     source_wb=None, source_ws=None):
    """
    Ghi dữ liệu vào một sheet với format đặc biệt.
    Nếu source_wb và source_ws được cung cấp, sẽ copy format từ file nguồn.
    """
    
    # Copy độ rộng cột từ file nguồn nếu có
    if source_ws:
        max_col = max(source_ws.max_column, len(rows_1_3[0]) if rows_1_3 else 0)
        for col_idx in range(1, max_col + 1):
            col_letter = get_column_letter(col_idx)
            if col_letter in source_ws.column_dimensions:
                source_width = source_ws.column_dimensions[col_letter].width
                if source_width:
                    ws.column_dimensions[col_letter].width = source_width
        
        # Copy row height cho các dòng header (1-6)
        for row_idx in range(1, 7):
            if row_idx in source_ws.row_dimensions:
                source_height = source_ws.row_dimensions[row_idx].height
                if source_height:
                    ws.row_dimensions[row_idx].height = source_height
    
    # Ghi dòng 1-3 và copy format
    for i, row_data in enumerate(rows_1_3, start=1):
        for j, cell_value in enumerate(row_data, start=1):
            target_cell = ws.cell(row=i, column=j, value=cell_value)
            if source_ws and i <= len(rows_1_3):
                try:
                    source_cell = source_ws.cell(row=i, column=j)
                    copy_cell_style(source_cell, target_cell)
                except:
                    pass
    
    # Copy merged cells từ dòng 1-3 nếu có
    if source_ws:
        for merged_range in source_ws.merged_cells.ranges:
            if merged_range.min_row <= 3:
                try:
                    ws.merge_cells(str(merged_range))
                except:
                    pass
    
    # Ghi dòng 4 với thời gian cập nhật
    row_4_data = original_row_4.copy() if original_row_4 else []
    if earliest_date and latest_date:
        # Format: dd/mm/yyyy - dd/mm/yyyy
        date_range = f"{earliest_date.strftime('%d/%m/%Y')} - {latest_date.strftime('%d/%m/%Y')}"
        # Cập nhật cell đầu tiên (hoặc cell chứa ngày tháng)
        if row_4_data:
            row_4_data[0] = date_range
        else:
            row_4_data = [date_range]
    elif earliest_date:
        date_str = earliest_date.strftime('%d/%m/%Y')
        if row_4_data:
            row_4_data[0] = date_str
        else:
            row_4_data = [date_str]
    
    for j, cell_value in enumerate(row_4_data, start=1):
        target_cell = ws.cell(row=4, column=j, value=cell_value)
        if source_ws:
            try:
                source_cell = source_ws.cell(row=4, column=j)
                copy_cell_style(source_cell, target_cell)
            except:
                pass
    
    # Copy merged cells từ dòng 4 nếu có
    if source_ws:
        for merged_range in source_ws.merged_cells.ranges:
            if merged_range.min_row == 4 and merged_range.max_row == 4:
                try:
                    ws.merge_cells(str(merged_range))
                except:
                    pass
    
    # Ghi dòng 5-6 và copy format
    for i, row_data in enumerate(rows_5_6, start=5):
        for j, cell_value in enumerate(row_data, start=1):
            target_cell = ws.cell(row=i, column=j, value=cell_value)
            if source_ws:
                try:
                    source_cell = source_ws.cell(row=i, column=j)
                    copy_cell_style(source_cell, target_cell)
                except:
                    pass
    
    # Copy merged cells từ dòng 5-6 nếu có
    if source_ws:
        for merged_range in source_ws.merged_cells.ranges:
            if 5 <= merged_range.min_row <= 6:
                try:
                    ws.merge_cells(str(merged_range))
                except:
                    pass
    
    # Ghi dữ liệu từ dòng 7 trở đi và copy format từ dòng 7 của file nguồn
    for r_idx, row in enumerate(dataframe_to_rows(merged_df, index=False, header=False), start=7):
        for c_idx, value in enumerate(row, start=1):
            target_cell = ws.cell(row=r_idx, column=c_idx, value=value)
            if source_ws:
                try:
                    # Copy format từ dòng 7 của file nguồn (template cho dữ liệu)
                    source_cell = source_ws.cell(row=7, column=c_idx)
                    copy_cell_style(source_cell, target_cell)
                except:
                    pass


def process_zip_files(input_folder: Path, output_filename: Union[str, Path] = "combined_data.xlsx"):
    """Xử lý tất cả file ZIP trong folder đầu vào."""
    # Kiểm tra folder tồn tại
    if not input_folder.exists() or not input_folder.is_dir():
        print(f"Lỗi: Folder không tồn tại: {input_folder}")
        sys.exit(1)
    
    # Tìm tất cả file ZIP
    zip_files = sorted(list(input_folder.glob("*.zip")))
    if not zip_files:
        print(f"Không tìm thấy file ZIP nào trong folder: {input_folder}")
        sys.exit(1)
    
    print(f"Tìm thấy {len(zip_files)} file ZIP")
    
    # Tạo thư mục tạm
    temp_dir = tempfile.mkdtemp()
    try:
        # Dictionary để nhóm các file theo dòng 3
        # Key: row_3_key, Value: dict chứa thông tin của nhóm
        groups_by_row3 = {}
        total_rows_read = 0  # Tổng số dòng đã đọc từ tất cả các file
        
        # Xử lý từng file ZIP
        for zip_file in zip_files:
            print(f"\nĐang xử lý: {zip_file.name}")
            
            # Giải nén vào thư mục tạm
            extract_dir = Path(temp_dir) / zip_file.stem
            extract_dir.mkdir(exist_ok=True)
            
            try:
                with zipfile.ZipFile(zip_file, 'r') as zip_ref:
                    zip_ref.extractall(extract_dir)
            except Exception as e:
                print(f"Lỗi khi giải nén {zip_file.name}: {e}")
                continue
            
            # Tìm tất cả file Excel trong thư mục giải nén
            excel_files = find_excel_files(extract_dir)
            
            if not excel_files:
                print(f"Không tìm thấy file Excel trong {zip_file.name}")
                continue
            
            # Xử lý từng file Excel
            for excel_file in excel_files:
                try:
                    # Đọc file để lấy row_3_key
                    rows_1_3_temp, _, _, _, _, _, _ = read_excel_header_rows(excel_file, keep_format=False)
                    row_3_key = normalize_row_3(rows_1_3_temp[2]) if len(rows_1_3_temp) > 2 else ""
                    
                    # Kiểm tra xem nhóm này đã tồn tại chưa
                    if row_3_key not in groups_by_row3:
                        # Tạo nhóm mới - đây là file đầu tiên của nhóm này
                        df, rows_1_3, original_row_4, timestamp_str, dates_in_row, rows_5_6, header_row, source_wb, source_ws, _ = read_first_excel_file(excel_file)
                        groups_by_row3[row_3_key] = {
                            'rows_1_3': rows_1_3,
                            'rows_5_6': rows_5_6,
                            'header_row': header_row,
                            'original_row_4': original_row_4,
                            'source_wb': source_wb,
                            'source_ws': source_ws,
                            'dataframes': [df],
                            'dates': dates_in_row,
                            'total_rows': len(df)
                        }
                        total_rows_read += len(df)
                        print(f"  → Tạo nhóm mới với dòng 3: {row_3_key[:50]}...")
                    else:
                        # Thêm vào nhóm đã tồn tại
                        group = groups_by_row3[row_3_key]
                        df, timestamp_str, dates_in_row, _ = read_subsequent_excel_file(
                            excel_file, group['header_row'], group['rows_1_3'], group['rows_5_6'], zip_file.name
                        )
                        group['dataframes'].append(df)
                        group['dates'].extend(dates_in_row)
                        group['total_rows'] += len(df)
                        total_rows_read += len(df)
                except Exception as e:
                    print(f"Lỗi khi đọc file Excel {excel_file.name}: {e}")
                    continue
        
        # Kiểm tra có dữ liệu không
        if not groups_by_row3:
            print("Không có dữ liệu để gộp!")
            sys.exit(1)
        
        print(f"\nTìm thấy {len(groups_by_row3)} nhóm khác nhau (theo dòng 3)")
        print(f"Tổng số dòng đã đọc từ tất cả các file: {total_rows_read}")
        
        # Xác định đường dẫn file đầu ra:
        # - Nếu output_filename là đường dẫn tuyệt đối: dùng trực tiếp
        # - Ngược lại: lưu ngang cấp với folder đầu vào (hành vi cũ)
        if isinstance(output_filename, Path):
            output_candidate = output_filename
        else:
            output_candidate = Path(str(output_filename))

        if output_candidate.is_absolute():
            output_path = output_candidate
        else:
            output_path = input_folder.parent / output_candidate
        
        # Đảm bảo extension .xlsx
        if not output_path.suffix:
            output_path = output_path.with_suffix('.xlsx')
        elif output_path.suffix != '.xlsx':
            output_path = output_path.with_suffix('.xlsx')
        
        # Tạo workbook mới
        wb = Workbook()
        wb.remove(wb.active)  # Xóa sheet mặc định
        
        # Xử lý từng nhóm và tạo sheet riêng
        sheet_index = 1
        total_rows_merged = 0
        
        for row_3_key, group in groups_by_row3.items():
            # Gộp DataFrame của nhóm này
            merged_df = merge_dataframes(group['dataframes'])
            total_rows_merged += len(merged_df)
            
            # Tìm thời gian sớm nhất và muộn nhất của nhóm này
            group_dates = group['dates']
            earliest_date = min(group_dates) if group_dates else None
            latest_date = max(group_dates) if group_dates else None
            
            # Tạo tên sheet (giới hạn 31 ký tự, Excel limit)
            sheet_name = f"Sheet{sheet_index}"
            if row_3_key:
                # Lấy phần đầu của dòng 3 làm tên sheet
                sheet_name_base = row_3_key.split('|')[0][:30] if '|' in row_3_key else row_3_key[:30]
                # Loại bỏ ký tự không hợp lệ cho tên sheet
                invalid_chars = ['\\', '/', '?', '*', '[', ']', ':']
                for char in invalid_chars:
                    sheet_name_base = sheet_name_base.replace(char, '_')
                sheet_name = sheet_name_base or f"Sheet{sheet_index}"
            
            print(f"\nNhóm {sheet_index} ({sheet_name}):")
            print(f"  - Số file: {len(group['dataframes'])}")
            print(f"  - Tổng dòng đã đọc: {group['total_rows']}")
            print(f"  - Dòng sau khi gộp: {len(merged_df)}")
            if earliest_date and latest_date:
                print(f"  - Thời gian: {earliest_date.strftime('%d/%m/%Y')} - {latest_date.strftime('%d/%m/%Y')}")
            
            # Kiểm tra mất dữ liệu trong nhóm này
            if group['total_rows'] != len(merged_df):
                print(f"  ⚠️  CẢNH BÁO: Có sự khác biệt trong nhóm này!")
            else:
                print(f"  ✓ Không mất dữ liệu")
            
            # Tạo sheet mới
            ws = wb.create_sheet(title=sheet_name)
            
            # Ghi dữ liệu vào sheet
            write_sheet_data(ws, merged_df, group['rows_1_3'], group['rows_5_6'],
                           earliest_date, latest_date, group['original_row_4'],
                           group['source_wb'], group['source_ws'])
            
            sheet_index += 1
        
        # Đóng tất cả workbook nguồn
        for group in groups_by_row3.values():
            if group['source_wb']:
                group['source_wb'].close()
        
        # Lưu file
        wb.save(output_path)
        print(f"\nĐã ghi thành công: {output_path}")
        print(f"Tổng số sheet: {len(groups_by_row3)}")
        print(f"Tổng số dòng sau khi gộp tất cả sheet: {total_rows_merged}")
        
        # Kiểm tra tổng thể
        if total_rows_read != total_rows_merged:
            print(f"⚠️  CẢNH BÁO TỔNG THỂ: Đã đọc {total_rows_read} dòng nhưng sau khi gộp chỉ còn {total_rows_merged} dòng")
        else:
            print("✓ Xác nhận tổng thể: Không mất dữ liệu, số dòng khớp!")
        
        print(f"\nHoàn thành! File đầu ra: {output_path}")
        
    finally:
        # Xóa thư mục tạm
        shutil.rmtree(temp_dir, ignore_errors=True)


def main():
    parser = argparse.ArgumentParser(
        description='Gộp tất cả file Excel từ các file ZIP trong một folder'
    )
    parser.add_argument(
        'input_folder',
        type=str,
        help='Đường dẫn folder chứa các file ZIP'
    )
    parser.add_argument(
        '-o', '--output',
        type=str,
        default='combined_data.xlsx',
        help='Tên file đầu ra (mặc định: combined_data.xlsx)'
    )
    
    args = parser.parse_args()
    
    input_folder = Path(args.input_folder).resolve()
    process_zip_files(input_folder, args.output)


if __name__ == '__main__':
    main()

