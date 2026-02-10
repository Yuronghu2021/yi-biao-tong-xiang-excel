# tools/excel_helpers.py
import pandas as pd
import io
import re
import zipfile
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from difflib import SequenceMatcher
import logging

def is_valid_id_card(id_str):
    """
    增强的身份证号校验函数。
    校验规则：
    1. 长度为18或15位数字。
    2. 18位：前17位为数字，最后一位可以是数字或X/x。
    3. 15位：全部为数字。
    4. 校验出生日期是否合法。
    5. 简化校验码（仅检查18位身份证的最后一位是否为数字或X）。

    Args:
        id_str (str): 待校验的身份证号字符串。

    Returns:
        tuple: (bool: 是否有效, str: 错误信息，如果有效则为空字符串)。
    """
    id_str = str(id_str).strip().upper() 

    if not id_str:
        return False, "身份证号为空"

    if len(id_str) == 18:
        # 18位身份证号规则
        if not re.match(r'^\d{17}[\dX]$', id_str):
            return False, "18位身份证号格式错误，前17位需为数字，最后一位为数字或X"
        
        # 提取出生日期
        try:
            birth_year = int(id_str[6:10])
            birth_month = int(id_str[10:12])
            birth_day = int(id_str[12:14])
            birth_date = datetime(birth_year, birth_month, birth_day)
            # 检查出生日期是否在一个合理的范围（例如，不未来，不过于久远）
            if birth_date > datetime.now() or birth_year < 1900 or birth_month > 12 or birth_day > 31: 
                return False, "出生日期不合法"
        except ValueError:
            return False, "出生日期格式错误"
        
        # 校验码（简化：仅检查最后一位是否合法，完整校验码需要更复杂的算法）
        check_code = id_str[17]
        if not (check_code.isdigit() or check_code == 'X'):
            return False, "校验码不合法"
            
    elif len(id_str) == 15:
        # 15位身份证号规则
        if not id_str.isdigit():
            return False, "15位身份证号格式错误，需全为数字"
        
        # 提取出生日期（假设15位身份证是19xx年出生）
        try:
            birth_year = int("19" + id_str[6:8]) 
            birth_month = int(id_str[8:10])
            birth_day = int(id_str[10:12])
            birth_date = datetime(birth_year, birth_month, birth_day)
            if birth_date > datetime.now() or birth_year < 1900 or birth_month > 12 or birth_day > 31:
                return False, "出生日期不合法"
        except ValueError:
            return False, "出生日期格式错误"
            
    else:
        return False, "身份证号长度不正确，应为15或18位"

    return True, "" # 无错误信息

def split_and_save_excel(df, base_filename, output_dir, max_rows_per_sheet, sheet_name_prefix="Sheet"):
    """
    将DataFrame分割为多个Excel文件（如果行数超过限制），并返回生成的文件路径列表。
    
    Args:
        df (pandas.DataFrame): 待分割的DataFrame。
        base_filename (str): 输出文件基础名称。
        output_dir (str): 输出文件目录。
        max_rows_per_sheet (int): 每个Excel文件（或Sheet）的最大行数。
        sheet_name_prefix (str, optional): Sheet名称前缀. Defaults to "Sheet".

    Returns:
        list: 生成的Excel文件路径列表。
    """
    output_files = []
    total_rows = len(df)
    if total_rows == 0:
        # 如果DataFrame为空，仍然创建一个空文件以表示“正确数据”或“错误数据”为空的情况
        output_path = os.path.join(output_dir, f"{base_filename}.xlsx")
        # 创建一个空的Excel文件，确保Sheet存在
        wb = Workbook()
        wb.active.title = sheet_name_prefix
        wb.save(output_path)
        output_files.append(output_path)
        return output_files


    num_files = (total_rows + max_rows_per_sheet - 1) // max_rows_per_sheet

    if num_files == 1:
        # 无需分割，保存为单个文件
        output_path = os.path.join(output_dir, f"{base_filename}.xlsx")
        df.to_excel(output_path, index=False, sheet_name=sheet_name_prefix)
        output_files.append(output_path)
    else:
        # 分割为多个文件
        for i in range(0, total_rows, max_rows_per_sheet):
            chunk_df = df.iloc[i:i+max_rows_per_sheet]
            
            output_path = os.path.join(output_dir, f"{base_filename}_part_{i//max_rows_per_sheet + 1}.xlsx")
            chunk_df.to_excel(output_path, index=False, sheet_name=f"{sheet_name_prefix}_Part{i//max_rows_per_sheet + 1}")
            output_files.append(output_path)
    return output_files

def parse_excel_file(file_content_stream, original_filename, file_path_in_zip=None):
    """
    解析Excel文件，读取所有sheet页的数据，并返回DataFrame列表和概览信息。
    
    Args:
        file_content_stream (io.BytesIO): Excel文件的字节流。
        original_filename (str): 文件的原始名称。
        file_path_in_zip (str, optional): 如果是压缩包内的文件，表示其在压缩包内的路径。
                                         Defaults to None (表示是独立文件)。

    Returns:
        tuple: (list: DataFrame列表, list: 包含每个Sheet概览信息的列表)。
    """
    all_dfs = []
    sheets_overview = []
    
    try:
        xls = pd.ExcelFile(file_content_stream)
        
        for sheet_name in xls.sheet_names:
            try:
                # Read all columns as string to prevent implicit type conversion issues,
                # especially for IDs which might be read as numbers and lose leading zeros.
                df = xls.parse(sheet_name, dtype=str) 
                
                # Check for empty rows and columns to get actual data bounds
                df_cleaned = df.dropna(how='all') # Drop rows that are entirely NaN
                non_empty_rows = df_cleaned.shape[0]

                # If there are no data rows (only headers or empty sheet), shape[0] would be 0
                # We still want to show the sheet even if it's empty of data
                if non_empty_rows == 0 and not df.empty:
                    # If DataFrame is not empty but all rows are NaN, it means only headers might exist.
                    # Consider the header row as 1 "data" row for overview purposes if there are columns.
                    if not df.columns.empty:
                         non_empty_rows = 1 # At least header row
                
                # Ensure column names are not None
                columns_list = [col if col is not None else f"Unnamed Column {i}" for i, col in enumerate(df.columns)]
                column_names_str = ", ".join(columns_list)
                
                sheets_overview.append({
                    '文件名称': original_filename,
                    '所在路径': file_path_in_zip if file_path_in_zip else original_filename,
                    'sheet页名称': sheet_name,
                    '数据量(行)': non_empty_rows,
                    '字段名称': column_names_str,
                    '原始文件行号偏移': 0, # For single sheet, this is the start row
                })
                all_dfs.append(df)
            except Exception as e:
                logging.warning(f"读取Excel文件 '{original_filename}' 的 '{sheet_name}' 页失败: {e}")
                sheets_overview.append({
                    '文件名称': original_filename,
                    '所在路径': file_path_in_zip if file_path_in_zip else original_filename,
                    'sheet页名称': sheet_name,
                    '数据量(行)': 0,
                    '字段名称': f"读取失败: {e}",
                    '原始文件行号偏移': 0,
                })
        return all_dfs, sheets_overview
    except Exception as e:
        logging.error(f"无法解析Excel文件 '{original_filename}': {e}")
        return [], []

def process_file_for_overview(file_path, upload_folder):
    """
    处理上传文件（单个Excel或ZIP），生成文件概览数据。
    
    Args:
        file_path (str): 上传文件的完整路径。
        upload_folder (str): 上传文件存储目录。

    Returns:
        tuple: (list: 包含所有Sheet概览信息的列表, str: 输出Excel的路径)。
    """
    overview_data = []
    
    if file_path.endswith('.zip'):
        try:
            # 尝试多种编码来打开ZIP文件，提高兼容性
            zip_file_obj = None
            try:
                zip_file_obj = zipfile.ZipFile(file_path, 'r', encoding='utf-8')
            except Exception as e_utf8:
                logging.warning(f"尝试以UTF-8编码打开ZIP文件失败，尝试GBK编码: {e_utf8}")
                zip_file_obj = zipfile.ZipFile(file_path, 'r', encoding='gbk')

            with zip_file_obj as zf:
                # 遍历ZIP文件中的所有文件
                for info in zf.infolist():
                    if info.is_dir():
                        continue
                    
                    # info.filename 已经根据 ZipFile 构造时的 encoding 参数进行解码
                    display_name = info.filename 
                    # 确保是 Excel 文件
                    if display_name.lower().endswith(('.xlsx', '.xls')):
                        with zf.open(display_name) as excel_file_in_zip:
                            # 将文件内容读入 BytesIO，以便 pandas 可以seek
                            excel_content_stream = io.BytesIO(excel_file_in_zip.read())
                            dfs, sheets_ov = parse_excel_file(excel_content_stream, os.path.basename(display_name), display_name)
                            overview_data.extend(sheets_ov)
        except zipfile.BadZipFile as e:
            logging.error(f"ZIP文件损坏: {e}")
            raise ValueError(f"无法打开压缩包，文件可能已损坏或格式不正确: {e}")
        except Exception as e:
            logging.error(f"处理ZIP文件 {file_path} 时发生错误: {e}")
            raise ValueError(f"处理压缩包时发生错误: {e}")

    elif file_path.lower().endswith(('.xlsx', '.xls')):
        try:
            with open(file_path, 'rb') as f:
                excel_content_stream = io.BytesIO(f.read())
            dfs, sheets_ov = parse_excel_file(excel_content_stream, os.path.basename(file_path), os.path.basename(file_path))
            overview_data.extend(sheets_ov)
        except Exception as e:
            logging.error(f"读取Excel文件 {file_path} 失败: {e}")
            raise ValueError(f"读取Excel文件失败: {e}")
    else:
        raise ValueError("不支持的文件类型。请上传Excel文件或ZIP压缩包。")

    # 生成概览Excel文件
    overview_df = pd.DataFrame(overview_data)
    # Ensure column order matches requirements for output
    overview_df = overview_df[['文件名称', '所在路径', 'sheet页名称', '数据量(行)', '字段名称']]

    timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
    original_filename_no_ext = os.path.splitext(os.path.basename(file_path))[0]
    output_filename = f"{original_filename_no_ext}_文件概览_{timestamp}.xlsx"
    output_path = os.path.join(upload_folder, output_filename)
    overview_df.to_excel(output_path, index=False)
    
    return overview_data, output_path

def create_governance_overview_sheet(processed_count, error_count, overview_data_list):
    """
    创建数据治理概览DataFrame。
    
    Args:
        processed_count (int): 已治理数据的条数。
        error_count (int): 错误数据的条数。
        overview_data_list (list): 从文件概览获取的原始文件/sheet概览数据。

    Returns:
        pandas.DataFrame: 包含治理概览信息和文件概览信息的DataFrame。
    """
    total_original_rows = sum([item['数据量(行)'] for item in overview_data_list])

    governance_summary = {
        '统计项': ['原始数据总行数', '已治理数据行数', '错误数据行数', '治理成功率'],
        '数量': [
            total_original_rows, 
            processed_count, 
            error_count, 
            f"{(processed_count / total_original_rows * 100):.2f}%" if total_original_rows > 0 else "0.00%"
        ]
    }
    summary_df = pd.DataFrame(governance_summary)
    
    # 转换为DataFrame，如果 overview_data_list 为空，则创建一个空DataFrame
    file_overview_df = pd.DataFrame(overview_data_list)
    if not file_overview_df.empty:
        # Reorder columns to ensure consistency
        file_overview_df = file_overview_df[['文件名称', '所在路径', 'sheet页名称', '数据量(行)', '字段名称']]

    # Concatenate summary and file overview
    # Use empty line separation if both parts exist
    if not summary_df.empty and not file_overview_df.empty:
        return pd.concat([summary_df, pd.DataFrame([['', ''], ['文件概览', '']]), file_overview_df], ignore_index=True)
    elif not summary_df.empty:
        return summary_df
    elif not file_overview_df.empty:
        # Add a title if only file overview is present
        return pd.concat([pd.DataFrame([['文件概览', '']]), file_overview_df], ignore_index=True)
    else:
        return pd.DataFrame([['无数据', '']]) # Return a minimal DataFrame for empty case


def map_columns_to_template(df, template_fields_info):
    """
    根据模板字段信息映射DataFrame的列名，并进行数据类型转换。
    
    Args:
        df (pandas.DataFrame): 原始DataFrame。
        template_fields_info (list): 模板字段定义列表，来自数据库。

    Returns:
        pandas.DataFrame: 映射并处理后的DataFrame。
    """
    mapped_df = pd.DataFrame()
    for field_def in template_fields_info:
        template_field_name = field_def['field_name']
        possible_mappings = [template_field_name] + field_def['possible_mappings'] if field_def['possible_mappings'] else [template_field_name]
        
        found_col = None
        for mapping in possible_mappings:
            if mapping in df.columns:
                found_col = mapping
                break
            # Try fuzzy matching for column names if exact match fails
            for col_in_df in df.columns:
                if SequenceMatcher(None, mapping.lower(), col_in_df.lower()).ratio() > 0.8: # Threshold for fuzzy match
                    found_col = col_in_df
                    logging.info(f"模糊匹配到列名：模板字段'{template_field_name}' 映射到上传列 '{found_col}'")
                    break
            if found_col:
                break
        
        if found_col:
            # Type conversion
            if field_def['data_type'] == 'NUMBER':
                mapped_df[template_field_name] = pd.to_numeric(df[found_col], errors='coerce')
            elif field_def['data_type'] == 'DATE':
                # Convert dates to YYYY-MM-DD format
                try:
                    mapped_df[template_field_name] = pd.to_datetime(df[found_col], errors='coerce').dt.strftime('%Y-%m-%d')
                except Exception:
                    mapped_df[template_field_name] = df[found_col].astype(str) # Fallback to string if date conversion fails
            else: # STRING or other
                mapped_df[template_field_name] = df[found_col].astype(str)
        else:
            mapped_df[template_field_name] = pd.NA # Column not found, fill with NA

    # Add any original columns not in template to the end, for error reporting context
    original_cols_not_in_template = [col for col in df.columns if col not in mapped_df.columns]
    for col in original_cols_not_in_template:
        mapped_df[col] = df[col].astype(str) # Keep original data as string

    return mapped_df

def add_error_details_columns(df):
    """
    为错误数据DataFrame添加所属文件路径、文件名和所在行数列。
    
    Args:
        df (pandas.DataFrame): 待处理的DataFrame。

    Returns:
        pandas.DataFrame: 添加了错误详情列的DataFrame。
    """
    if '所属文件路径' not in df.columns:
        df['所属文件路径'] = ''
    if '文件名' not in df.columns:
        df['文件名'] = ''
    if '所在行数' not in df.columns:
        df['所在行数'] = ''
    return df

def validate_and_collect_errors(df, template_fields, admin_divisions_map_by_len, similarity_threshold, admin_division_prefix=None):
    """
    根据模板字段定义校验DataFrame，收集错误信息，并生成推荐值。
    
    Args:
        df (pandas.DataFrame): 待校验的DataFrame。
        template_fields (list): 模板字段定义列表。
        admin_divisions_map_by_len (dict): 行政区划字典 (按长度分类)。
        similarity_threshold (float): 相似度阈值。
        admin_division_prefix (str, optional): 行政区划前缀过滤。

    Returns:
        pandas.DataFrame: 带有错误原因和推荐值的DataFrame。
    """
    df_processed = df.copy()
    df_processed['错误原因'] = '' # Initialize error column
    
    # Pre-populate recommendation columns for admin divisions
    for field in template_fields:
        if field['validation_type'] == 'ADMIN_DIVISION':
            if f"{field['field_name']}_推荐值" not in df_processed.columns:
                df_processed[f"{field['field_name']}_推荐值"] = ''

    # Filter admin divisions by prefix if provided
    filtered_admin_divisions_map = {}
    if admin_division_prefix and len(admin_division_prefix) == 6 and admin_division_prefix.isdigit():
        for length, divisions_by_name in admin_divisions_map_by_len.items():
            filtered_admin_divisions_map[length] = {
                name: code for name, code in divisions_by_name.items() if code.startswith(admin_division_prefix)
            }
        if all(not val for val in filtered_admin_divisions_map.values()): # If filtering resulted in empty maps
            logging.warning(f"未找到以 '{admin_division_prefix}' 开头的行政区划数据，将使用全部数据进行匹配。")
            filtered_admin_divisions_map = admin_divisions_map_by_len
    else:
        filtered_admin_divisions_map = admin_divisions_map_by_len

    # Iterate through rows and apply validations
    for idx, row in df_processed.iterrows():
        current_errors = []
        for field_def in template_fields:
            field_name = field_def['field_name']
            is_required = field_def['is_required']
            validation_type = field_def['validation_type']
            data_type = field_def['data_type']
            
            field_value = row.get(field_name)
            # Ensure field_value is treated as string for validation, handle NaN/None
            processed_value = str(field_value).strip() if pd.notna(field_value) else ''

            # 1. 必填字段校验
            if is_required and not processed_value:
                current_errors.append(f"'{field_name}'为必填字段不能为空")

            # 2. 身份证号校验
            if validation_type == 'ID_CARD' and processed_value:
                is_valid, error_msg = is_valid_id_card(processed_value)
                if not is_valid:
                    current_errors.append(f"'{field_name}'身份证号格式错误: {error_msg}")

            # 3. 行政区划代码项校验及推荐
            if validation_type == 'ADMIN_DIVISION' and processed_value:
                code_len = None
                if field_name == '区/县':
                    code_len = 6
                elif field_name == '街道/乡镇':
                    code_len = 9
                elif field_name == '社区/村':
                    code_len = 12

                if code_len and code_len in filtered_admin_divisions_map:
                    divisions_by_name = filtered_admin_divisions_map[code_len]
                    
                    if processed_value in divisions_by_name:
                        # Exact match
                        df_processed.loc[idx, f"{field_name}_推荐值"] = processed_value
                    else:
                        # Fuzzy match for recommendation
                        best_match = None
                        max_sim = 0.0
                        for name_in_db in divisions_by_name.keys():
                            sim = SequenceMatcher(None, processed_value.lower(), name_in_db.lower()).ratio()
                            if sim > max_sim:
                                max_sim = sim
                                best_match = name_in_db
                        
                        if best_match and max_sim >= similarity_threshold:
                            df_processed.loc[idx, f"{field_name}_推荐值"] = best_match
                            if max_sim < 1.0: # Not an exact match, report as error
                                current_errors.append(f"'{field_name}'‘{processed_value}’不完全匹配，推荐‘{best_match}’(相似度{max_sim:.2f})")
                        else:
                            current_errors.append(f"'{field_name}'‘{processed_value}’不符合代码项")
                            df_processed.loc[idx, f"{field_name}_推荐值"] = '' # No good recommendation
                else:
                    current_errors.append(f"'{field_name}'‘{processed_value}’无法进行代码项校验 (无{code_len}位编码数据或未配置)")
                    df_processed.loc[idx, f"{field_name}_推荐值"] = ''

            # 4. 日期格式校验和调整 (针对通用高频台账)
            if data_type == 'DATE' and processed_value:
                try:
                    # Attempt to parse to datetime
                    dt_obj = pd.to_datetime(processed_value)
                    # Convert back to YYYY-MM-DD string
                    df_processed.loc[idx, field_name] = dt_obj.strftime('%Y-%m-%d')
                except Exception:
                    current_errors.append(f"'{field_name}'日期格式错误，无法转换为YYYY-MM-DD格式")
                    df_processed.loc[idx, field_name] = processed_value # Keep original if error


        if current_errors:
            df_processed.loc[idx, '错误原因'] = "; ".join(current_errors) + ";"
            
    return df_processed
