# tools/utils.py
import os
import io
import threading
import mysql.connector
from urllib.parse import urlparse
from datetime import datetime
import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import zipfile
import logging
import re
import json # For parsing JSON from DB
from difflib import SequenceMatcher # For string similarity

# Centralized database connection pool (private to utils)
_db_connection = None
_db_lock = threading.Lock()

# 全局变量，用于存储 Flask 应用的配置
# 将在 app.py 中通过 set_app_config 函数设置
_app_config_for_utils = None

def set_app_config_for_utils(config):
    """Sets the Flask application config globally for utils."""
    global _app_config_for_utils
    _app_config_for_utils = config

def get_db_connection():
    """
    Get a database connection from the pool (or create if not exists).
    This function is thread-safe and designed for use across different modules.
    """
    global _db_connection
    global _app_config_for_utils # 确保访问全局变量
    
    if _app_config_for_utils is None:
        logging.error("app_config is not set in utils. Please call set_app_config_for_utils first in app.py.")
        # 如果 app_config 未设置，为了兼容性，可以尝试从环境变量获取，但推荐通过 app.py 设置
        # 如果确保 app.py 会设置，这里可以直接抛出错误
        raise RuntimeError("Application configuration not set for utilities.")

    with _db_lock:
        if _db_connection is None or not _db_connection.is_connected():
            try:
                # 从 _app_config_for_utils 中获取 DATABASE_URI
                db_uri_str = _app_config_for_utils.get('DATABASE_URI', os.getenv('DATABASE_URI'))
                if not db_uri_str:
                    raise ValueError("DATABASE_URI is not configured in app_config or environment variables.")

                db_uri = urlparse(db_uri_str)
                
                _db_connection = mysql.connector.connect(
                    user=db_uri.username,
                    password=db_uri.password,
                    host=db_uri.hostname,
                    port=db_uri.port if db_uri.port else 3306,
                    database=db_uri.path[1:],
                    ssl_disabled=True # 根据您的DB配置调整
                )
            except Exception as e:
                logging.error(f"Failed to establish database connection in utils: {e}", exc_info=True)
                _db_connection = None # Ensure connection is None on failure
                raise # Re-raise the exception to indicate connection failure
        return _db_connection

# 以下 get_system_param 函数保持不变，以防其他模块仍需从数据库获取系统参数
def get_system_param(param_key, default_value=None):
    """
    从 system_params 表中获取系统参数。
    """
    conn = None
    cursor = None
    try:
        conn = get_db_connection() # 使用同一个连接函数
        cursor = conn.cursor()
        cursor.execute("SELECT param_value FROM system_params WHERE param_key = %s", (param_key,))
        result = cursor.fetchone()
        if result:
            return result[0]
        else:
            logging.warning(f"System parameter '{param_key}' not found in database. Using default value: {default_value}")
            return default_value
    except Exception as e:
        logging.error(f"Error fetching system parameter '{param_key}': {e}", exc_info=True)
        return default_value
    finally:
        if cursor:
            cursor.close()
        # 注意：这里不关闭 conn，因为它是由 get_db_connection 管理的连接池连接
        # 连接的关闭由 Flask 的 teardown_appcontext 或应用程序退出时处理


def is_valid_id_card(id_str):
    """
    Improved ID card validation function.
    Validation rules:
    1. Length is 18 or 15 digits.
    2. 18 digits: first 17 are numbers, last can be number or X/x.
    3. 15 digits: all numbers.
    4. Validate birth date.
    5. Checksum (simplified: only checks for valid last character for 18-digit ID).
    """
    id_str = str(id_str).strip().upper() # Convert to uppercase for consistency

    if not id_str:
        return False, "身份证号为空"

    if len(id_str) == 18:
        # 18-digit ID card rules
        if not re.match(r'^\d{17}[\dX]$', id_str):
            return False, "18位身份证号格式错误，前17位需为数字，最后一位为数字或X"
        
        # Extract birth date
        try:
            birth_year = int(id_str[6:10])
            birth_month = int(id_str[10:12])
            birth_day = int(id_str[12:14])
            birth_date = datetime(birth_year, birth_month, birth_day)
            # Check if birth date is within a reasonable range (e.g., not in the future, not too old)
            if birth_date > datetime.now() or birth_year < 1900 or birth_month > 12 or birth_day > 31: 
                return False, "出生日期不合法"
        except ValueError:
            return False, "出生日期格式错误"
        
        # Checksum (simplified: only checks last character, full checksum requires more complex algorithm)
        # This is a very basic check, a full checksum algorithm is more complex.
        check_code = id_str[17]
        if not (check_code.isdigit() or check_code == 'X'):
            return False, "校验码不合法"
            
    elif len(id_str) == 15:
        # 15-digit ID card rules
        if not id_str.isdigit():
            return False, "15位身份证号格式错误，需全为数字"
        
        # Extract birth date (assume 15-digit IDs are from 19xx)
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

    return True, "" # Empty string for no error

def split_and_save_excel(df, base_filename, output_dir, max_rows_per_sheet, sheet_name_prefix="Sheet"):
    """
    Splits a DataFrame into multiple Excel files if it exceeds max_rows_per_sheet,
    and returns a list of paths to the generated files.
    """
    output_files = []
    total_rows = len(df)
    if total_rows == 0:
        return output_files

    num_files = (total_rows + max_rows_per_sheet - 1) // max_rows_per_sheet

    if num_files == 1:
        # No splitting needed, save as a single file
        output_path = os.path.join(output_dir, f"{base_filename}.xlsx")
        df.to_excel(output_path, index=False, sheet_name=sheet_name_prefix)
        output_files.append(output_path)
    else:
        # Split into multiple files
        for i in range(0, total_rows, max_rows_per_sheet):
            chunk_df = df.iloc[i:i+max_rows_per_sheet]
            
            output_path = os.path.join(output_dir, f"{base_filename}_part_{i//max_rows_per_sheet + 1}.xlsx")
            chunk_df.to_excel(output_path, index=False, sheet_name=f"{sheet_name_prefix}_Part{i//max_rows_per_sheet + 1}")
            output_files.append(output_path)
    return output_files

def get_excel_files_recursive(directory):
    """
    Recursively finds all Excel files (.xlsx, .xls) within a directory and its subdirectories.
    Returns a list of tuples: (file_path, relative_path).
    """
    excel_files = []
    for root, _, files in os.walk(directory):
        for file in files:
            if file.lower().endswith(('.xlsx', '.xls')): # Use .lower() for case-insensitivity
                file_path = os.path.join(root, file)
                # Get the path relative to the initial directory for displaying in overview
                relative_path = os.path.relpath(file_path, directory)
                excel_files.append((file_path, relative_path))
    return excel_files

def get_template_fields(template_type, subtype=None):
    """Fetches template fields and required fields from the database."""
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        query = "SELECT fields_json, required_fields_json FROM templates WHERE template_type = %s"
        params = [template_type]
        if subtype:
            query += " AND subtype = %s"
            params.append(subtype)
        else: # For types like resident, family, building that don't always have a subtype in the query
            query += " AND subtype IS NULL" # Ensure we fetch the base template if no subtype specified

        cursor.execute(query, tuple(params))
        template_data = cursor.fetchone()

        if template_data:
            return json.loads(template_data['fields_json']), json.loads(template_data['required_fields_json'])
        return [], []
    except Exception as e:
        logging.error(f"Failed to fetch template fields for {template_type}/{subtype}: {e}")
        return [], []
    finally:
        if cursor:
            cursor.close()

def fetch_administrative_divisions():
    """Fetches administrative division data from the database, including new fields."""
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        # Include new 'grid_manager' and 'remark' fields
        cursor.execute("SELECT parent_code, parent_name, code, name, LENGTH(code) as code_length, sort_order, status, grid_manager, remark FROM administrative_divisions ORDER BY code")
        divisions = cursor.fetchall()
        return divisions
    except Exception as e:
        logging.error(f"Failed to fetch administrative divisions: {e}")
        return []
    finally:
        if cursor:
            cursor.close()

def format_date_column(df, column_name):
    """Attempts to convert a DataFrame column to YYYY-mm-dd date format."""
    if column_name in df.columns:
        # Convert to datetime, coercing errors to NaT (Not a Time)
        df[column_name] = pd.to_datetime(df[column_name], errors='coerce')
        # Format to YYYY-MM-DD, keeping NaT as NaN (which pandas converts to empty in Excel)
        df[column_name] = df[column_name].dt.strftime('%Y-%m-%d').fillna('')
    return df

def normalize_id_field(col_name):
    """Normalizes various ID column names to a standard for mapping."""
    lower_col = str(col_name).lower() # Ensure column name is a string
    if '身份证号' in lower_col or 'id' in lower_col or 'idcard' in lower_col:
        return '身份证号码'
    if '户主身份证' in lower_col or 'headid' in lower_col:
        return '户主身份证号'
    if '户号' in lower_col or 'householdnum' in lower_col:
        return '户号'
    if '室号' in lower_col or 'roomnum' in lower_col:
        return '室号'
    if '房号' in lower_col or 'housenum' in lower_col:
        return '房号'
    return col_name

def generate_governance_overview(processed_df, correct_df, error_df, all_original_dfs_raw, total_combined_rows):
    """
    Generates a data governance overview DataFrame for the output.
    Includes overall stats and per-file/sheet stats.
    all_original_dfs_raw: A list of original DataFrames (before concat) with metadata, for calculating per-sheet/file totals.
    """
    overview_data = []
    total_processed_overall = len(correct_df)
    total_errors_overall = len(error_df)

    # Add overall stats
    overview_data.append({
        '项目': '总计',
        '文件名称': '',
        'sheet页名称': '',
        '数据总条数': total_combined_rows,
        '已治理数量': total_processed_overall,
        '错误数量': total_errors_overall,
        '治理进度': f"{total_processed_overall/total_combined_rows*100:.2f}%" if total_combined_rows > 0 else "0.00%",
        '字段名称': ''
    })

    # Add per-file/sheet stats
    for original_df in all_original_dfs_raw:
        # Get metadata from the first row of the original_df (assuming it was added)
        if not original_df.empty and '__文件名__' in original_df.columns and '__所在sheet__' in original_df.columns:
            file_name = original_df['__文件名__'].iloc[0]
            sheet_name = original_df['__所在sheet__'].iloc[0]
            total_rows_in_sheet = len(original_df) # Use the length of the original df_temp for total_rows_in_sheet

            processed_in_sheet = correct_df[
                (correct_df['__文件名__'] == file_name) & 
                (correct_df['__所在sheet__'] == sheet_name)
            ].shape[0]
            errors_in_sheet = error_df[
                (error_df['__文件名__'] == file_name) & 
                (error_df['__所在sheet__'] == sheet_name)
            ].shape[0]
            
            # Get column names from the original dataframe for this file/sheet
            column_names = ", ".join(original_df.columns.drop(['__文件路径__', '__文件名__', '__所在sheet__', '__原始行号__'], errors='ignore'))

            overview_data.append({
                '项目': f"{file_name} ({sheet_name})",
                '文件名称': file_name,
                'sheet页名称': sheet_name,
                '数据总条数': total_rows_in_sheet,
                '已治理数量': processed_in_sheet,
                '错误数量': errors_in_sheet,
                '治理进度': f"{processed_in_sheet/total_rows_in_sheet*100:.2f}%" if total_rows_in_sheet > 0 else "0.00%",
                '字段名称': column_names
            })
    
    return pd.DataFrame(overview_data)


def read_excel_files_for_tool(file_path, app_config, header_detection_mode='default'):
    """
    Handles reading of Excel files (including from zip archives) and adds metadata.
    Supports different header detection modes.
    Returns a list of DataFrames, each with added metadata columns, and a list of file info.
    """
    all_dfs = []
    processed_files_info = [] # To store file path, name, and sheet for error reporting

    temp_extract_dir = None
    files_to_process = [] # (file_path, relative_path_for_display)

    if file_path.lower().endswith('.zip'):
        try:
            temp_extract_dir = os.path.join(app_config['UPLOAD_FOLDER'], f"temp_zip_{os.path.basename(file_path)}_{datetime.now().strftime('%f')}")
            os.makedirs(temp_extract_dir, exist_ok=True)
            
            with zipfile.ZipFile(file_path, 'r') as zf:
                try:
                    zf.extractall(temp_extract_dir)
                except UnicodeDecodeError:
                    logging.warning(f"Failed to extract zip with default encoding, trying gbk for {file_path}")
                    # If default fails, manually extract with 'gbk'
                    zip_file_obj = zipfile.ZipFile(file_path, 'r') 
                    for member in zip_file_obj.infolist():
                        try:
                            # Attempt to decode filename from raw bytes (cp437 is common default for zip) to gbk
                            member.filename = member.filename.encode('cp437').decode('gbk')
                        except UnicodeDecodeError:
                            # Fallback if gbk also fails, use utf-8 with error replacement
                            member.filename = member.filename.encode('cp437').decode('utf-8', errors='replace')
                            logging.warning(f"Failed to decode zip filename with gbk, using utf-8 replace: {member.filename.encode('cp437')}")
                        zip_file_obj.extract(member, temp_extract_dir)
                    zip_file_obj.close()
            files_to_process = get_excel_files_recursive(temp_extract_dir)
        except Exception as e:
            logging.error(f"Error extracting zip: {e}")
            raise ValueError(f"无法解压压缩包: {e}")
    elif file_path.lower().endswith(('.xlsx', '.xls')):
        files_to_process.append((file_path, os.path.basename(file_path)))
    else:
        raise ValueError("不支持的文件类型。请上传Excel文件或ZIP压缩包。")

    if not files_to_process:
        raise ValueError("上传文件中没有找到有效的Excel文件。")

    for current_file_path, current_relative_path in files_to_process:
        try:
            xls = pd.ExcelFile(current_file_path)
            for sheet_name in xls.sheet_names:
                header_row_idx = 0 # Default to 0 (first row is header)
                
                if header_detection_mode == 'family_tool':
                    df_raw_preview = xls.parse(sheet_name, header=None, nrows=5) # Read first few rows without header for detection
                    if not df_raw_preview.empty:
                        # Heuristic: Find first row with at least 50% non-NA string values as potential header
                        for r_idx in range(min(len(df_raw_preview), 5)): # Check first 5 rows
                            row_data = df_raw_preview.iloc[r_idx].dropna()
                            # If more than half the non-NA values are strings and not empty, it's likely a header row
                            if len(row_data) > 0 and (row_data.apply(lambda x: isinstance(x, str) and str(x).strip() != '').sum() / len(row_data) > 0.5):
                                header_row_idx = r_idx
                                break
                    
                    # Specify dtypes for common ID/household columns during parsing for robustness
                    dtype_spec = {
                        '身份证号': str, '身份证号码': str, '户主身份证号': str, '户主身份证号码': str, 
                        '户号': str, '室号': str, '房号': str, '低保户其他成员身份证号': str
                    }
                    df_temp = xls.parse(sheet_name, header=header_row_idx, dtype=dtype_spec)
                else: # Default mode for other tools
                    df_temp = xls.parse(sheet_name, dtype={col:str for col in ['身份证号', '户主身份证号', '身份证号码']}) # Basic ID cols as string
                
                df_temp.columns = [str(col).strip() for col in df_temp.columns] # Strip whitespace from column names

                # Add metadata columns
                df_temp['__文件路径__'] = current_relative_path 
                df_temp['__文件名__'] = os.path.basename(current_file_path)
                df_temp['__所在sheet__'] = sheet_name
                df_temp['__原始行号__'] = df_temp.index + header_row_idx + 2 # +2 for 0-index and header row
                all_dfs.append(df_temp)
                
                processed_files_info.append({
                    'file_path': current_relative_path,
                    'file_name': os.path.basename(current_file_path),
                    'sheet_name': sheet_name,
                    'total_rows': len(df_temp) # Number of actual data rows
                })
        except Exception as e:
            logging.warning(f"从文件 '{current_file_path}' (sheet '{sheet_name if 'sheet_name' in locals() else 'N/A'}') 读取Excel失败: {e}")

    return all_dfs, processed_files_info, temp_extract_dir # Return temp_extract_dir for cleanup


def generate_excel_template_from_json(template_fields):
    """
    Generates an Excel template (empty file with headers) from a list of field dictionaries.
    The field dictionaries are expected to have a 'name' key.
    Returns a BytesIO object containing the Excel file.
    """
    df_template = pd.DataFrame(columns=[f['name'] for f in template_fields])
    
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_template.to_excel(writer, index=False, sheet_name='数据导入模板')
        
        # Optional: Apply some basic styling for headers (e.g., bold)
        # from openpyxl.styles import Font
        # worksheet = writer.sheets['数据导入模板']
        # header_font = Font(bold=True)
        # for col_idx in range(1, len(df_template.columns) + 1):
        #     worksheet.cell(row=1, column=col_idx).font = header_font
            
    output.seek(0)
    return output
