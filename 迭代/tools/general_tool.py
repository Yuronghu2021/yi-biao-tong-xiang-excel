# tools/general_tool.py
import os
import io
import zipfile
import pandas as pd
from openpyxl import Workbook # Needed for creating empty sheet if no errors
from datetime import datetime
import logging
import shutil # For rmtree

# Import shared utilities
from tools.utils import is_valid_id_card, split_and_save_excel, get_excel_files_recursive, generate_governance_overview, read_excel_files_for_tool

def process_general_tool_entry(file_path, form_data, app_config):
    """
    Entry point for General Tools processing.
    Handles Excel cutting, ID card validation, and file overview.
    """
    logging.info(f"开始通用工具处理：{form_data.get('tool_name')}")
    
    tool_name = form_data.get('tool_name', '')
    output_dir = app_config['UPLOAD_FOLDER']
    timestamp = datetime.now().strftime("%Y%m%d")
    result = {'total': 0, 'processed': 0, 'output_path': '', 'output_filename': ''}
    original_filename_no_ext = os.path.splitext(os.path.basename(file_path))[0]
    
    temp_extract_dir = None # Initialize for cleanup

    try:
        if tool_name == 'split':
            # Excel Cutting Tool
            chunk_size = int(form_data.get('chunk_size', 1000))
            if not os.path.exists(file_path) or not file_path.lower().endswith(('.xlsx', '.xls')):
                raise ValueError("文件类型不支持Excel切割，请上传.xlsx或.xls文件。")
            
            df = pd.read_excel(file_path)
            total = len(df)
            
            # Use the shared split_and_save_excel utility
            output_file_paths = split_and_save_excel(df, original_filename_no_ext, output_dir, chunk_size, sheet_name_prefix="切割数据")
            
            if not output_file_paths:
                raise ValueError("未生成任何切割后的Excel文件。")

            # Zip all generated files if multiple, or just provide the single file
            if len(output_file_paths) > 1:
                zip_output_filename = f"{original_filename_no_ext}_切割结果_{timestamp}.zip"
                zip_output_path = os.path.join(output_dir, zip_output_filename)
                with zipfile.ZipFile(zip_output_path, 'w', zipfile.ZIP_DEFLATED) as zf:
                    for f_path in output_file_paths:
                        zf.write(f_path, os.path.basename(f_path))
                        os.remove(f_path) # Clean up individual split files
                final_output_path = zip_output_path
                final_output_filename = zip_output_filename
            else:
                final_output_path = output_file_paths[0]
                final_output_filename = os.path.basename(output_file_paths[0])
            
            result = {
                'total': total,
                'processed': total, # All rows are "processed" by splitting
                'output_path': final_output_path,
                'output_filename': final_output_filename
            }
            
        elif tool_name == 'id_validation':
            # ID Card Validation Tool
            id_column_names_str = form_data.get('id_column_names', '身份证号').strip()
            id_column_names = [col.strip() for col in id_column_names_str.split(' ') if col.strip()]

            if not os.path.exists(file_path) or not file_path.lower().endswith(('.xlsx', '.xls')):
                raise ValueError("文件类型不支持身份证校验，请上传.xlsx或.xls文件。")

            df = pd.read_excel(file_path)
            total = len(df)
            
            if not id_column_names:
                raise ValueError("请提供身份证号列名称。")

            # Initialize '错误原因' column
            df['错误原因'] = ''
            
            # Convert ID columns to string type to avoid errors during validation
            for col_name in id_column_names:
                if col_name in df.columns:
                    df[col_name] = df[col_name].astype(str).replace('nan', '')
                else:
                    logging.warning(f"ID校验：列 '{col_name}' 不存在于文件中，跳过此列校验。")
                    continue

                # Check for duplicates across the entire specified column
                if col_name in df.columns:
                    duplicate_ids = df[df.duplicated(subset=[col_name], keep=False)][col_name].unique()
                    for idx, id_val in df[col_name].items():
                        if pd.notna(id_val) and str(id_val).strip() != '':
                            # Basic format and validity check
                            is_valid, error_msg = is_valid_id_card(id_val)
                            if not is_valid:
                                df.loc[idx, '错误原因'] += f"列'{col_name}': 身份证号格式错误: {error_msg}; "
                            
                            # Check for duplication
                            if id_val in duplicate_ids:
                                df.loc[idx, '错误原因'] += f"列'{col_name}': 身份证号重复; "
            
            # Filter correct and error data
            df['错误原因'] = df['错误原因'].fillna('')
            error_mask = df['错误原因'].apply(lambda x: x.strip('; ').strip() != '')
            
            correct_df = df[~error_mask].copy()
            error_df = df[error_mask].copy()
            
            # Remove trailing semicolons from '错误原因'
            error_df['错误原因'] = error_df['错误原因'].apply(lambda x: x.strip('; ').strip())


            # Generate data governance overview (simplified for general tool)
            # For a single file, all_original_dfs_raw can be a list containing just the processed df
            overview_df = generate_governance_overview(df, correct_df, error_df, [df], total)

            output_filename_base = f"{original_filename_no_ext}_身份证校验结果_{timestamp}"
            all_output_files = []

            # Export Correct Data
            correct_output_paths = split_and_save_excel(correct_df.drop(columns=['错误原因'], errors='ignore'), f"{output_filename_base}_正确数据", output_dir, app_config['MAX_ROWS_PER_SHEET'], sheet_name_prefix='正确数据')
            all_output_files.extend(correct_output_paths)
            
            # Export Error Data with additional columns (including error reason)
            if not error_df.empty:
                error_output_paths = split_and_save_excel(error_df, f"{output_filename_base}_错误数据", output_dir, app_config['MAX_ROWS_PER_SHEET'], sheet_name_prefix='错误数据')
                all_output_files.extend(error_output_paths)
            else:
                # Create a dummy empty error file if no errors, for consistent output structure
                dummy_error_df = pd.DataFrame(columns=df.columns.tolist() + ['错误原因'])
                dummy_error_path = os.path.join(output_dir, f"{output_filename_base}_错误数据_Part1.xlsx")
                dummy_error_df.to_excel(dummy_error_path, index=False, sheet_name='错误数据')
                all_output_files.append(dummy_error_path)


            # Export Overview Data
            overview_output_path = os.path.join(output_dir, f"{output_filename_base}_数据治理概览.xlsx")
            overview_df.to_excel(overview_output_path, index=False, sheet_name='数据治理概览')
            all_output_files.append(overview_output_path)

            if not all_output_files:
                raise ValueError("未生成任何输出文件。")

            # Zip all generated excel files
            zip_output_filename = f"{output_filename_base}.zip"
            zip_output_path = os.path.join(output_dir, zip_output_filename)

            with zipfile.ZipFile(zip_output_path, 'w', zipfile.ZIP_DEFLATED) as zf:
                for f_path in all_output_files:
                    zf.write(f_path, os.path.basename(f_path))
                    os.remove(f_path) # Clean up individual files
            
            result = {
                'total': total,
                'processed': len(correct_df),
                'output_path': zip_output_path,
                'output_filename': zip_output_filename
            }
            
        elif tool_name == 'file_overview':
            # File Overview Tool
            if not os.path.exists(file_path):
                raise ValueError("文件不存在。")
            
            overview_data_list = [] # Collect data for the overview table
            
            # Process files using the shared utility function
            # Use 'default' header detection for file overview
            all_dfs_raw, processed_files_info, temp_dir = read_excel_files_for_tool(file_path, app_config, header_detection_mode='default')
            
            for info in processed_files_info:
                file_name = info['file_name']
                relative_path = info['file_path'] # This is actually the relative path from zip root
                sheet_name = info['sheet_name']
                total_rows = info['total_rows'] # This is df.shape[0] after parsing with header

                # To get column names, find the corresponding df in all_dfs_raw
                original_df_for_cols = next((df for df in all_dfs_raw if df['__文件名__'].iloc[0] == file_name and df['__所在sheet__'].iloc[0] == sheet_name), pd.DataFrame())
                column_names = ", ".join(original_df_for_cols.columns.drop(['__文件路径__', '__文件名__', '__所在sheet__', '__原始行号__'], errors='ignore'))


                overview_data_list.append({
                    '文件名称': file_name,
                    '所在路径': relative_path, 
                    'sheet页名称': sheet_name,
                    '数据量(行)': total_rows, # This should be count of non-empty rows for overview. Let's re-calculate.
                    '字段名称': column_names
                })
            
            # Re-calculate non-empty rows for the overview display
            for entry in overview_data_list:
                file_name = entry['文件名称']
                sheet_name = entry['sheet页名称']
                # Find the original dataframe for this specific entry
                original_df = next((df for df in all_dfs_raw if df['__文件名__'].iloc[0] == file_name and df['__所在sheet__'].iloc[0] == sheet_name), pd.DataFrame())
                entry['数据量(行)'] = original_df.dropna(how='all').shape[0]


            # Clean up the temporary extraction directory if it was created
            if temp_dir and os.path.exists(temp_dir):
                shutil.rmtree(temp_dir)
                logging.info(f"Cleaned up temporary extraction directory: {temp_dir}")

            overview_df = pd.DataFrame(overview_data_list)
            
            output_filename = f"{original_filename_no_ext}_文件概览_{timestamp}.xlsx"
            output_path = os.path.join(output_dir, output_filename)
            overview_df.to_excel(output_path, index=False)
            
            result = {
                'total': len(overview_data_list), 
                'processed': len(overview_data_list), # Each entry in overview is a processed item
                'output_path': output_path,
                'output_filename': output_filename
            }
            
        else:
            raise ValueError(f"未知的通用工具: {tool_name}")
            
    except Exception as e:
        logging.error(f"通用工具处理失败: {e}", exc_info=True)
        result['error'] = str(e)
    finally:
        # Clean up temporary extracted directory if it was created during zip processing
        if temp_extract_dir and os.path.exists(temp_extract_dir):
            shutil.rmtree(temp_extract_dir)
            logging.info(f"Cleaned up temporary extraction directory: {temp_extract_dir}")
    
    return result

