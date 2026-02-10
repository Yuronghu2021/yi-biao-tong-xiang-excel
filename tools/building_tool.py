# tools/building_tool.py
import os
import io
import zipfile
import pandas as pd
from openpyxl import Workbook
from datetime import datetime
import logging
from difflib import SequenceMatcher
import shutil # For rmtree

# Import shared utilities
from tools.utils import get_db_connection, is_valid_id_card, split_and_save_excel, get_excel_files_recursive, get_template_fields, fetch_administrative_divisions, format_date_column, normalize_id_field, generate_governance_overview, read_excel_files_for_tool

def process_building_tool_entry(file_path, form_data, app_config):
    """
    Entry point for Building Ledger Tool processing.
    Handles data mapping, administrative division checks, required field validation, and duplicate building ID checks.
    """
    logging.info("开始楼栋台账处理...")
    
    output_dir = app_config['UPLOAD_FOLDER']
    timestamp = datetime.now().strftime("%Y%m%d")
    original_filename_no_ext = os.path.splitext(os.path.basename(file_path))[0]

    # Get template fields from database
    template_fields, required_fields = get_template_fields('building')
    building_template_columns = [f['name'] for f in template_fields]
    similarity_threshold = float(form_data.get('similarity_threshold', app_config['SIMILARITY_THRESHOLD']))

    all_dfs_raw = [] # List of original dataframes with metadata, for overview generation
    processed_files_info = [] # Metadata for each processed file/sheet
    temp_extract_dir = None

    try:
        # Read Excel files, including from zip, and add metadata
        # Use 'default' header detection for building tool
        all_dfs_raw, processed_files_info, temp_extract_dir = read_excel_files_for_tool(file_path, app_config, header_detection_mode='default')
        
        # Combine all dataframes for processing
        df_combined = pd.concat(all_dfs_raw, ignore_index=True)
        total_combined_rows = len(df_combined)

        processed_df = pd.DataFrame(columns=building_template_columns + ['__文件路径__', '__文件名__', '__所在sheet__', '__原始行号__'])
        
        # Copy metadata columns
        for meta_col in ['__文件路径__', '__文件名__', '__所在sheet__', '__原始行号__']:
            if meta_col in df_combined.columns:
                processed_df[meta_col] = df_combined[meta_col]

        processed_df['错误原因'] = '' # Initialize error reason column

        # 1. Field mapping
        for col in building_template_columns:
            if col in df_combined.columns:
                processed_df[col] = df_combined[col]
            else:
                best_match = None
                max_sim = 0
                for uploaded_col in df_combined.columns:
                    sim = SequenceMatcher(None, col.lower(), str(uploaded_col).lower()).ratio()
                    if sim > max_sim: 
                        max_sim = sim
                        best_match = uploaded_col
                
                if best_match and max_sim >= app_config['SIMILARITY_THRESHOLD']: 
                    processed_df[col] = df_combined[best_match]
                    logging.info(f"将模板列 '{col}' 映射到上传列 '{best_match}' (相似度 {max_sim:.2f})")
                else:
                    processed_df[col] = pd.NA # If no good match, fill with NA
        
        # 2. Required fields validation
        for field in required_fields:
            if field in processed_df.columns:
                is_empty = processed_df[field].isna() | (processed_df[field].astype(str).str.strip() == '')
                processed_df.loc[is_empty, '错误原因'] += f"'{field}'为必填字段不能为空; "
            else:
                processed_df['错误原因'] += f"缺少必填列: '{field}'; "
        
        # 3. Administrative Division Code Item Validation
        all_admin_divisions = fetch_administrative_divisions() # Get admin divisions from DB
        
        division_map_by_name_and_len = {}
        for div in all_admin_divisions:
            if div['code_length'] not in division_map_by_name_and_len:
                division_map_by_name_and_len[div['code_length']] = {}
            division_map_by_name_and_len[div['code_length']][div['name']] = div['code']

        # Add recommendation columns if they don't exist
        for col_suffix in ['区/县_推荐值', '街道/乡镇_推荐值', '社区/村_推荐值']:
            if col_suffix not in processed_df.columns:
                processed_df[col_suffix] = '' 

        for idx, row in processed_df.iterrows():
            for col_name, code_len in [('区/县', 6), ('街道/乡镇', 9), ('社区/村', 12)]:
                if col_name in row and pd.notna(row[col_name]) and str(row[col_name]).strip() != '': 
                    current_value = str(row[col_name]).strip() 
                    recommended_value = ''
                    if code_len in division_map_by_name_and_len:
                        if current_value in division_map_by_name_and_len[code_len]:
                            recommended_value = current_value
                        else:
                            best_match = None
                            max_sim = 0 
                            for name in division_map_by_name_and_len[code_len]:
                                sim = SequenceMatcher(None, current_value.lower(), name.lower()).ratio()
                                if sim > max_sim:
                                    max_sim = sim
                                    best_match = name
                            if best_match:
                                recommended_value = best_match
                                if max_sim < similarity_threshold:
                                    processed_df.loc[idx, '错误原因'] += f"'{col_name}':'{current_value}'不完全匹配，推荐:'{best_match}'(相似度{max_sim:.2f}); "
                            else:
                                processed_df.loc[idx, '错误原因'] += f"'{col_name}':'{current_value}'不符合代码项; "
                        processed_df.loc[idx, f"{col_name}_推荐值"] = recommended_value
                    else:
                        processed_df.loc[idx, '错误原因'] += f"'{col_name}':'{current_value}'无法进行代码项校验 (无{code_len}位编码数据); "
                        processed_df.loc[idx, f"{col_name}_推荐值"] = ''
                elif f"{col_name}_推荐值" in processed_df.columns:
                    processed_df.loc[idx, f"{col_name}_推荐值"] = ''


        # 4. Check for duplicate building IDs
        if '楼栋编号' in processed_df.columns:
            # Check for duplicates only among non-empty building IDs
            duplicate_building_ids_mask = processed_df[processed_df['楼栋编号'].fillna('') != ''].duplicated(subset=['楼栋编号'], keep=False)
            for idx, is_duplicate in duplicate_building_ids_mask.items():
                if is_duplicate:
                    building_id = processed_df.loc[idx, '楼栋编号']
                    processed_df.loc[idx, '错误原因'] += f"楼栋编号 '{building_id}' 重复; "


        # Filter correct and error data
        processed_df['错误原因'] = processed_df['错误原因'].fillna('')
        error_mask = processed_df['错误原因'].apply(lambda x: x.strip('; ').strip() != '')
        
        correct_df = processed_df[~error_mask].copy()
        error_df = processed_df[error_mask].copy()
        
        # Remove trailing semicolons from '错误原因'
        error_df['错误原因'] = error_df['错误原因'].apply(lambda x: x.strip('; ').strip())

        # Generate data governance overview
        overview_df = generate_governance_overview(processed_df, correct_df, error_df, all_dfs_raw, total_combined_rows)

        output_base_name = f"{original_filename_no_ext}_楼栋台账治理结果_{timestamp}"
        
        all_output_files = []

        # Export Correct Data
        correct_output_paths = split_and_save_excel(correct_df.drop(columns=['__文件路径__', '__文件名__', '__所在sheet__', '__原始行号__', '错误原因'], errors='ignore'), 
                                                    f"{output_base_name}_正确数据", output_dir, app_config['MAX_ROWS_PER_SHEET'], sheet_name_prefix='正确数据')
        all_output_files.extend(correct_output_paths)
        
        # Export Error Data with additional columns
        if not error_df.empty:
            error_output_paths = split_and_save_excel(error_df, f"{output_base_name}_错误数据", output_dir, app_config['MAX_ROWS_PER_SHEET'], sheet_name_prefix='错误数据')
            all_output_files.extend(error_output_paths)
        else:
            dummy_error_df = pd.DataFrame(columns=[col for col in processed_df.columns if not col.startswith('__')] + ['错误原因'])
            dummy_error_path = os.path.join(output_dir, f"{output_base_name}_错误数据_Part1.xlsx")
            dummy_error_df.to_excel(dummy_error_path, index=False, sheet_name='错误数据')
            all_output_files.append(dummy_error_path)


        # Export Overview Data
        overview_output_path = os.path.join(output_dir, f"{output_base_name}_数据治理概览.xlsx")
        overview_df.to_excel(overview_output_path, index=False, sheet_name='数据治理概览')
        all_output_files.append(overview_output_path)


        if not all_output_files:
            raise ValueError("未生成任何输出文件。")

        # Zip all generated excel files
        zip_output_filename = f"{output_base_name}.zip"
        zip_output_path = os.path.join(output_dir, zip_output_filename)

        with zipfile.ZipFile(zip_output_path, 'w', zipfile.ZIP_DEFLATED) as zf:
            for f_path in all_output_files:
                zf.write(f_path, os.path.basename(f_path))
                os.remove(f_path) # Clean up individual files after zipping

        result = {
            'total': total_combined_rows,
            'processed': len(correct_df),
            'output_path': zip_output_path,
            'output_filename': zip_output_filename
        }
        
    except Exception as e:
        logging.error(f"楼栋台账处理失败: {e}", exc_info=True)
        result = {'error': str(e)}
    finally:
        # Clean up temporary extracted directory if it was created
        if temp_extract_dir and os.path.exists(temp_extract_dir):
            shutil.rmtree(temp_extract_dir)
            logging.info(f"Cleaned up temporary extraction directory: {temp_extract_dir}")
    
    return result

