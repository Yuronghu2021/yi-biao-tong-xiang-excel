# tools/common_tool.py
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

def process_common_tool_entry(file_path, form_data, app_config):
    """
    Entry point for High-Frequency (Common) Ledger Tool processing.
    Handles data mapping, ID validation, administrative division checks, date formatting,
    and specific logic for subtypes like low-income family merge.
    """
    logging.info("开始高频台账处理...")
    
    output_dir = app_config['UPLOAD_FOLDER']
    timestamp = datetime.now().strftime("%Y%m%d")
    original_filename_no_ext = os.path.splitext(os.path.basename(file_path))[0]
    
    common_sub_type = form_data.get('common_sub_type') # First level subtype

    # Get template fields from database based on common_sub_type
    template_fields, required_fields = get_template_fields('high_freq', common_sub_type)
    common_template_columns = [f['name'] for f in template_fields]

    all_dfs_raw = [] # List of original dataframes with metadata, for overview generation
    processed_files_info = [] # Metadata for each processed file/sheet
    temp_extract_dir = None

    try:
        # Read Excel files, including from zip, and add metadata
        # Use 'default' header detection for common tool
        all_dfs_raw, processed_files_info, temp_extract_dir = read_excel_files_for_tool(file_path, app_config, header_detection_mode='default')
        
        # Combine all dataframes for processing
        df_combined = pd.concat(all_dfs_raw, ignore_index=True)
        total_combined_rows = len(df_combined)
        
        processed_df = pd.DataFrame(columns=common_template_columns + ['__文件路径__', '__文件名__', '__所在sheet__', '__原始行号__'])
        
        # Copy metadata columns
        for meta_col in ['__文件路径__', '__文件名__', '__所在sheet__', '__原始行号__']:
            if meta_col in df_combined.columns:
                processed_df[meta_col] = df_combined[meta_col]

        processed_df['错误原因'] = '' # Initialize error reason column

        # 1. Field mapping and extraction
        for template_field in template_fields:
            template_col_name = template_field['name']
            matched_col = None
            
            if template_col_name in df_combined.columns: # Prioritize exact match
                matched_col = template_col_name
            else: # Try to find a normalized match for ID-like fields or similar
                normalized_template_col = normalize_id_field(template_col_name)
                for uploaded_col in df_combined.columns:
                    if normalize_id_field(str(uploaded_col)) == normalized_template_col:
                        matched_col = uploaded_col
                        break

            if matched_col:
                # Handle merged cells for '户号', '室号', '房号'
                if normalize_id_field(template_col_name) in ['户号', '室号', '房号'] and matched_col in df_combined.columns:
                     processed_df[template_col_name] = df_combined[matched_col].fillna(method='ffill')
                else:
                     processed_df[template_col_name] = df_combined[matched_col]
            else:
                processed_df[template_col_name] = pd.NA

        # --- Specific logic for 'low_income_family_merge' ---
        if common_sub_type == 'low_income_family_merge':
            logging.info("执行低保家庭数据合并处理逻辑...")
            
            member_name_col = '其他成员名'
            member_id_col = '低保户其他成员身份证号'
            relationship_col = '与低保户主关系（需要和低保户成员的身份证号，按顺序一一对应）'
            household_head_id_col = '户主身份证号码'

            # Ensure these columns exist, add if missing
            for col_name in [member_name_col, member_id_col, relationship_col, household_head_id_col]:
                if col_name not in processed_df.columns:
                    processed_df[col_name] = pd.NA
                    logging.warning(f"低保家庭合并：缺少列 '{col_name}'，已添加为空列。")
            
            # Fill NaN values in the household head ID column (important for grouping)
            processed_df[household_head_id_col] = processed_df[household_head_id_col].fillna('')
            
            # Group by file, sheet, and household head ID for merging
            grouped = processed_df.groupby(['__文件路径__', '__所在sheet__', household_head_id_col], dropna=False)
            merged_records = []

            for group_keys, group in grouped:
                file_path_key, sheet_name_key, head_id_key = group_keys
                
                # Get the first valid row from the group to be the base for the merged record
                # We need to preserve original metadata for error reporting
                first_row_original = group.sort_values(by='__原始行号__').iloc[0].copy()

                member_names_list = []
                member_ids_list = []
                relationships_list = []

                for _, row_item in group.iterrows():
                    is_household_head_entry = False
                    # Check if this row represents the household head within this group
                    if pd.notna(row_item.get(household_head_id_col)) and pd.notna(row_item.get(member_id_col)):
                        if str(row_item[household_head_id_col]).strip() == str(row_item[member_id_col]).strip():
                            is_household_head_entry = True

                    if not is_household_head_entry: # Only append if it's a non-head member
                        if pd.notna(row_item.get(member_name_col)) and str(row_item.get(member_name_col)).strip() != '':
                            member_names_list.append(str(row_item[member_name_col]).strip())
                        if pd.notna(row_item.get(member_id_col)) and str(row_item.get(member_id_col)).strip() != '':
                            member_ids_list.append(str(row_item[member_id_col]).strip())
                        if pd.notna(row_item.get(relationship_col)) and str(row_item.get(relationship_col)).strip() != '':
                            relationships_list.append(str(row_item[relationship_col]).strip())

                merged_row_data = first_row_original.to_dict()

                # Overwrite concatenated columns
                merged_row_data[member_name_col] = ','.join(member_names_list)
                merged_row_data[member_id_col] = ','.join(member_ids_list)
                merged_row_data[relationship_col] = ','.join(relationships_list)
                
                merged_records.append(merged_row_data)
            
            processed_df = pd.DataFrame(merged_records) # processed_df is now the merged DataFrame


        # --- End of specific logic for 'low_income_family_merge' ---


        # Universal Validation Rules for High-Frequency Ledgers:

        # 2. ID card validation and formatting
        # Iterate over all template fields to find ID columns
        for field in template_fields:
            if '身份证' in field['name'] or 'idcard' in field.get('type', '').lower():
                col_name = field['name']
                if col_name in processed_df.columns:
                    processed_df[col_name] = processed_df[col_name].fillna('') 
                    for idx, id_val in processed_df[col_name].items():
                        error_entry = ''
                        if pd.notna(id_val) and str(id_val).strip() != '': 
                            is_valid, error_msg = is_valid_id_card(id_val)
                            if not is_valid:
                                error_entry += f"列'{col_name}': 身份证号格式错误: {error_msg}; "
                        else:
                            # If it's a required ID column, this will be caught by required field validation
                            pass 
                        
                        if error_entry:
                            processed_df.loc[idx, '错误原因'] += error_entry

        # 3. Administrative Division Code Item Validation (if applicable based on template fields)
        admin_division_cols_in_template = [f['name'] for f in template_fields if f['name'] in ['区/县', '街道/乡镇', '社区/村']]
        has_admin_cols = any(col in processed_df.columns for col in admin_division_cols_in_template)

        if has_admin_cols:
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
                                    # Only add error if similarity is below the configured threshold for high freq
                                    if max_sim < app_config['SIMILARITY_THRESHOLD']: 
                                        processed_df.loc[idx, '错误原因'] += f"'{col_name}':'{current_value}'不完全匹配，推荐:'{best_match}'(相似度{max_sim:.2f}); "
                                else:
                                    processed_df.loc[idx, '错误原因'] += f"'{col_name}':'{current_value}'不符合代码项; "
                            processed_df.loc[idx, f"{col_name}_推荐值"] = recommended_value
                        else:
                            processed_df.loc[idx, '错误原因'] += f"'{col_name}':'{current_value}'无法进行代码项校验 (无{code_len}位编码数据); "
                            processed_df.loc[idx, f"{col_name}_推荐值"] = ''
                    elif f"{col_name}_推荐值" in processed_df.columns:
                        processed_df.loc[idx, f"{col_name}_推荐值"] = ''

        # 4. Date/Time automatic adjustment to YYYY-MM-DD
        for field in template_fields:
            if field.get('type') == 'date' and field['name'] in processed_df.columns:
                processed_df = format_date_column(processed_df, field['name'])

        # 5. Required fields validation (after all other processing and filling)
        for field in required_fields:
            if field in processed_df.columns:
                is_empty = processed_df[field].isna() | (processed_df[field].astype(str).str.strip() == '')
                processed_df.loc[is_empty, '错误原因'] += f"'{field}'为必填字段不能为空; "
            else:
                processed_df['错误原因'] += f"缺少必填列: '{field}'; "

        # Filter correct and error data
        processed_df['错误原因'] = processed_df['错误原因'].fillna('')
        error_mask = processed_df['错误原因'].apply(lambda x: x.strip('; ').strip() != '')
        
        correct_df = processed_df[~error_mask].copy()
        error_df = processed_df[error_mask].copy()
        
        # Remove trailing semicolons from '错误原因'
        error_df['错误原因'] = error_df['错误原因'].apply(lambda x: x.strip('; ').strip())

        # Generate data governance overview
        overview_df = generate_governance_overview(processed_df, correct_df, error_df, all_dfs_raw, total_combined_rows)

        output_base_name = f"{original_filename_no_ext}_{common_sub_type}_治理结果_{timestamp}" # Differentiate output by subtype
        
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
            # Create a dummy empty error file if no errors, for consistent output structure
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
        logging.error(f"高频台账处理失败: {e}", exc_info=True)
        result = {'error': str(e)}
    finally:
        # Clean up temporary extracted directory if it was created
        if temp_extract_dir and os.path.exists(temp_extract_dir):
            shutil.rmtree(temp_extract_dir)
            logging.info(f"Cleaned up temporary extraction directory: {temp_extract_dir}")
    
    return result

