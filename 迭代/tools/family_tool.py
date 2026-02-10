# tools/family_tool.py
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
from tools.utils import get_db_connection, is_valid_id_card, split_and_save_excel, get_excel_files_recursive, get_template_fields, format_date_column, normalize_id_field, generate_governance_overview, read_excel_files_for_tool

def process_family_tool_entry(file_path, form_data, app_config):
    """
    Entry point for Family Ledger Tool processing.
    Handles data mapping, ID validation, relationship processing, and household ID auto-fill.
    """
    logging.info("开始家庭台账处理...")
    
    output_dir = app_config['UPLOAD_FOLDER']
    timestamp = datetime.now().strftime("%Y%m%d")
    original_filename_no_ext = os.path.splitext(os.path.basename(file_path))[0]

    # Get template fields from database
    template_fields, required_fields = get_template_fields('family')
    family_template_columns = [f['name'] for f in template_fields]

    # Standardized relationship mapping
    RELATION_MAPPING = {
        '户主': '户主', '本人': '户主',
        '丈夫': '配偶', '妻子': '配偶', '配偶': '配偶', '夫': '配偶', '妻': '配偶', '媳妇': '配偶',
        '子': '子/婿', '儿子': '子/婿', '女婿': '子/婿', '儿': '子/婿',
        '女': '女/媳', '女儿': '女/媳', '儿媳': '女/媳', '媳': '女/媳',
        '孙子': '孙子女/外孙子女', '孙女': '孙子女/外孙子女', '外孙': '孙子女/外孙子女', '外孙女': '孙子女/外孙子女',
        '父亲': '父母/岳父母/公婆', '母亲': '父母/岳父母/公婆', '妈妈': '父母/岳父母/公婆', '爸爸': '父母/岳父母/公婆', 
        '岳父': '父母/岳父母/公婆', '岳母': '父母/岳父母/公婆', '父': '父母/岳父母/公婆', '母': '父母/岳父母/公婆', 
        '父母': '父母/岳父母/公婆', '公公': '父母/岳父母/公婆', '婆婆': '父母/岳父母/公婆', 
        '老丈人': '父母/岳父母/公婆', '丈母娘': '父母/岳父母/公婆',
        '爷爷': '祖父母/外祖父母', '奶奶': '祖父母/外祖父母', '外公': '祖父母/外祖父母', '外婆': '祖父母/外祖父母',
        '（外）祖父': '祖父母/外祖父母', '（外）祖母': '祖父母/外祖父母', '祖父母/外祖父母': '祖父母/外祖父母',
        '哥哥': '兄/弟/姐/妹', '弟弟': '兄/弟/姐/妹', '姐姐': '兄/弟/姐/妹', '妹妹': '兄/弟/姐/妹',
        '兄弟': '兄/弟/姐/妹', '姐妹': '兄/弟/姐/妹', '兄/弟/姐/妹': '兄/弟/姐/妹'
    }

    all_dfs_raw = [] # List of original dataframes with metadata, for overview generation
    processed_files_info = [] # Metadata for each processed file/sheet
    temp_extract_dir = None

    try:
        # Read Excel files, including from zip, and add metadata
        # Use 'family_tool' specific header detection mode
        all_dfs_raw, processed_files_info, temp_extract_dir = read_excel_files_for_tool(file_path, app_config, header_detection_mode='family_tool')
        
        # Combine all dataframes for processing
        df_combined = pd.concat(all_dfs_raw, ignore_index=True)
        total_combined_rows = len(df_combined)

        # Initialize processed_df with template columns and metadata columns
        processed_df = pd.DataFrame(columns=family_template_columns + ['__文件路径__', '__文件名__', '__所在sheet__', '__原始行号__'])
        
        # Copy metadata columns
        for meta_col in ['__文件路径__', '__文件名__', '__所在sheet__', '__原始行号__']:
            if meta_col in df_combined.columns:
                processed_df[meta_col] = df_combined[meta_col]

        processed_df['错误原因'] = '' # Initialize error reason column

        # 1. Field mapping and extraction
        for col in family_template_columns:
            normalized_template_col = normalize_id_field(col) # Normalize template column name
            
            # Check for direct match or normalized match in uploaded columns
            matched_col = None
            if col in df_combined.columns: # Direct match
                matched_col = col
            else: # Try to find a normalized match
                for uploaded_col in df_combined.columns:
                    if normalize_id_field(str(uploaded_col)) == normalized_template_col: 
                        matched_col = uploaded_col
                        break
            
            if matched_col:
                # Handle merged cells for '户号', '室号', '房号'
                if normalized_template_col in ['户号', '室号', '房号'] and matched_col in df_combined.columns:
                    # Fill NaN values in the column based on previous non-NaN value (simulates unmerging)
                    processed_df[col] = df_combined[matched_col].fillna(method='ffill')
                else:
                    processed_df[col] = df_combined[matched_col]
            else:
                processed_df[col] = pd.NA

        # 2. ID card format validation for '户主身份证号' and '身份证号码'
        # Check for empty '身份证号码' (for all members) and '与户主关系'
        for col_name in ['户主身份证号', '身份证号码']:
            if col_name in processed_df.columns:
                processed_df[col_name] = processed_df[col_name].fillna('') 
                for idx, id_val in processed_df[col_name].items():
                    error_entry = ''
                    if pd.notna(id_val) and str(id_val).strip() != '': # Only validate non-empty IDs
                        is_valid, error_msg = is_valid_id_card(id_val)
                        if not is_valid:
                            error_entry += f"列'{col_name}': 身份证号格式错误: {error_msg}; "
                    if error_entry:
                        processed_df.loc[idx, '错误原因'] += error_entry
            else:
                processed_df['错误原因'] += f"缺少列: '{col_name}'; "

        # 3. Relationship validation and conversion for '与户主关系'
        if '与户主关系' in processed_df.columns:
            processed_df['原与户主关系'] = processed_df['与户主关系'].fillna('') 
            processed_df['与户主关系'] = processed_df['原与户主关系'].apply(lambda x: RELATION_MAPPING.get(str(x).strip(), '无法转换'))
            processed_df.loc[processed_df['与户主关系'] == '无法转换', '错误原因'] += "与户主关系无法转换; "
        else:
            processed_df['错误原因'] += "缺少与户主关系列; "
            processed_df['与户主关系'] = pd.NA 

        # 4. Household Head ID auto-fill and family grouping logic
        # Pre-process '户号' and '__文件路径__', '__所在sheet__'' for grouping
        processed_df['户号_processed'] = processed_df['户号'].fillna('').astype(str).str.strip()
        
        # Sort based on file, sheet, processed household ID, then original row order
        # This ensures adjacent rows within the same household are grouped together
        processed_df = processed_df.sort_values(by=['__文件路径__', '__所在sheet__', '户号_processed', '__原始行号__']).reset_index(drop=True)

        current_household_head_id_for_group = None
        current_file_sheet_key = None # Combine file and sheet for unique grouping context
        current_household_id_for_group = None # To track current户号

        # Create a temporary column to track if 户主身份证号 was filled by logic
        processed_df['__户主身份证号_已填充__'] = False

        for i in range(len(processed_df)):
            row = processed_df.loc[i]
            
            file_sheet_key = (row['__文件路径__'], row['__所在sheet__'])
            household_id_val = row['户号_processed']
            relation = str(row['与户主关系']).strip()
            current_id_val = str(row['身份证号码']).strip() if pd.notna(row['身份证号码']) else ''
            current_head_id_val = str(row['户主身份证号']).strip() if pd.notna(row['户主身份证号']) else ''

            # Reset inferred head ID if file/sheet or户号 changes
            if file_sheet_key != current_file_sheet_key or household_id_val != current_household_id_for_group:
                current_file_sheet_key = file_sheet_key
                current_household_id_for_group = household_id_val
                current_household_head_id_for_group = None # Reset for new family group
                # When a new family group starts (户号 or file/sheet changes), find the new household head's ID
                # This applies the "第一个户主的直到下个户主行出现的前一行视为同一个家庭" logic
                # For this new group, scan ahead to find the first '户主' with a valid ID
                next_head_id = None
                for j in range(i, len(processed_df)):
                    next_row = processed_df.loc[j]
                    if (next_row['__文件路径__'], next_row['__所在sheet__']) != file_sheet_key or \
                       next_row['户号_processed'] != household_id_val:
                        break # Exited the current family group
                    
                    if str(next_row['与户主关系']).strip() == '户主':
                        head_id_candidate = str(next_row['户主身份证号']).strip() if pd.notna(next_row['户主身份证号']) else ''
                        member_id_candidate = str(next_row['身份证号码']).strip() if pd.notna(next_row['身份证号码']) else ''
                        
                        if head_id_candidate:
                            next_head_id = head_id_candidate
                            break
                        elif member_id_candidate:
                            next_head_id = member_id_candidate
                            break
                current_household_head_id_for_group = next_head_id

            # Apply filling logic
            if relation == '户主':
                if not current_head_id_val: # If '户主身份证号' is empty for the household head
                    if current_id_val: # If '身份证号码' is available, use it to fill '户主身份证号'
                        processed_df.loc[i, '户主身份证号'] = current_id_val
                        processed_df.loc[i, '__户主身份证号_已填充__'] = True
                        current_household_head_id_for_group = current_id_val # Update for subsequent members
                    else: # Both '户主身份证号' and '身份证号码' are empty for a '户主'
                        processed_df.loc[i, '错误原因'] += "户主身份证号和身份证号码均为空，且关系为户主; "
                        current_household_head_id_for_group = None # Cannot infer for this group
                else: # '户主身份证号' is present for the household head
                    if current_id_val and current_id_val != current_head_id_val:
                        processed_df.loc[i, '错误原因'] += f"户主身份信息不一致：户主身份证号 '{current_head_id_val}' 与其身份证号码 '{current_id_val}' 不符; "
                    current_household_head_id_for_group = current_head_id_val # Confirm for subsequent members
            elif current_household_head_id_for_group: # If not '户主' and a head ID has been inferred for the group
                if not current_head_id_val: # If '户主身份证号' is empty, fill from inferred
                    processed_df.loc[i, '户主身份证号'] = current_household_head_id_for_group
                    processed_df.loc[i, '__户主身份证号_已填充__'] = True
                elif current_head_id_val != current_household_head_id_for_group: # Conflict with inferred ID
                    processed_df.loc[i, '错误原因'] += f"户主身份证号 '{current_head_id_val}' 与家庭推断户主身份证号 '{current_household_head_id_for_group}' 不一致; "
            
            # Additional check for '身份证号码' for non-household head members
            if relation != '户主' and not current_id_val:
                processed_df.loc[i, '错误原因'] += "非户主成员身份证号码不能为空; "


        # 5. Required fields validation (using updated processed_df which includes filled 户主身份证号)
        for field in required_fields:
            if field in processed_df.columns:
                is_empty = processed_df[field].isna() | (processed_df[field].astype(str).str.strip() == '')
                processed_df.loc[is_empty, '错误原因'] += f"'{field}'为必填字段不能为空; "
            else:
                processed_df['错误原因'] += f"缺少必填列: '{field}'; "

        # Clean up temporary columns
        processed_df = processed_df.drop(columns=['户号_processed', '原与户主关系', '__户主身份证号_已填充__'], errors='ignore') 

        # Filter correct and error data
        processed_df['错误原因'] = processed_df['错误原因'].fillna('')
        error_mask = processed_df['错误原因'].apply(lambda x: x.strip('; ').strip() != '')
        
        correct_df = processed_df[~error_mask].copy()
        error_df = processed_df[error_mask].copy()
        
        # Remove trailing semicolons from '错误原因'
        error_df['错误原因'] = error_df['错误原因'].apply(lambda x: x.strip('; ').strip())

        # Generate data governance overview
        overview_df = generate_governance_overview(processed_df, correct_df, error_df, all_dfs_raw, total_combined_rows)

        output_base_name = f"{original_filename_no_ext}_家庭台账治理结果_{timestamp}"
        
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
        logging.error(f"家庭台账处理失败: {e}", exc_info=True)
        result = {'error': str(e)}
    finally:
        # Clean up temporary extracted directory if it was created
        if temp_extract_dir and os.path.exists(temp_extract_dir):
            shutil.rmtree(temp_extract_dir)
            logging.info(f"Cleaned up temporary extraction directory: {temp_extract_dir}")
    
    return result

