# app.py
import os
import io
import time
import threading
import configparser
import mysql.connector
from urllib.parse import urlparse
from datetime import datetime
from jinja2 import TemplateNotFound
from flask import (
    Flask, render_template, request, redirect,
    url_for, session, flash, jsonify, send_file
)
from werkzeug.utils import secure_filename
import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import zipfile
import logging
import json # Added for parsing JSON from DB
import config # 新增
from tools import general_tool, resident_tool, family_tool, building_tool, common_tool,excel_helpers
from tools.utils import get_db_connection, get_system_param, generate_excel_template_from_json, get_template_fields, set_app_config_for_utils, read_excel_files_for_tool # 新增导入
from difflib import SequenceMatcher
from tools.db_helpers import set_app_config
class Config: # 将 DynamicConfig 改名为 Config 更符合 Flask 惯例
    # 直接从 config.py 文件中读取配置
    SECRET_KEY = config.SECRET_KEY
    UPLOAD_FOLDER = config.UPLOAD_FOLDER
    ALLOWED_EXTENSIONS = set(config.ALLOWED_EXTENSIONS.split(',')) # 转换为集合
    DATABASE_URI = config.DATABASE_URI
    AUTO_DELETE_MINUTES = config.AUTO_DELETE_MINUTES
    TEMPLATES_AUTO_RELOAD = config.TEMPLATES_AUTO_RELOAD
    SIMILARITY_THRESHOLD = config.SIMILARITY_THRESHOLD
    MAX_ROWS_PER_SHEET = config.MAX_ROWS_PER_SHEET
    LOGGING_LEVEL = config.LOGGING_LEVEL # 更改
    LOGGING_FORMAT = config.LOGGING_FORMAT # 更改


app = Flask(__name__)
app.config.from_object(Config) # 使用新的 Config 类

# 在这里设置 db_helpers 和 utils 的 app_config
set_app_config(app.config)           # 为 db_helpers 设置配置
set_app_config_for_utils(app.config) # 为 utils 设置配置 (新增)
# Reconfigure logging after app.config is set
logging.basicConfig(level=getattr(logging, app.config.get('LOGGING_LEVEL', 'INFO').upper()), 
                    format=app.config.get('LOGGING_FORMAT', '%(asctime)s - %(levelname)s - %(message)s'))
logging.info("Flask app initialized with dynamic configurations.")


# Ensure upload directory exists
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

# Centralized database connection management for Flask app context
@app.teardown_appcontext
def close_db_connection(exception):
    """Close the database connection when app context ends."""
    # This ensures that connections opened by get_db_connection in utils are properly closed
    from tools.utils import _db_connection, _db_lock 
    with _db_lock:
        if _db_connection is not None and _db_connection.is_connected():
            _db_connection.close()
            _db_connection = None
            logging.info("Database connection closed (from app teardown).")


# User Authentication from Database (NO HASHING as per user request)
def authenticate_user(username, password):
    """Validate user credentials against database."""
    conn = None
    cursor = None
    try:
        conn = get_db_connection() 
        cursor = conn.cursor(dictionary=True)
        cursor.execute("SELECT user_id, username, password_hash, role, project FROM users WHERE username = %s AND is_active = TRUE", (username,))
        user_record = cursor.fetchone()

        if user_record:
            # WARNING: This compares plaintext password from input with plaintext password from DB. HIGH SECURITY RISK.
            # As per user's explicit request for a local, small-scale application.
            if user_record['password_hash'] == password: # DIRECT PLAINTEXT COMPARISON (DANGEROUS IN PRODUCTION)
                logging.info(f"User {username} authenticated successfully.")
                return user_record['user_id'], user_record['role'], user_record['project']
            else:
                logging.warning(f"Failed login attempt for user {username}: Incorrect password.")
                return None, None, None
        else:
            logging.warning(f"Failed login attempt: User {username} not found or inactive.")
            return None, None, None
    except Exception as e:
        logging.error(f"Error during user authentication: {e}")
        return None, None, None
    finally:
        if cursor:
            cursor.close()

# Record processing record to database
def save_processing_record(filename, tool_type, options, result, user, project):
    """Save data processing record to database"""
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor()
        
        # Determine the tool_name to be stored, prioritizing code_item's child_name
        tool_name_to_save = tool_type
        if tool_type == 'general':
            # For general tools, use the specific tool name like 'split', 'id_validation'
            tool_name_to_save = options.get('tool_name', 'general_default')
        elif tool_type == 'common':
            # For common tool, use its subtype name if available
            tool_name_to_save = options.get('common_sub_type', 'common_default')
            
        # Try to get the display name from code_items table for better readability in records
        display_tool_name = None
        # First try to match by child_value and category '工具名称'
        cursor.execute("SELECT child_name FROM code_items WHERE category = '工具名称' AND child_value = %s", (tool_type,))
        res = cursor.fetchone()
        if res:
            display_tool_name = res[0] # The display name for the main tool category
            
        if tool_type == 'common' and options.get('common_sub_type'):
            # For common tools, also try to get the subtype display name
            cursor.execute("SELECT child_name FROM code_items WHERE category = '高频台账子类型' AND child_value = %s", (options.get('common_sub_type'),))
            sub_res = cursor.fetchone()
            if sub_res:
                display_tool_name = f"{display_tool_name if display_tool_name else '高频台账'}-{sub_res[0]}" # Combine main tool name with subtype
        
        if not display_tool_name: # Fallback if no matching code item found
            display_tool_name = tool_name_to_save


        cursor.execute('''
            INSERT INTO process_records 
            (process_time, processor, project, filename, total_records, processed_count, tool_name)
            VALUES (%s, %s, %s, %s, %s, %s, %s)
        ''', (
            datetime.now(), 
            user, 
            project,
            filename,
            result.get('total', 0),
            result.get('processed', 0),
            display_tool_name # Use the display name from code_items
        ))
        conn.commit()
    except Exception as e:
        logging.error(f"Failed to save processing record: {e}")
    finally:
        if cursor:
            cursor.close()

# File cleanup task
def clean_uploads():
    """Periodically clean up uploaded files"""
    while True:
        # Use config from app.config
        time.sleep(app.config['AUTO_DELETE_MINUTES'] * 60) 
        logging.info("Starting cleanup of expired files...")
        for filename in os.listdir(app.config['UPLOAD_FOLDER']):
            file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            try:
                if os.path.isfile(file_path):
                    file_mod_time = datetime.fromtimestamp(os.path.getmtime(file_path))
                    if (datetime.now() - file_mod_time).total_seconds() > (app.config['AUTO_DELETE_MINUTES'] * 60):
                        os.unlink(file_path)
                        logging.info(f"Deleted expired file: {file_path}")
            except Exception as e:
                logging.error(f"Failed to delete file: {file_path}, Error: {e}")
        logging.info("File cleanup completed.")

# Start cleanup thread
if not app.debug or os.environ.get('WERKZEUG_RUN_MAIN') == 'true':
    clean_thread = threading.Thread(target=clean_uploads, daemon=True)
    clean_thread.start()

def allowed_file(filename):
    """Check if file extension is allowed"""
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in app.config['ALLOWED_EXTENSIONS']

# --- Route Definitions ---

@app.route('/', methods=['GET'])
def login_page():
    """Login page"""
    return render_template('login.html')

@app.route('/login', methods=['POST'])
def login():
    """Handle login request"""
    username = request.form['username']
    password = request.form['password']
    project = request.form['project'] # Project from login form, used as fallback if not in DB
    
    user_id, role, db_project = authenticate_user(username, password)
    if user_id:
        session['user_id'] = user_id
        session['user'] = username
        session['role'] = role
        session['project'] = db_project if db_project else project # Use project from DB if available
        flash('Login successful', 'success')
        return redirect(url_for('index'))
    
    flash('用户名或密码不正确', 'error') # More generic error message for security
    return redirect(url_for('login_page'))

@app.route('/logout')
def logout():
    """Logout"""
    session.clear()
    flash('Successfully logged out', 'success')
    return redirect(url_for('login_page'))

@app.route('/index')
def index():
    """Main page"""
    if 'user' not in session:
        flash('请先登录', 'error')
        return redirect(url_for('login_page'))
    
    return render_template('index.html', 
                          user=session['user'], 
                          role=session['role'],
                          project=session['project'])

@app.route('/system_management')
def show_system_management():
    """System Management Page"""
    if session.get('role') != '管理员':
        flash('您没有权限访问此页面。', 'error')
        return redirect(url_for('index'))
    return render_template('system_management.html', 
                           user=session['user'], 
                           role=session['role'],
                           project=session['project'])

@app.route('/help_page')
def show_help_page():
    """Help Page"""
    if 'user' not in session:
        flash('请先登录', 'error')
        return redirect(url_for('login_page'))
    return render_template('help_page.html', 
                           user=session['user'], 
                           role=session['role'],
                           project=session['project'])


@app.errorhandler(404)
def page_not_found(e):
    try:
        return render_template('404.html'), 404
    except TemplateNotFound:
        logging.error("404.html template not found")
        return """
        <h1>404 Page Not Found</h1>
        <p>The requested page does not exist</p>
        <p>Technical details: Custom error page template is missing</p>
        """, 404

@app.errorhandler(500)
def internal_server_error(e):
    try:
        return render_template('500.html'), 500
    except TemplateNotFound:
        logging.error("500.html template not found")
        return """
        <h1>500 Internal Server Error</h1>
        <p>The server encountered an unexpected error</p>
        <p>Technical details: Custom error page template is missing</p>
        """, 500

@app.route('/process', methods=['POST'])
def process_file():
    """Handle file upload request and execute tool"""
    if 'user' not in session:
        return jsonify({'error': '未登录', 'message': '请重新登录'}), 401
    
    filepath = None
    output_path = None

    try:
        tool_type = request.form.get('tool_type', 'general')
        
        if 'file' not in request.files:
            return jsonify({'error': '请选择要上传的文件', 'message': '文件缺失'}), 400
        
        file = request.files['file']
        if file.filename == '':
            return jsonify({'error': '未选择文件', 'message': '文件名为空'}), 400
        
        if not allowed_file(file.filename):
            return jsonify({'error': '文件类型不支持', 'message': f"只允许 {', '.join(app.config['ALLOWED_EXTENSIONS'])} 文件"}), 400

        original_filename = file.filename
        base_name, ext = os.path.splitext(original_filename)
        timestamp_str = datetime.now().strftime("%Y%m%d%H%M%S%f") 
        safe_base_name = secure_filename(base_name) if base_name else "uploaded_file"
        filename_to_save = f"{safe_base_name}_{timestamp_str}{ext.lower()}"
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename_to_save)
        
        file.save(filepath)
        logging.info(f"文件已上传到: {filepath}")
        
        # Mapping tool types to their respective entry functions in the tools folder
        process_func_map = {
            'general': general_tool.process_general_tool_entry,
            'resident': resident_tool.process_resident_tool_entry,
            'family': family_tool.process_family_tool_entry,
            'building': building_tool.process_building_tool_entry,
            'common': common_tool.process_common_tool_entry
        }
        
        if tool_type not in process_func_map:
            return jsonify({'error': '不支持的工具类型', 'message': '请选择有效的工具'}), 400
        
        # Pass app.config directly to tool's entry function
        tool_result = process_func_map[tool_type](filepath, request.form, app.config)
        
        if 'error' in tool_result:
            logging.error(f"工具处理错误: {tool_result['error']}")
            return jsonify({'error': tool_result['error'], 'message': '处理失败'}), 500
            
        output_path = tool_result.get('output_path')
        output_filename = tool_result.get('output_filename')

        if not output_path or not os.path.exists(output_path):
            logging.error(f"处理完成但未生成有效输出文件: {output_path}")
            return jsonify({'error': '处理完成但未生成有效输出文件', 'message': '处理失败'}), 500

        save_processing_record(
            filename=original_filename, 
            tool_type=tool_type,
            options=request.form,
            result=tool_result,
            user=session.get('user', '未知用户'),
            project=session.get('project', '未知项目')
        )
        
        return jsonify({
            'success': True,
            'message': '文件处理成功',
            'result': {
                'total': tool_result.get('total', 0),
                'processed': tool_result.get('processed', 0)
            },
            'download_url': url_for('download_file', filename=output_filename)
        })
        
    except Exception as e:
        logging.error(f"文件处理路由异常: {str(e)}", exc_info=True)
        return jsonify({'error': f'处理过程中发生错误: {str(e)}', 'message': '服务器内部错误'}), 500
    finally:
        if filepath and os.path.exists(filepath):
            try:
                os.unlink(filepath)
                logging.info(f"已清理上传文件: {filepath}")
            except Exception as e:
                logging.error(f"清理上传文件失败 {filepath}: {e}")

@app.route('/api/download/<filename>', methods=['GET'])
def download_file(filename):
    """Download processed file"""
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    
    if not os.path.exists(file_path):
        logging.error(f"Download request: File not found {file_path}")
        return jsonify({'error': '文件未找到', 'message': '请求的文件不存在'}), 404
    
    logging.info(f"Providing file for download: {file_path}")
    return send_file(
        file_path,
        as_attachment=True,
        download_name=filename,
        mimetype='application/zip' if filename.endswith('.zip') else 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

@app.route('/records')
def show_records():
    """Display processing records page"""
    if 'user' not in session:
        flash('Please log in first', 'error')
        return redirect(url_for('login_page'))
    
    return render_template('records.html', 
                           user=session['user'], 
                           role=session['role'], 
                           project=session['project'])

@app.route('/api/records', methods=['GET'])
def get_records_api():
    """Get data processing records API"""
    if 'user' not in session:
        return jsonify({'success': False, 'message': '未登录', 'records': []}), 401
    
    records = []
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True) 

        cursor.execute("SELECT COUNT(*) AS total_records, SUM(processed_count) AS total_processed FROM process_records")
        overall_stats = cursor.fetchone()
        
        cursor.execute("SELECT COUNT(DISTINCT processor) AS user_count FROM process_records")
        user_stats = cursor.fetchone()

        cursor.execute("SELECT COUNT(DISTINCT tool_name) AS tool_count FROM process_records")
        tool_stats = cursor.fetchone()

        if session['role'] == '管理员':
            cursor.execute('SELECT * FROM process_records ORDER BY process_time DESC')
        else:
            cursor.execute('''
                SELECT * FROM process_records 
                WHERE processor = %s 
                ORDER BY process_time DESC
            ''', (session['user'],))
        
        records = cursor.fetchall()
        
        for record in records:
            if isinstance(record['process_time'], datetime):
                record['process_time'] = record['process_time'].strftime('%Y-%m-%d %H:%M:%S')
                
        stats = {
            'total_records': overall_stats['total_records'] if overall_stats['total_records'] is not None else 0,
            'total_processed': overall_stats['total_processed'] if overall_stats['total_processed'] is not None else 0,
            'user_count': user_stats['user_count'] if user_stats['user_count'] is not None else 0,
            'tool_count': tool_stats['tool_count'] if tool_stats['tool_count'] is not None else 0
        }
        
        return jsonify({'success': True, 'records': records, 'stats': stats})
                
    except Exception as e:
        logging.error(f"获取处理记录API失败: {e}", exc_info=True)
        return jsonify({'success': False, 'message': f'获取处理记录失败: {str(e)}', 'records': []}), 500
    finally:
        if cursor:
            cursor.close()

@app.route('/export_records')
def export_records():
    """Export processing records to Excel"""
    if 'user' not in session:
        flash('Please log in first', 'error')
        return redirect(url_for('login_page'))
    
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        
        if session['role'] == '管理员':
            cursor.execute('SELECT * FROM process_records ORDER BY process_time DESC')
        else:
            cursor.execute('''
                SELECT * FROM process_records 
                WHERE processor = %s 
                ORDER BY process_time DESC
            ''', (session['user'],))
        
        records = cursor.fetchall()
        
        df = pd.DataFrame(records)
        
        if df.empty:
            flash('No records to export', 'info')
            return redirect(url_for('show_records'))

        df.rename(columns={
            'process_time': '处理时间',
            'processor': '处理人',
            'project': '项目名称',
            'filename': '上传文件',
            'total_records': '数据总条数',
            'processed_count': '已治理数量',
            'tool_name': '使用工具' # This column now stores the code_item display name
        }, inplace=True)
        
        df['治理进度'] = df.apply(
            lambda row: f"{row['已治理数量']/row['数据总条数']*100:.0f}%" 
            if row['数据总条数'] > 0 else '0%',
            axis=1
        )
        
        df = df[['处理时间', '处理人', '项目名称', '上传文件', 
                '数据总条数', '已治理数量', '治理进度', '使用工具']]
        
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='数据处理记录')
            worksheet = writer.sheets['数据处理记录']
            
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = (max_length + 2) * 1.2
                worksheet.column_dimensions[column_letter].width = adjusted_width
        
        output.seek(0)
        
        date_str = datetime.now().strftime("%Y%m%d")
        return send_file(
            output,
            as_attachment=True,
            download_name=f"数据处理记录_{date_str}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        
    except Exception as e:
        logging.error(f"导出记录失败: {e}", exc_info=True)
        flash('导出记录失败', 'error')
        return redirect(url_for('show_records'))
    finally:
        if cursor:
            cursor.close()

# API to get tool list (and common sub-types)
@app.route('/api/tools', methods=['GET'])
def get_tools():
    """
    Get tool list with dynamic common sub-types.
    This function is now adapted to work with the provided database schema.
    """
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        
        # --- FIX START ---
        # The original code searched for a `category = '工具名称'` which doesn't exist in the provided SQL.
        # This new logic builds the tool list based on the actual data structure.

        # 1. Define main tools. This mapping connects the DB category to the tool ID and metadata.
        tool_category_map = {
            '通用工具': {'id': 'general', 'description': '提供文件切割、身份证校验和文件概览等基础功能。', 'icon': 'tools'},
            '居民台账': {'id': 'resident', 'description': '针对居民信息进行标准化处理，包括ID校验、行政区划匹配等。', 'icon': 'user-friends'},
            '家庭台账': {'id': 'family', 'description': '处理家庭成员关系，自动填充户主信息，确保家庭数据完整性。', 'icon': 'home'},
            '楼栋台账': {'id': 'building', 'description': '标准化楼栋信息，校验行政区划和楼栋编号唯一性。', 'icon': 'building'},
            '高频台账': {'id': 'common', 'description': '针对低保、困境儿童等特定业务场景的高频台账进行快速处理。', 'icon': 'chart-line'},
        }

        tools = []
        for category_name, tool_info in tool_category_map.items():
            tool_data = {
                'id': tool_info['id'],
                'name': category_name, # Use the category name as the tool name
                'description': tool_info['description'],
                'icon': tool_info['icon'],
                'recent_use': 'N/A', # Placeholder, can be implemented later
                'usage_count': 0    # Placeholder, can be implemented later
            }
            
            # 2. For '高频台账' (common tool), fetch its sub-types from the DB.
            # The original code looked for '高频台账子类型', but the data is under category '高频台账'.
            if tool_info['id'] == 'common':
                cursor.execute("""
                    SELECT child_name, child_value 
                    FROM code_items 
                    WHERE category = '高频台账' AND parent_value IS NULL 
                    ORDER BY sort_order
                """)
                common_sub_types_raw = cursor.fetchall()
                # 'id' for frontend selection, 'name' for display
                tool_data['sub_types'] = [{'id': s['child_value'], 'name': s['child_name']} for s in common_sub_types_raw]
            
            tools.append(tool_data)
        
        return jsonify(tools)
        # --- FIX END ---
        
    except Exception as e:
        logging.error(f"Failed to get tools API: {e}", exc_info=True)
        return jsonify([]) # Return empty list on error
    finally:
        if cursor:
            cursor.close()

# --- API for System Management ---

@app.route('/api/system_params', methods=['GET'])
def get_system_params_api():
    """Get all system parameters."""
    if session.get('role') != '管理员':
        return jsonify({'success': False, 'message': '权限不足'}), 403
    
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        cursor.execute("SELECT param_id, param_key, param_value, param_type, description, is_editable_by_admin FROM system_params ORDER BY param_key")
        params = cursor.fetchall()
        return jsonify({'success': True, 'params': params})
    except Exception as e:
        logging.error(f"Error fetching system parameters: {e}")
        return jsonify({'success': False, 'message': '获取系统参数失败'}), 500
    finally:
        if cursor:
            cursor.close()

@app.route('/api/system_params', methods=['PUT'])
def update_system_param_api():
    """Update a system parameter."""
    if session.get('role') != '管理员':
        return jsonify({'success': False, 'message': '权限不足'}), 403
    
    data = request.get_json()
    param_id = data.get('param_id')
    param_value = data.get('param_value')

    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor()
        
        # Check if the parameter is editable
        cursor.execute("SELECT is_editable_by_admin FROM system_params WHERE param_id = %s", (param_id,))
        param_info = cursor.fetchone()
        if not param_info or not param_info[0]:
            return jsonify({'success': False, 'message': '此参数不可编辑'}), 403

        cursor.execute("UPDATE system_params SET param_value = %s WHERE param_id = %s", (param_value, param_id))
        conn.commit()

        if cursor.rowcount == 0:
            return jsonify({'success': False, 'message': '参数未找到或没有更改'}), 404
        
        return jsonify({'success': True, 'message': '系统参数更新成功'})
    except Exception as e:
        logging.error(f"Error updating system parameter {param_id}: {e}")
        return jsonify({'success': False, 'message': '更新系统参数失败'}), 500
    finally:
        if cursor:
            cursor.close()

@app.route('/api/code_items', methods=['GET', 'POST', 'PUT', 'DELETE'])
def manage_code_items_api():
    if 'user' not in session:
        return jsonify({'success': False, 'message': '未登录'}), 401

    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)

        if request.method == 'GET':
            category = request.args.get('category')
            if category:
                cursor.execute("SELECT code_id, category, parent_name, parent_value, child_name, child_value, sort_order, is_storage, remark FROM code_items WHERE category = %s ORDER BY sort_order", (category,))
            else:
                cursor.execute("SELECT code_id, category, parent_name, parent_value, child_name, child_value, sort_order, is_storage, remark FROM code_items ORDER BY category, sort_order")
            items = cursor.fetchall()
            return jsonify({'success': True, 'items': items})

        elif request.method == 'POST':
            if session.get('role') != '管理员': return jsonify({'success': False, 'message': '权限不足'}), 403
            data = request.get_json()
            category = data.get('category')
            parent_name = data.get('parent_name')
            parent_value = data.get('parent_value')
            child_name = data.get('child_name')
            child_value = data.get('child_value')
            sort_order = data.get('sort_order', 0)
            is_storage = data.get('is_storage', False)
            remark = data.get('remark')

            if not all([category, child_name, child_value]):
                return jsonify({'success': False, 'message': '类别、下级代码项名称和下级代码项值为必填项'}), 400

            cursor.execute("INSERT INTO code_items (category, parent_name, parent_value, child_name, child_value, sort_order, is_storage, remark) VALUES (%s, %s, %s, %s, %s, %s, %s, %s)",
                           (category, parent_name, parent_value, child_name, child_value, sort_order, is_storage, remark))
            conn.commit()
            return jsonify({'success': True, 'message': '代码项添加成功', 'code_id': cursor.lastrowid})

        elif request.method == 'PUT':
            if session.get('role') != '管理员': return jsonify({'success': False, 'message': '权限不足'}), 403
            data = request.get_json()
            code_id = data.get('code_id')
            if not code_id: return jsonify({'success': False, 'message': '缺少代码项ID'}), 400

            updates = []
            params = []
            if 'category' in data: updates.append("category = %s"); params.append(data['category'])
            if 'parent_name' in data: updates.append("parent_name = %s"); params.append(data['parent_name'])
            if 'parent_value' in data: updates.append("parent_value = %s"); params.append(data['parent_value'])
            if 'child_name' in data: updates.append("child_name = %s"); params.append(data['child_name'])
            if 'child_value' in data: updates.append("child_value = %s"); params.append(data['child_value'])
            if 'sort_order' in data: updates.append("sort_order = %s"); params.append(data['sort_order'])
            if 'is_storage' in data: updates.append("is_storage = %s"); params.append(data['is_storage'])
            if 'remark' in data: updates.append("remark = %s"); params.append(data['remark'])

            if not updates: return jsonify({'success': False, 'message': '没有提供更新数据'}), 400

            params.append(code_id)
            update_query = f"UPDATE code_items SET {', '.join(updates)} WHERE code_id = %s"
            cursor.execute(update_query, tuple(params))
            conn.commit()
            if cursor.rowcount == 0: return jsonify({'success': False, 'message': '代码项未找到或没有更改'}), 404
            return jsonify({'success': True, 'message': '代码项更新成功'})

        elif request.method == 'DELETE':
            if session.get('role') != '管理员': return jsonify({'success': False, 'message': '权限不足'}), 403
            code_id = request.args.get('code_id') # Expecting ID in query params for DELETE
            if not code_id: return jsonify({'success': False, 'message': '缺少代码项ID'}), 400
            cursor.execute("DELETE FROM code_items WHERE code_id = %s", (code_id,))
            conn.commit()
            if cursor.rowcount == 0: return jsonify({'success': False, 'message': '代码项未找到'}), 404
            return jsonify({'success': True, 'message': '代码项删除成功'})

    except mysql.connector.Error as err:
        logging.error(f"Database error in manage_code_items_api: {err}", exc_info=True)
        return jsonify({'success': False, 'message': f'数据库操作失败: {err.msg}'}), 500
    except Exception as e:
        logging.error(f"Error in manage_code_items_api: {e}", exc_info=True)
        return jsonify({'success': False, 'message': f'服务器内部错误: {str(e)}'}), 500
    finally:
        if cursor:
            cursor.close()

@app.route('/api/admin_divisions', methods=['GET', 'POST', 'PUT', 'DELETE'])
def manage_admin_divisions_api():
    if 'user' not in session:
        return jsonify({'success': False, 'message': '未登录'}), 401
    
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)

        if request.method == 'GET':
            parent_code = request.args.get('parent_code') # For fetching children of a specific parent
            if parent_code:
                cursor.execute("SELECT code, name, parent_code, parent_name, LENGTH(code) as code_length, sort_order, status, grid_manager, remark FROM administrative_divisions WHERE parent_code = %s ORDER BY sort_order", (parent_code,))
            else: # Fetch top-level divisions (地市, length 6)
                cursor.execute("SELECT code, name, parent_code, parent_name, LENGTH(code) as code_length, sort_order, status, grid_manager, remark FROM administrative_divisions WHERE LENGTH(code) = 6 AND parent_code IS NULL ORDER BY sort_order") # Assuming top-level are 6-digit and have NULL parent_code
            divisions = cursor.fetchall()
            return jsonify({'success': True, 'divisions': divisions})

        elif request.method == 'POST':
            if session.get('role') != '管理员': return jsonify({'success': False, 'message': '权限不足'}), 403
            data = request.get_json()
            code = data.get('code')
            name = data.get('name')
            parent_code = data.get('parent_code')
            parent_name = data.get('parent_name')
            sort_order = data.get('sort_order', 0)
            status = data.get('status', True)
            grid_manager = data.get('grid_manager')
            remark = data.get('remark')

            if not all([code, name]):
                return jsonify({'success': False, 'message': '代码和名称为必填项'}), 400
            
            # Simple check for code length and uniqueness
            cursor.execute("SELECT 1 FROM administrative_divisions WHERE code = %s", (code,))
            if cursor.fetchone():
                return jsonify({'success': False, 'message': '行政区划代码已存在'}), 409

            cursor.execute("INSERT INTO administrative_divisions (code, name, parent_code, parent_name, sort_order, status, grid_manager, remark) VALUES (%s, %s, %s, %s, %s, %s, %s, %s)",
                           (code, name, parent_code, parent_name, sort_order, status, grid_manager, remark))
            conn.commit()
            return jsonify({'success': True, 'message': '行政区划添加成功', 'code': code})

        elif request.method == 'PUT':
            if session.get('role') != '管理员': return jsonify({'success': False, 'message': '权限不足'}), 403
            data = request.get_json()
            code_to_update = data.get('code_to_update') # This is the original unique code of the division to update
            if not code_to_update: return jsonify({'success': False, 'message': '缺少行政区划代码'}), 400

            updates = []
            params = []
            # Name and other fields can be updated
            if 'name' in data: updates.append("name = %s"); params.append(data['name'])
            # Parent code/name can be updated, but care must be taken with tree structure
            if 'parent_code' in data: updates.append("parent_code = %s"); params.append(data['parent_code'])
            if 'parent_name' in data: updates.append("parent_name = %s"); params.append(data['parent_name'])
            if 'sort_order' in data: updates.append("sort_order = %s"); params.append(data['sort_order'])
            if 'status' in data: updates.append("status = %s"); params.append(data['status'])
            if 'grid_manager' in data: updates.append("grid_manager = %s"); params.append(data['grid_manager'])
            if 'remark' in data: updates.append("remark = %s"); params.append(data['remark'])
            
            # If the 'code' itself is being updated (though typically it's a primary key and not changed)
            if 'code' in data and data['code'] != code_to_update:
                updates.append("code = %s"); params.append(data['code'])

            if not updates: return jsonify({'success': False, 'message': '没有提供更新数据'}), 400

            params.append(code_to_update)
            update_query = f"UPDATE administrative_divisions SET {', '.join(updates)} WHERE code = %s"
            cursor.execute(update_query, tuple(params))
            conn.commit()
            if cursor.rowcount == 0: return jsonify({'success': False, 'message': '行政区划未找到或没有更改'}), 404
            return jsonify({'success': True, 'message': '行政区划更新成功'})

        elif request.method == 'DELETE':
            if session.get('role') != '管理员': return jsonify({'success': False, 'message': '权限不足'}), 403
            code_to_delete = request.args.get('code')
            if not code_to_delete: return jsonify({'success': False, 'message': '缺少行政区划代码'}), 400
            
            # Prevent deleting divisions that have children
            cursor.execute("SELECT COUNT(*) FROM administrative_divisions WHERE parent_code = %s", (code_to_delete,))
            if cursor.fetchone()[0] > 0:
                return jsonify({'success': False, 'message': '该行政区划下存在下级区划，无法直接删除'}), 400

            cursor.execute("DELETE FROM administrative_divisions WHERE code = %s", (code_to_delete,))
            conn.commit()
            if cursor.rowcount == 0: return jsonify({'success': False, 'message': '行政区划未找到'}), 404
            return jsonify({'success': True, 'message': '行政区划删除成功'})

    except mysql.connector.Error as err:
        logging.error(f"Database error in manage_admin_divisions_api: {err}", exc_info=True)
        return jsonify({'success': False, 'message': f'数据库操作失败: {err.msg}'}), 500
    except Exception as e:
        logging.error(f"Error in manage_admin_divisions_api: {e}", exc_info=True)
        return jsonify({'success': False, 'message': f'服务器内部错误: {str(e)}'}), 500
    finally:
        if cursor:
            cursor.close()

@app.route('/api/admin_divisions/import', methods=['POST'])
def import_admin_divisions_api():
    if session.get('role') != '管理员':
        return jsonify({'success': False, 'message': '权限不足'}), 403
    
    if 'file' not in request.files:
        return jsonify({'error': '请选择要上传的文件', 'message': '文件缺失'}), 400
    
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': '未选择文件', 'message': '文件名为空'}), 400
    
    if not file.filename.lower().endswith(('.xlsx', '.xls')):
        return jsonify({'error': '文件类型不支持', 'message': '只允许.xlsx或.xls文件'}), 400

    conn = None
    cursor = None
    try:
        df = pd.read_excel(file)
        # Expected columns: '代码', '名称', '上级代码', '上级名称', '排序', '状态', '网格员', '备注'
        expected_cols = ['代码', '名称', '上级代码', '上级名称', '排序', '状态', '网格员', '备注']
        if not all(col in df.columns for col in expected_cols[:4]): # Ensure mandatory columns exist
            return jsonify({'success': False, 'message': '导入模板缺少关键列 (代码, 名称, 上级代码, 上级名称)'}), 400

        conn = get_db_connection()
        cursor = conn.cursor()
        
        imported_count = 0
        updated_count = 0
        error_rows = []

        for index, row in df.iterrows():
            code = str(row.get('代码', '')).strip()
            name = str(row.get('名称', '')).strip()
            parent_code = str(row.get('上级代码', '')).strip() if pd.notna(row.get('上级代码')) else None
            parent_name = str(row.get('上级名称', '')).strip() if pd.notna(row.get('上级名称')) else None
            sort_order = int(row.get('排序', 0)) if pd.notna(row.get('排序')) else 0
            status = bool(row.get('状态', True)) # Assuming 1/True or 0/False
            grid_manager = str(row.get('网格员', '')).strip() if pd.notna(row.get('网格员')) else None
            remark = str(row.get('备注', '')).strip() if pd.notna(row.get('备注')) else None

            if not code or not name:
                error_rows.append(f"第 {index+2} 行: 代码或名称为空")
                continue

            try:
                # Check if exists, then update, else insert
                cursor.execute("SELECT 1 FROM administrative_divisions WHERE code = %s", (code,))
                if cursor.fetchone():
                    cursor.execute("UPDATE administrative_divisions SET name = %s, parent_code = %s, parent_name = %s, sort_order = %s, status = %s, grid_manager = %s, remark = %s WHERE code = %s",
                                   (name, parent_code, parent_name, sort_order, status, grid_manager, remark, code))
                    updated_count += 1
                else:
                    cursor.execute("INSERT INTO administrative_divisions (code, name, parent_code, parent_name, sort_order, status, grid_manager, remark) VALUES (%s, %s, %s, %s, %s, %s, %s, %s)",
                                   (code, name, parent_code, parent_name, sort_order, status, grid_manager, remark))
                    imported_count += 1
                conn.commit()
            except mysql.connector.Error as err:
                error_rows.append(f"第 {index+2} 行 (代码: {code}): 数据库错误 - {err.msg}")
                conn.rollback() # Rollback on error
            except Exception as e:
                error_rows.append(f"第 {index+2} 行 (代码: {code}): 处理错误 - {str(e)}")
        
        message = f"行政区划导入完成。新增 {imported_count} 条，更新 {updated_count} 条。"
        if error_rows:
            message += f" 发现 {len(error_rows)} 条错误/警告。"
            logging.warning(f"行政区划导入错误详情: {'; '.join(error_rows)}")
            return jsonify({'success': True, 'message': message, 'errors': error_rows}), 200 # Still success but with warnings
        
        return jsonify({'success': True, 'message': message})

    except Exception as e:
        logging.error(f"导入行政区划失败: {e}", exc_info=True)
        return jsonify({'success': False, 'message': f'导入行政区划失败: {str(e)}'}), 500
    finally:
        if cursor:
            cursor.close()

@app.route('/api/admin_divisions/download_template', methods=['GET'])
def download_admin_divisions_template():
    if 'user' not in session:
        return jsonify({'success': False, 'message': '未登录'}), 401

    # Define the template columns
    template_cols = ['代码', '名称', '上级代码', '上级名称', '排序', '状态', '网格员', '备注']
    df_template = pd.DataFrame(columns=template_cols)
    
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_template.to_excel(writer, index=False, sheet_name='行政区划导入模板')
    output.seek(0)
    
    date_str = datetime.now().strftime("%Y%m%d")
    return send_file(
        output,
        as_attachment=True,
        download_name=f"行政区划导入模板_{date_str}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

@app.route('/api/users', methods=['GET', 'POST', 'PUT', 'DELETE'])
def manage_users_api():
    if 'user' not in session: # Allow GET for all logged-in users? Or only admin?
        # User management should strictly be for admins
        return jsonify({'success': False, 'message': '未登录'}), 401
    
    if session.get('role') != '管理员' and request.method != 'GET': # Only admin for POST, PUT, DELETE
        return jsonify({'success': False, 'message': '权限不足'}), 403

    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)

        if request.method == 'GET':
            cursor.execute("SELECT user_id, username, role, project, is_active, created_at, updated_at FROM users")
            users = cursor.fetchall()
            for user in users:
                if isinstance(user['created_at'], datetime):
                    user['created_at'] = user['created_at'].strftime('%Y-%m-%d %H:%M:%S')
                if isinstance(user['updated_at'], datetime):
                    user['updated_at'] = user['updated_at'].strftime('%Y-%m-%d %H:%M:%S')
            return jsonify({'success': True, 'users': users})

        elif request.method == 'POST':
            data = request.get_json()
            username = data.get('username')
            password = data.get('password') 
            role = data.get('role')
            project = data.get('project')

            if not all([username, password, role]):
                return jsonify({'success': False, 'message': '用户名、密码和角色为必填项'}), 400

            stored_password = password # WARNING: Storing plaintext password
            
            cursor.execute("INSERT INTO users (username, password_hash, role, project) VALUES (%s, %s, %s, %s)", 
                           (username, stored_password, role, project))
            conn.commit()
            return jsonify({'success': True, 'message': '用户添加成功', 'user_id': cursor.lastrowid})

        elif request.method == 'PUT':
            data = request.get_json()
            user_id = data.get('user_id') # Use user_id for PUT
            if not user_id: return jsonify({'success': False, 'message': '缺少用户ID'}), 400

            updates = []
            params = []
            # username usually not updated via PUT as it's a unique identifier, but if needed:
            # if 'username' in data: updates.append("username = %s"); params.append(data['username'])
            if 'role' in data: updates.append("role = %s"); params.append(data['role'])
            if 'project' in data: updates.append("project = %s"); params.append(data['project'])
            if 'is_active' in data: updates.append("is_active = %s"); params.append(data['is_active'])
            if 'password' in data and data['password']: # Only update password if provided and not empty
                updates.append("password_hash = %s"); params.append(data['password']) # WARNING: Storing plaintext password
            
            if not updates: return jsonify({'success': False, 'message': '没有提供更新数据'}), 400

            params.append(user_id)
            update_query = f"UPDATE users SET {', '.join(updates)} WHERE user_id = %s" 
            cursor.execute(update_query, tuple(params))
            conn.commit()
            if cursor.rowcount == 0: return jsonify({'success': False, 'message': '用户未找到或没有更改'}), 404
            return jsonify({'success': True, 'message': '用户更新成功'})

        elif request.method == 'DELETE':
            user_id = request.args.get('user_id') # Expecting ID in query params for DELETE
            if not user_id: return jsonify({'success': False, 'message': '缺少用户ID'}), 400
            cursor.execute("DELETE FROM users WHERE user_id = %s", (user_id,))
            conn.commit()
            if cursor.rowcount == 0: return jsonify({'success': False, 'message': '用户未找到'}), 404
            return jsonify({'success': True, 'message': '用户删除成功'})

    except mysql.connector.Error as err:
        logging.error(f"Database error in manage_users_api: {err}", exc_info=True)
        return jsonify({'success': False, 'message': f'数据库操作失败: {err.msg}'}), 500
    except Exception as e:
        logging.error(f"Error in manage_users_api: {e}", exc_info=True)
        return jsonify({'success': False, 'message': f'服务器内部错误: {str(e)}'}), 500
    finally:
        if cursor:
            cursor.close()

@app.route('/api/update_history', methods=['GET', 'POST', 'PUT', 'DELETE'])
def manage_update_history_api():
    if 'user' not in session:
        return jsonify({'success': False, 'message': '未登录'}), 401
    
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)

        if request.method == 'GET':
            cursor.execute("SELECT history_id, version, update_date, update_remark, update_content FROM update_history ORDER BY update_date DESC, version DESC")
            history = cursor.fetchall()
            for entry in history:
                if isinstance(entry['update_date'], datetime.date):
                    entry['update_date'] = entry['update_date'].strftime('%Y-%m-%d')
            return jsonify({'success': True, 'history': history})

        elif request.method == 'POST':
            if session.get('role') != '管理员': return jsonify({'success': False, 'message': '权限不足'}), 403
            data = request.get_json()
            version = data.get('version')
            update_date = data.get('updateDate')
            update_remark = data.get('updateRemark')
            update_content = data.get('updateContent')

            if not all([version, update_date, update_remark]):
                return jsonify({'success': False, 'message': '版本号、更新日期和更新备注为必填项'}), 400
            
            try:
                update_date_obj = datetime.strptime(update_date, '%Y-%m-%d').date()
            except ValueError:
                return jsonify({'success': False, 'message': '更新日期格式不正确，应为YYYY-MM-DD'}), 400

            cursor.execute("INSERT INTO update_history (version, update_date, update_remark, update_content) VALUES (%s, %s, %s, %s)",
                           (version, update_date_obj, update_remark, update_content))
            conn.commit()
            return jsonify({'success': True, 'message': '更新记录添加成功', 'history_id': cursor.lastrowid})

        elif request.method == 'PUT':
            if session.get('role') != '管理员': return jsonify({'success': False, 'message': '权限不足'}), 403
            data = request.get_json()
            history_id = data.get('history_id') # Use history_id for PUT
            if not history_id: return jsonify({'success': False, 'message': '缺少历史记录ID'}), 400

            updates = []
            params = []
            if 'version' in data: updates.append("version = %s"); params.append(data['version'])
            if 'updateDate' in data: updates.append("update_date = %s"); params.append(data['updateDate'])
            if 'updateRemark' in data: updates.append("update_remark = %s"); params.append(data['updateRemark'])
            if 'updateContent' in data: updates.append("update_content = %s"); params.append(data['updateContent'])
            
            if not updates: return jsonify({'success': False, 'message': '没有提供更新数据'}), 400

            params.append(history_id)
            update_query = f"UPDATE update_history SET {', '.join(updates)} WHERE history_id = %s"
            cursor.execute(update_query, tuple(params))
            conn.commit()
            if cursor.rowcount == 0: return jsonify({'success': False, 'message': '更新记录未找到或没有更改'}), 404
            return jsonify({'success': True, 'message': '更新记录更新成功'})

        elif request.method == 'DELETE':
            if session.get('role') != '管理员': return jsonify({'success': False, 'message': '权限不足'}), 403
            history_id = request.args.get('history_id') # Expecting ID in query params for DELETE
            if not history_id: return jsonify({'success': False, 'message': '缺少历史记录ID'}), 400
            cursor.execute("DELETE FROM update_history WHERE history_id = %s", (history_id,))
            conn.commit()
            if cursor.rowcount == 0: return jsonify({'success': False, 'message': '更新记录未找到'}), 404
            return jsonify({'success': True, 'message': '更新记录删除成功'})

    except mysql.connector.Error as err:
        logging.error(f"Database error in manage_update_history_api: {err}", exc_info=True)
        return jsonify({'success': False, 'message': f'数据库操作失败: {err.msg}'}), 500
    except Exception as e:
        logging.error(f"Error in manage_update_history_api: {e}", exc_info=True)
        return jsonify({'success': False, 'message': f'服务器内部错误: {str(e)}'}), 500
    finally:
        if cursor:
            cursor.close()

# --- API for Template Management on Index Page ---
@app.route('/api/templates', methods=['GET'])
def get_templates_api():
    """Get list of available templates from DB."""
    if 'user' not in session:
        return jsonify({'success': False, 'message': '未登录'}), 401
    
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        # Fetch all template types and subtypes for dropdowns
        cursor.execute("SELECT template_id, template_type, subtype, template_name, fields_json, required_fields_json FROM templates ORDER BY template_type, subtype")
        templates = cursor.fetchall()
        return jsonify({'success': True, 'templates': templates})
    except Exception as e:
        logging.error(f"Error fetching templates: {e}")
        return jsonify({'success': False, 'message': '获取模板列表失败'}), 500
    finally:
        if cursor:
            cursor.close()

@app.route('/api/preview_columns_and_template', methods=['POST'])
def preview_columns_and_template():
    """
    接收上传文件，解析其列名，并返回可用的模板信息，
    同时尝试进行列与模板字段的初步匹配。
    """
    if 'file' not in request.files:
        # tool_type will not be defined here. Remove this line or define tool_type
        # template_fields, required_fields = get_template_fields(tool_type) 
        # logging.info(f"Retrieved template_fields for {tool_type}: {template_fields}")
        # logging.info(f"Retrieved required_fields for {tool_type}: {required_fields}")
        return jsonify({'success': False, 'message': '未找到文件'}), 400

    file = request.files['file']
    if file.filename == '':
        return jsonify({'success': False, 'message': '未选择文件'}), 400

    if file and allowed_file(file.filename):
        temp_dir = app.config['UPLOAD_FOLDER'] # 使用您的上传目录作为临时目录
        if not os.path.exists(temp_dir):
            os.makedirs(temp_dir)

        timestamp = datetime.now().strftime("%Y%m%d%H%M%S%f")
        temp_filename = f"temp_preview_{timestamp}_{secure_filename(file.filename)}"
        temp_file_path = os.path.join(temp_dir, temp_filename)
        
        try:
            file.save(temp_file_path) # 保存上传的文件到临时路径

            # 调用 tools.utils.read_excel_files_for_tool 来读取Excel文件
            # 修正了参数传递：第二个参数应为 app.config
            # header_detection_mode 使用默认值 'default' 即可，因为这里是文件预览，不需要特殊的头部检测
            all_dfs, _, _ = read_excel_files_for_tool(temp_file_path, app.config)

            df_columns = []
            if all_dfs:
            # 假设我们只关心第一个工作表/DataFrame的列名用于预览
            # all_dfs 是一个包含 DataFrame 的列表，取第一个 DataFrame 的列
                df_columns = list(all_dfs[0].columns)
            else:
            # 如果没有读取到任何DataFrame，可能是空文件或无效文件
                raise ValueError("无法读取文件内容或文件为空，请确保是有效的Excel文件。")
            
            # 获取所有模板信息
            conn = get_db_connection()
            cursor = conn.cursor(dictionary=True)
            cursor.execute("SELECT template_id, template_name, template_type, subtype, fields_json FROM templates")
            templates_from_db = cursor.fetchall()
            cursor.close()
            # 注意：这里不关闭 conn，因为它是由 get_db_connection 管理的连接池连接

            # 组织模板数据和尝试匹配
            available_templates = []
            for tpl in templates_from_db:
                fields = json.loads(tpl['fields_json']) if tpl['fields_json'] else []
                template_columns = [f['name'] for f in fields]
                
                # 尝试进行列匹配
                matched_columns = {}
                # 确保 app.config 中有 SIMILARITY_THRESHOLD
                similarity_threshold = app.config.get('SIMILARITY_THRESHOLD', 0.3) 

                for col in df_columns:
                    best_match = None
                    max_sim = 0
                    for tpl_col in template_columns:
                        sim = SequenceMatcher(None, col, tpl_col).ratio()
                        if sim > max_sim:
                            max_sim = sim
                            best_match = tpl_col
                    
                    if best_match and max_sim >= similarity_threshold: 
                        matched_columns[col] = best_match
                
                available_templates.append({
                    'template_id': tpl['template_id'],
                    'template_name': tpl['template_name'],
                    'template_type': tpl['template_type'],
                    'subtype': tpl['subtype'],
                    'fields': fields, # 完整的字段定义，前端可能需要
                    'matched_columns': matched_columns # 建议的匹配结果
                })

            return jsonify({
                'success': True,
                'file_columns': df_columns, # 文件中检测到的列名
                'available_templates': available_templates # 可用模板及其匹配建议
            })

        except Exception as e:
            logging.error(f"Error previewing columns and templates: {e}", exc_info=True)
            return jsonify({'success': False, 'message': f'文件预览失败: {str(e)}'}), 500
        finally:
            # 清理临时文件
            if os.path.exists(temp_file_path):
                os.remove(temp_file_path)
                logging.info(f"Cleaned up temporary preview file: {temp_file_path}")
    else:
        return jsonify({'success': False, 'message': '不允许的文件类型'}), 400
        
@app.route('/api/templates/download/<int:template_id>', methods=['GET'])
def download_template_by_id(template_id):
    """Download an Excel template generated from template_id's fields_json."""
    if 'user' not in session:
        return jsonify({'success': False, 'message': '未登录'}), 401
    
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        cursor.execute("SELECT template_name, fields_json FROM templates WHERE template_id = %s", (template_id,))
        template_data = cursor.fetchone()

        if not template_data:
            return jsonify({'success': False, 'message': '模板未找到'}), 404
        
        template_name = template_data['template_name']
        fields_json = json.loads(template_data['fields_json']) # Parse fields JSON

        output_excel = generate_excel_template_from_json(fields_json)
        
        date_str = datetime.now().strftime("%Y%m%d")
        download_name = f"{template_name}_模板_{date_str}.xlsx"
        
        return send_file(
            output_excel,
            as_attachment=True,
            download_name=download_name,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        logging.error(f"Error downloading template {template_id}: {e}")
        return jsonify({'success': False, 'message': f'下载模板失败: {str(e)}'}), 500
    finally:
        if cursor:
            cursor.close()

@app.route('/api/templates/upload', methods=['POST'])
def upload_template():
    """Upload/update a template definition (fields_json, required_fields_json) to the database."""
    if session.get('role') != '管理员':
        return jsonify({'success': False, 'message': '权限不足'}), 403
    
    data = request.get_json()
    template_id = data.get('template_id') # Optional: if updating existing
    template_type = data.get('template_type')
    subtype = data.get('subtype')
    template_name = data.get('template_name')
    fields_json_str = data.get('fields_json')
    required_fields_json_str = data.get('required_fields_json')

    if not all([template_type, template_name, fields_json_str, required_fields_json_str]):
        return jsonify({'success': False, 'message': '缺少必要字段 (模板类型, 名称, 字段JSON, 必填字段JSON)'}), 400

    try:
        # Validate JSONs
        fields_json_parsed = json.loads(fields_json_str)
        required_fields_json_parsed = json.loads(required_fields_json_str)
    except json.JSONDecodeError:
        return jsonify({'success': False, 'message': '字段JSON或必填字段JSON格式无效'}), 400

    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor()

        if template_id: # Update existing template
            cursor.execute("UPDATE templates SET template_type = %s, subtype = %s, template_name = %s, fields_json = %s, required_fields_json = %s WHERE template_id = %s",
                           (template_type, subtype, template_name, fields_json_str, required_fields_json_str, template_id))
            conn.commit()
            if cursor.rowcount == 0:
                return jsonify({'success': False, 'message': '模板未找到或没有更改'}), 404
            return jsonify({'success': True, 'message': '模板更新成功'})
        else: # Add new template
            # Check for existing template with same type and subtype
            cursor.execute("SELECT template_id FROM templates WHERE template_type = %s AND (subtype = %s OR (subtype IS NULL AND %s IS NULL))",
                           (template_type, subtype, subtype))
            if cursor.fetchone():
                return jsonify({'success': False, 'message': '已存在相同类型和子类型的模板，请尝试更新'}), 409

            cursor.execute("INSERT INTO templates (template_type, subtype, template_name, fields_json, required_fields_json) VALUES (%s, %s, %s, %s, %s)",
                           (template_type, subtype, template_name, fields_json_str, required_fields_json_str))
            conn.commit()
            return jsonify({'success': True, 'message': '模板添加成功', 'template_id': cursor.lastrowid})

    except mysql.connector.Error as err:
        logging.error(f"Database error in upload_template: {err}", exc_info=True)
        return jsonify({'success': False, 'message': f'数据库操作失败: {err.msg}'}), 500
    except Exception as e:
        logging.error(f"Error in upload_template: {e}", exc_info=True)
        return jsonify({'success': False, 'message': f'服务器内部错误: {str(e)}'}), 500
    finally:
        if cursor:
            cursor.close()

if __name__ == '__main__':
    # For initial setup, ensure your 'users' table has a 'password_hash' column
    # where you manually insert the plaintext password you want to use.
    # Example for 'users' table (via MySQL client):
    # INSERT INTO users (username, password_hash, role, project) VALUES ('admin', 'your_plaintext_password_here', '管理员', '项目A');
    app.run(host='0.0.0.0', port=5000, debug=True)
