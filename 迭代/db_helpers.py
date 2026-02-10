# tools/db_helpers.py
import mysql.connector
# import configparser # 不再需要 configparser 导入
import os
from urllib.parse import urlparse
import logging

app_config = None # Will be set by app.py

def set_app_config(config):
    """Sets the Flask application config globally for db helpers."""
    global app_config
    app_config = config

def get_db_connection():
    """
    建立数据库连接。
    从全局的 Flask 应用配置中获取数据库URI。
    
    Returns:
        mysql.connector.connection.MySQLConnection: 数据库连接对象。
    
    Raises:
        Exception: 如果无法连接到数据库。
    """
    if app_config is None:
        logging.error("app_config is not set in db_helpers. Please call set_app_config first.")
        raise RuntimeError("Application configuration not set for database helpers.")

    try:
        # 从 app_config 中获取 DATABASE_URI
        db_uri = urlparse(app_config['DATABASE_URI']) # 从 app_config 获取
        
        username = db_uri.username
        password = db_uri.password
        host = db_uri.hostname
        port = db_uri.port if db_uri.port else 3306
        database = db_uri.path[1:] 
        
        conn = mysql.connector.connect(
            user=username,
            password=password,
            host=host,
            port=port,
            database=database,
            ssl_disabled=True # 根据您的DB配置调整
        )
        return conn
    except Exception as e:
        logging.error(f"Failed to connect to database: {e}")
        raise

def authenticate_user(username, password_hash_checker):
    """
    通过数据库验证用户凭据。
    
    Args:
        username (str): 用户名。
        password_hash_checker (function): 用于校验密码哈希的函数，如 werkzeug.security.check_password_hash。
    
    Returns:
        tuple: (role_name: str, user_id: int) 如果认证成功，否则 (None, None)。
    """
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        cursor.execute("""
            SELECT u.id, u.password_hash, r.role_name
            FROM users u
            JOIN roles r ON u.role_id = r.id
            WHERE u.username = %s
        """, (username,))
        user_record = cursor.fetchone()

        if user_record and password_hash_checker(user_record['password_hash'], password):
            return user_record['role_name'], user_record['id']
        return None, None
    except Exception as e:
        logging.error(f"Error during user authentication: {e}")
        return None, None
    finally:
        if cursor:
            cursor.close()
        if conn and conn.is_connected():
            conn.close()

def fetch_administrative_divisions():
    """
    从数据库获取行政区划数据。
    
    Returns:
        list: 包含行政区划字典的列表。
    """
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        cursor.execute("SELECT parent_code, parent_name, code, name, LENGTH(code) as code_length, sort_order, status FROM administrative_divisions ORDER BY code")
        divisions = cursor.fetchall()
        return divisions
    except Exception as e:
        logging.error(f"Failed to fetch administrative divisions: {e}")
        return []
    finally:
        if cursor:
            cursor.close()
        if conn and conn.is_connected():
            conn.close()

def get_template_by_name_or_type(template_type, sub_type=None):
    """
    根据类型和子类型从数据库获取模板及其字段信息。
    
    Args:
        template_type (str): 模板主类型 (e.g., 'resident', 'family', 'building', 'common').
        sub_type (str, optional): 模板子类型 (仅高频台账使用). Defaults to None.
    
    Returns:
        tuple: (template_info: dict, fields_info: list) 如果找到模板，否则 (None, None)。
    """
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)

        template_query = "SELECT id, template_name, template_type, sub_type, description FROM templates WHERE template_type = %s"
        params = [template_type]

        if template_type == 'common' and sub_type:
            template_query += " AND sub_type = %s"
            params.append(sub_type)
        else:
            # For non-common types, ensure sub_type is NULL or not considered
            template_query += " AND sub_type IS NULL"

        cursor.execute(template_query, tuple(params))
        template_info = cursor.fetchone()

        if template_info:
            fields_query = """
                SELECT field_name, is_required, data_type, validation_type, possible_mappings, sort_order
                FROM template_fields
                WHERE template_id = %s
                ORDER BY sort_order
            """
            cursor.execute(fields_query, (template_info['id'],))
            fields_info = cursor.fetchall()
            
            # Convert possible_mappings string to list
            for field in fields_info:
                if field['possible_mappings']:
                    field['possible_mappings'] = [s.strip() for s in field['possible_mappings'].split(',')]
                else:
                    field['possible_mappings'] = []
            
            return template_info, fields_info
        
        return None, None
    except Exception as e:
        logging.error(f"Failed to fetch template or fields: {e}")
        return None, None
    finally:
        if cursor:
            cursor.close()
        if conn and conn.is_connected():
            conn.close()

def get_all_templates_and_subtypes():
    """
    获取所有模板及其子类型，用于前端工具选择。
    
    Returns:
        list: 包含模板信息的列表。
    """
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        cursor.execute("SELECT template_name, template_type, sub_type FROM templates ORDER BY template_type, template_name")
        return cursor.fetchall()
    except Exception as e:
        logging.error(f"Failed to fetch all templates: {e}")
        return []
    finally:
        if cursor:
            cursor.close()
        if conn and conn.is_connected():
            conn.close()

def get_all_users():
    """
    获取所有用户及其角色信息。
    
    Returns:
        list: 用户列表。
    """
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        cursor.execute("""
            SELECT u.id, u.username, r.role_name, u.created_at, u.updated_at
            FROM users u JOIN roles r ON u.role_id = r.id
            ORDER BY u.created_at DESC
        """)
        return cursor.fetchall()
    except Exception as e:
        logging.error(f"Failed to fetch all users: {e}")
        return []
    finally:
        if cursor:
            cursor.close()
        if conn and conn.is_connected():
            conn.close()

def get_all_roles():
    """
    获取所有角色信息。
    
    Returns:
        list: 角色列表。
    """
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        cursor.execute("SELECT id, role_name, description FROM roles ORDER BY role_name")
        return cursor.fetchall()
    except Exception as e:
        logging.error(f"Failed to fetch all roles: {e}")
        return []
    finally:
        if cursor:
            cursor.close()
        if conn and conn.is_connected():
            conn.close()

def add_user_to_db(username, password_hash, role_id):
    """
    向数据库添加新用户。
    
    Args:
        username (str): 用户名。
        password_hash (str): 密码的哈希值。
        role_id (int): 角色ID。
    
    Returns:
        bool: True 如果添加成功，否则 False。
    """
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor()
        cursor.execute("INSERT INTO users (username, password_hash, role_id) VALUES (%s, %s, %s)",
                       (username, password_hash, role_id))
        conn.commit()
        return True
    except mysql.connector.IntegrityError as e:
        logging.error(f"IntegrityError when adding user {username}: {e}")
        if "Duplicate entry" in str(e) and "for key 'users.username'" in str(e):
            raise ValueError("用户名已存在。")
        raise
    except Exception as e:
        logging.error(f"Error adding user {username}: {e}")
        return False
    finally:
        if cursor:
            cursor.close()
        if conn and conn.is_connected():
            conn.close()

def update_user_in_db(user_id, username, password_hash, role_id):
    """
    更新数据库中的用户信息。
    
    Args:
        user_id (int): 用户ID。
        username (str): 新用户名。
        password_hash (str): 新密码的哈希值 (如果未改变则传入原哈希值或None)。
        role_id (int): 新角色ID。
    
    Returns:
        bool: True 如果更新成功，否则 False。
    """
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor()
        if password_hash:
            cursor.execute("UPDATE users SET username = %s, password_hash = %s, role_id = %s WHERE id = %s",
                           (username, password_hash, role_id, user_id))
        else:
            cursor.execute("UPDATE users SET username = %s, role_id = %s WHERE id = %s",
                           (username, role_id, user_id))
        conn.commit()
        return True
    except mysql.connector.IntegrityError as e:
        logging.error(f"IntegrityError when updating user {user_id}: {e}")
        if "Duplicate entry" in str(e) and "for key 'users.username'" in str(e):
            raise ValueError("用户名已存在。")
        raise
    except Exception as e:
        logging.error(f"Error updating user {user_id}: {e}")
        return False
    finally:
        if cursor:
            cursor.close()
        if conn and conn.is_connected():
            conn.close()

def delete_user_from_db(user_id):
    """
    从数据库删除用户。
    
    Args:
        user_id (int): 用户ID。
    
    Returns:
        bool: True 如果删除成功，否则 False。
    """
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor()
        cursor.execute("DELETE FROM users WHERE id = %s", (user_id,))
        conn.commit()
        return True
    except Exception as e:
        logging.error(f"Error deleting user {user_id}: {e}")
        return False
    finally:
        if cursor:
            cursor.close()
        if conn and conn.is_connected():
            conn.close()

def get_help_articles():
    """
    获取所有帮助文章/更新历史。
    
    Returns:
        list: 帮助文章列表。
    """
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        cursor.execute("SELECT id, version, update_remark, content, created_at FROM help_articles ORDER BY created_at DESC")
        articles = cursor.fetchall()
        for article in articles:
            if isinstance(article['created_at'], datetime):
                article['created_at'] = article['created_at'].strftime('%Y-%m-%d %H:%M:%S')
        return articles
    except Exception as e:
        logging.error(f"Failed to fetch help articles: {e}")
        return []
    finally:
        if cursor:
            cursor.close()
        if conn and conn.is_connected():
            conn.close()

def add_help_article_to_db(version, update_remark, content):
    """
    向数据库添加新的帮助文章。
    
    Args:
        version (str): 版本号。
        update_remark (str): 更新备注。
        content (str): 更新内容详情。
    
    Returns:
        bool: True 如果添加成功，否则 False。
    """
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor()
        cursor.execute("INSERT INTO help_articles (version, update_remark, content) VALUES (%s, %s, %s)",
                       (version, update_remark, content))
        conn.commit()
        return True
    except Exception as e:
        logging.error(f"Error adding help article: {e}")
        return False
    finally:
        if cursor:
            cursor.close()
        if conn and conn.is_connected():
            conn.close()

def update_help_article_in_db(article_id, version, update_remark, content):
    """
    更新数据库中的帮助文章。
    
    Args:
        article_id (int): 文章ID。
        version (str): 新版本号。
        update_remark (str): 新更新备注。
        content (str): 新更新内容详情。
    
    Returns:
        bool: True 如果更新成功，否则 False。
    """
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor()
        cursor.execute("UPDATE help_articles SET version = %s, update_remark = %s, content = %s WHERE id = %s",
                       (version, update_remark, content, article_id))
        conn.commit()
        return True
    except Exception as e:
        logging.error(f"Error updating help article {article_id}: {e}")
        return False
    finally:
        if cursor:
            cursor.close()
        if conn and conn.is_connected():
            conn.close()

def delete_help_article_from_db(article_id):
    """
    从数据库删除帮助文章。
    
    Args:
        article_id (int): 文章ID。
    
    Returns:
        bool: True 如果删除成功，否则 False。
    """
    conn = None
    cursor = None
    try:
        conn = get_db_connection()
        cursor = conn.cursor()
        cursor.execute("DELETE FROM help_articles WHERE id = %s", (article_id,))
        conn.commit()
        return True
    except Exception as e:
        logging.error(f"Error deleting help article {article_id}: {e}")
        return False
    finally:
        if cursor:
            cursor.close()
        if conn and conn.is_connected():
            conn.close()
