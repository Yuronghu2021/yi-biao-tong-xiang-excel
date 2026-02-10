# config.py
import os

# Flask 应用密钥 (建议从环境变量读取，或在生产环境中设置强随机值)
SECRET_KEY = os.getenv('FLASK_SECRET_KEY', 'your_secure_secret_key_here_from_file_or_env')

# 文件上传目录
UPLOAD_FOLDER = os.getenv('UPLOAD_FOLDER', '/opt/excel_tools/uploads')

# 允许的文件扩展名 (逗号分隔的字符串，代码中会将其转换为集合)
ALLOWED_EXTENSIONS = os.getenv('ALLOWED_EXTENSIONS', 'xlsx,xls,zip')

# 数据库连接URI (强烈建议从环境变量读取，尤其是密码)
DATABASE_URI = os.getenv('DATABASE_URI', 'mysql://root:Infra5%40Gep0int@10.94.187.220:3306/excel_tools')

# 自动删除上传文件的时间 (分钟)
AUTO_DELETE_MINUTES = int(os.getenv('AUTO_DELETE_MINUTES', '30'))

# 是否自动重载模板 (开发时开启，生产环境建议关闭)
TEMPLATES_AUTO_RELOAD = os.getenv('TEMPLATES_AUTO_RELOAD', 'True').lower() == 'true'

# 字段相似度匹配阈值 (用于模糊匹配)
SIMILARITY_THRESHOLD = float(os.getenv('SIMILARITY_THRESHOLD', '0.3'))

# 单个Excel Sheet最大行数 (用于文件切割)
MAX_ROWS_PER_SHEET = int(os.getenv('MAX_ROWS_PER_SHEET', '15000'))

# 日志级别 (例如: DEBUG, INFO, WARNING, ERROR, CRITICAL)
LOGGING_LEVEL = os.getenv('LOGGING_LEVEL', 'INFO').upper() # 新增
# 日志格式
LOGGING_FORMAT = os.getenv('LOGGING_FORMAT', '%(asctime)s - %(levelname)s - %(message)s') # 新增