#!/bin/bash

# 激活虚拟环境
source /opt/excel_tools/venv/bin/activate

# 启动Gunicorn
gunicorn -w 4 -b 127.0.0.1:8000 app:app \
  --access-logfile - \
  --error-logfile - \
  --log-level info \
  --timeout 300