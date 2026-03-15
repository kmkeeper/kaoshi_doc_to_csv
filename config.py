"""
Description:
Version: 2.0
Author: lfz
Date: 2026-03-14 09:21:46
LastEditors: lfz
LastEditTime: 2026-03-14 10:00:28
"""

import configparser

# 加载配置文件
def load_config():
    config = configparser.ConfigParser()
    config.read('settings.ini', encoding='utf-8')
    return config

config = load_config()

# 豆包火山API配置
API_KEY = config.get('API', 'api_key')
API_URL = config.get('API', 'api_url')

# 模型配置
MODEL_NAME = config.get('API', 'model_name')

# 系统提示词
SYSTEM_PROMPT = config.get('SystemPrompt', 'system_prompt')
