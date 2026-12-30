# -*- coding: utf-8 -*-
"""PC微信OCR识别推送配置"""
# 消息日志文件（JSONL 格式，每行一条 JSON）
LOG_FILE = "messages.log"

# ---- 推送到物业收费系统 ----
# 留空 FEE_APP_URL 则不推送；token 必须与收费系统 notify.token 一致
FEE_APP_URL = "http://127.0.0.1:5000/api/notify"
FEE_APP_TOKEN = "b7e2f4a91c6348d0a5e8f2c7d913b6ae"
