# -*- coding: utf-8 -*-
"""
配置文件 - 自动填表小助手
包含所有全局配置项，修改这里即可调整应用行为
"""

import os

# 项目根目录
BASE_DIR = os.path.abspath(os.path.dirname(__file__))


class Config:
    # ───── 安全配置 ─────
    SECRET_KEY = os.environ.get('SECRET_KEY') or 'auto-fill-secret-key-2024-change-in-prod'

    # ───── 数据库配置 ─────
    SQLALCHEMY_DATABASE_URI = 'sqlite:///' + os.path.join(BASE_DIR, 'instance', 'app.db')
    SQLALCHEMY_TRACK_MODIFICATIONS = False

    # ───── 文件上传配置 ─────
    UPLOAD_FOLDER = os.path.join(BASE_DIR, 'uploads')
    OUTPUT_FOLDER = os.path.join(BASE_DIR, 'outputs')
    # 允许上传的文件类型
    ALLOWED_EXTENSIONS = {'docx', 'xlsx'}
    # 最大文件大小：16MB
    MAX_CONTENT_LENGTH = 16 * 1024 * 1024

    # ───── 服务器配置 ─────
    HOST = '0.0.0.0'
    PORT = 5000
    DEBUG = True

    # ───── 日志配置 ─────
    LOG_LEVEL = 'INFO'
    LOG_FILE = os.path.join(BASE_DIR, 'app.log')
