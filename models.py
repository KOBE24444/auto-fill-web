# -*- coding: utf-8 -*-
"""
数据库模型定义 - 自动填表小助手
使用 SQLAlchemy ORM 定义数据库结构
"""

from datetime import datetime
from flask_sqlalchemy import SQLAlchemy

# 创建 SQLAlchemy 实例（在 app.py 中绑定到 Flask 应用）
db = SQLAlchemy()


class User(db.Model):
    """用户基本信息表 - 存储个人信息"""
    __tablename__ = 'users'

    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False, default='')          # 姓名
    unit = db.Column(db.String(200), nullable=False, default='')          # 单位/机构
    email = db.Column(db.String(120), nullable=False, default='')         # 邮箱
    phone = db.Column(db.String(20), nullable=False, default='')          # 联系电话
    title = db.Column(db.String(100), nullable=False, default='')         # 职称
    research_area = db.Column(db.String(500), nullable=False, default='') # 研究方向
    education = db.Column(db.Text, nullable=False, default='')            # 学历/教育背景
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    # 关联关系
    projects = db.relationship('Project', backref='user', lazy=True, cascade='all, delete-orphan')
    papers = db.relationship('Paper', backref='user', lazy=True, cascade='all, delete-orphan')
    patents = db.relationship('Patent', backref='user', lazy=True, cascade='all, delete-orphan')

    def to_dict(self):
        """转换为字典，方便 JSON 序列化"""
        return {
            'id': self.id,
            'name': self.name,
            'unit': self.unit,
            'email': self.email,
            'phone': self.phone,
            'title': self.title,
            'research_area': self.research_area,
            'education': self.education,
        }

    def __repr__(self):
        return f'<User {self.name}>'


class Project(db.Model):
    """项目列表表 - 存储用户承担的科研项目"""
    __tablename__ = 'projects'

    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    name = db.Column(db.String(300), nullable=False, default='')      # 项目名称
    description = db.Column(db.Text, default='')                       # 项目描述
    period = db.Column(db.String(100), default='')                     # 项目起止时间
    funding = db.Column(db.String(200), default='')                    # 资助来源/经费
    role = db.Column(db.String(100), default='')                       # 担任角色
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            'id': self.id,
            'name': self.name,
            'description': self.description,
            'period': self.period,
            'funding': self.funding,
            'role': self.role,
        }

    def __repr__(self):
        return f'<Project {self.name}>'


class Paper(db.Model):
    """论文列表表 - 存储发表的学术论文"""
    __tablename__ = 'papers'

    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    title = db.Column(db.String(500), nullable=False, default='')   # 论文题目
    authors = db.Column(db.String(300), default='')                  # 作者列表
    journal = db.Column(db.String(200), default='')                  # 期刊/会议名称
    year = db.Column(db.String(10), default='')                      # 发表年份
    doi = db.Column(db.String(200), default='')                      # DOI 号
    citations = db.Column(db.Integer, default=0)                     # 引用次数
    source = db.Column(db.String(50), default='manual')              # 来源：manual/scholar
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            'id': self.id,
            'title': self.title,
            'authors': self.authors,
            'journal': self.journal,
            'year': self.year,
            'doi': self.doi,
            'citations': self.citations,
            'source': self.source,
        }

    def __repr__(self):
        return f'<Paper {self.title[:50]}>'


class Patent(db.Model):
    """专利列表表 - 存储申请/授权的专利"""
    __tablename__ = 'patents'

    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    title = db.Column(db.String(300), nullable=False, default='')    # 专利名称
    inventors = db.Column(db.String(300), default='')                # 发明人列表
    number = db.Column(db.String(100), default='')                   # 专利号
    year = db.Column(db.String(10), default='')                      # 申请/授权年份
    patent_type = db.Column(db.String(50), default='')               # 专利类型（发明/实用新型等）
    status = db.Column(db.String(50), default='')                    # 状态（申请中/已授权）
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            'id': self.id,
            'title': self.title,
            'inventors': self.inventors,
            'number': self.number,
            'year': self.year,
            'patent_type': self.patent_type,
            'status': self.status,
        }

    def __repr__(self):
        return f'<Patent {self.title[:50]}>'
