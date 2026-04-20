# -*- coding: utf-8 -*-
"""
Flask 主程序 - 自动填表小助手
包含所有路由和业务逻辑
"""

import os
import re
import json
import logging
from datetime import datetime
from flask import (Flask, render_template, request, redirect, url_for,
                   flash, send_from_directory, jsonify, session)
from werkzeug.utils import secure_filename
from werkzeug.exceptions import RequestEntityTooLarge

from config import Config
from models import db, User, Project, Paper, Patent

# ─────────────────────────────────────
# 应用初始化
# ─────────────────────────────────────
app = Flask(__name__)
app.config.from_object(Config)

# 初始化数据库
db.init_app(app)

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler(app.config['LOG_FILE'], encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


# ─────────────────────────────────────
# 工具函数
# ─────────────────────────────────────

def allowed_file(filename):
    """检查文件类型是否允许上传"""
    return ('.' in filename and
            filename.rsplit('.', 1)[1].lower() in app.config['ALLOWED_EXTENSIONS'])


def get_or_create_user():
    """获取或创建默认用户（本应用为单用户模式）"""
    user = User.query.first()
    if not user:
        user = User()
        db.session.add(user)
        db.session.commit()
        logger.info("创建了新的默认用户")
    return user


def extract_placeholders_from_docx(filepath):
    """从 Word 文档中提取所有占位符（格式：{{字段名}}）"""
    from docx import Document
    placeholders = set()
    doc = Document(filepath)

    # 扫描段落
    for para in doc.paragraphs:
        found = re.findall(r'\{\{([^}]+)\}\}', para.text)
        placeholders.update(found)

    # 扫描表格
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    found = re.findall(r'\{\{([^}]+)\}\}', para.text)
                    placeholders.update(found)

    return list(placeholders)


def extract_placeholders_from_xlsx(filepath):
    """从 Excel 文档中提取所有占位符"""
    import openpyxl
    placeholders = set()
    wb = openpyxl.load_workbook(filepath)

    for sheet in wb.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value and isinstance(cell.value, str):
                    found = re.findall(r'\{\{([^}]+)\}\}', cell.value)
                    placeholders.update(found)

    return list(placeholders)


def build_fill_data(user):
    """构建填充数据字典，将用户信息映射到占位符"""
    data = {
        # 基本信息
        '姓名': user.name,
        'name': user.name,
        '单位': user.unit,
        'unit': user.unit,
        '邮箱': user.email,
        'email': user.email,
        '联系电话': user.phone,
        'phone': user.phone,
        '职称': user.title,
        'title': user.title,
        '研究方向': user.research_area,
        '日期': datetime.now().strftime('%Y年%m月%d日'),
        'date': datetime.now().strftime('%Y-%m-%d'),
        '年份': datetime.now().strftime('%Y'),
        'year': datetime.now().strftime('%Y'),
    }

    # 项目列表（生成多行文本）
    if user.projects:
        project_lines = []
        for i, p in enumerate(user.projects, 1):
            line = f"{i}. {p.name}"
            if p.period:
                line += f"（{p.period}）"
            if p.role:
                line += f"，{p.role}"
            project_lines.append(line)
        data['项目列表'] = '\n'.join(project_lines)
        data['projects'] = data['项目列表']
        # 第一个项目单独映射
        if user.projects:
            data['项目名称'] = user.projects[0].name
    else:
        data['项目列表'] = ''
        data['projects'] = ''

    # 论文列表
    if user.papers:
        paper_lines = []
        for i, p in enumerate(user.papers, 1):
            line = f"{i}. {p.title}"
            if p.authors:
                line += f"，{p.authors}"
            if p.journal:
                line += f"，《{p.journal}》"
            if p.year:
                line += f"，{p.year}"
            paper_lines.append(line)
        data['论文列表'] = '\n'.join(paper_lines)
        data['papers'] = data['论文列表']
    else:
        data['论文列表'] = ''
        data['papers'] = ''

    # 专利列表
    if user.patents:
        patent_lines = []
        for i, p in enumerate(user.patents, 1):
            line = f"{i}. {p.title}"
            if p.number:
                line += f"，专利号：{p.number}"
            if p.status:
                line += f"，{p.status}"
            patent_lines.append(line)
        data['专利列表'] = '\n'.join(patent_lines)
        data['patents'] = data['专利列表']
    else:
        data['专利列表'] = ''
        data['patents'] = ''

    return data


def fill_docx(input_path, output_path, fill_data):
    """填充 Word 文档中的占位符"""
    from docx import Document
    from docx.oxml.ns import qn
    from copy import deepcopy
    import copy

    doc = Document(input_path)

    def replace_in_paragraph(para, data):
        """在段落中替换占位符，保留原有格式"""
        full_text = para.text
        if '{{' not in full_text:
            return

        # 提取所有 run 的文本并合并处理
        for key, value in data.items():
            placeholder = '{{' + key + '}}'
            if placeholder in full_text:
                # 逐个 run 替换
                for run in para.runs:
                    if placeholder in run.text:
                        run.text = run.text.replace(placeholder, str(value))

                # 如果 runs 之间被分割，重新处理
                full_text = para.text
                if placeholder in full_text:
                    # 收集所有 runs 文本
                    combined = ''.join(r.text for r in para.runs)
                    if placeholder in combined:
                        combined = combined.replace(placeholder, str(value))
                        # 将替换后的文本分配回第一个 run，清空其余
                        if para.runs:
                            para.runs[0].text = combined
                            for run in para.runs[1:]:
                                run.text = ''

    # 处理正文段落
    for para in doc.paragraphs:
        replace_in_paragraph(para, fill_data)

    # 处理表格
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    replace_in_paragraph(para, fill_data)

    # 处理页眉页脚
    for section in doc.sections:
        for para in section.header.paragraphs:
            replace_in_paragraph(para, fill_data)
        for para in section.footer.paragraphs:
            replace_in_paragraph(para, fill_data)

    doc.save(output_path)
    logger.info(f"Word 文件填充完成：{output_path}")


def fill_xlsx(input_path, output_path, fill_data):
    """填充 Excel 文档中的占位符"""
    import openpyxl
    wb = openpyxl.load_workbook(input_path)

    for sheet in wb.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value and isinstance(cell.value, str):
                    new_value = cell.value
                    for key, value in fill_data.items():
                        placeholder = '{{' + key + '}}'
                        if placeholder in new_value:
                            new_value = new_value.replace(placeholder, str(value))
                    cell.value = new_value

    wb.save(output_path)
    logger.info(f"Excel 文件填充完成：{output_path}")


# ─────────────────────────────────────
# 路由定义
# ─────────────────────────────────────

@app.route('/')
def index():
    """首页 - 展示功能入口"""
    user = get_or_create_user()
    # 统计信息
    stats = {
        'projects': len(user.projects),
        'papers': len(user.papers),
        'patents': len(user.patents),
        'profile_complete': bool(user.name and user.unit),
    }
    return render_template('index.html', user=user, stats=stats)


# ─── 上传与填表 ───

@app.route('/upload', methods=['GET', 'POST'])
def upload():
    """上传模板页面 & 处理上传"""
    if request.method == 'GET':
        return render_template('upload.html')

    # POST：处理文件上传
    if 'file' not in request.files:
        flash('请选择要上传的文件', 'danger')
        return redirect(url_for('upload'))

    file = request.files['file']
    if file.filename == '':
        flash('文件名为空，请重新选择', 'danger')
        return redirect(url_for('upload'))

    if not allowed_file(file.filename):
        flash('不支持该文件类型，请上传 .docx 或 .xlsx 文件', 'warning')
        return redirect(url_for('upload'))

    # 安全保存文件
    filename = secure_filename(file.filename)
    # 防止文件名冲突：加时间戳前缀
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S_')
    save_filename = timestamp + filename
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], save_filename)
    file.save(filepath)
    logger.info(f"文件上传成功：{save_filename}")

    # 扫描占位符
    try:
        ext = filename.rsplit('.', 1)[1].lower()
        if ext == 'docx':
            placeholders = extract_placeholders_from_docx(filepath)
        else:
            placeholders = extract_placeholders_from_xlsx(filepath)
        flash(f'文件上传成功！检测到 {len(placeholders)} 个占位符', 'success')
    except Exception as e:
        logger.error(f"扫描占位符失败：{e}")
        placeholders = []
        flash(f'文件上传成功，但扫描占位符时出错：{str(e)}', 'warning')

    # 存入 session 供填表使用
    session['uploaded_file'] = save_filename
    session['placeholders'] = placeholders
    return render_template('upload.html', uploaded=True, filename=filename,
                           save_filename=save_filename, placeholders=placeholders)


@app.route('/fill', methods=['POST'])
def fill():
    """执行填表操作"""
    filename = request.form.get('filename') or session.get('uploaded_file')
    if not filename:
        flash('未找到上传的文件，请重新上传', 'danger')
        return redirect(url_for('upload'))

    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    if not os.path.exists(filepath):
        flash('文件已失效，请重新上传', 'danger')
        return redirect(url_for('upload'))

    user = get_or_create_user()
    fill_data = build_fill_data(user)

    # 生成输出文件名
    original_name = filename[16:] if len(filename) > 16 else filename  # 去掉时间戳前缀
    output_filename = '已填充_' + original_name
    output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)

    try:
        ext = filename.rsplit('.', 1)[1].lower()
        if ext == 'docx':
            fill_docx(filepath, output_path, fill_data)
        else:
            fill_xlsx(filepath, output_path, fill_data)

        flash(f'填表完成！文件已生成：{output_filename}', 'success')
        session['result_file'] = output_filename
        return redirect(url_for('result'))

    except Exception as e:
        logger.error(f"填表失败：{e}", exc_info=True)
        flash(f'填表过程中发生错误：{str(e)}', 'danger')
        return redirect(url_for('upload'))


# ─── 个人信息管理 ───

@app.route('/profile', methods=['GET', 'POST'])
def profile():
    """个人信息管理页面"""
    user = get_or_create_user()

    if request.method == 'POST':
        action = request.form.get('action', 'save')

        if action == 'save':
            # 保存基本信息
            user.name = request.form.get('name', '').strip()
            user.unit = request.form.get('unit', '').strip()
            user.email = request.form.get('email', '').strip()
            user.phone = request.form.get('phone', '').strip()
            user.title = request.form.get('title', '').strip()
            user.research_area = request.form.get('research_area', '').strip()
            user.education = request.form.get('education', '').strip()

            # 保存项目列表（JSON 格式传入）
            projects_json = request.form.get('projects_json', '[]')
            try:
                projects_data = json.loads(projects_json)
                # 清除旧数据
                Project.query.filter_by(user_id=user.id).delete()
                for p in projects_data:
                    if p.get('name', '').strip():
                        proj = Project(
                            user_id=user.id,
                            name=p.get('name', ''),
                            description=p.get('description', ''),
                            period=p.get('period', ''),
                            funding=p.get('funding', ''),
                            role=p.get('role', ''),
                        )
                        db.session.add(proj)
            except json.JSONDecodeError:
                logger.warning("解析项目 JSON 数据失败")

            # 保存论文列表
            papers_json = request.form.get('papers_json', '[]')
            try:
                papers_data = json.loads(papers_json)
                Paper.query.filter_by(user_id=user.id).delete()
                for p in papers_data:
                    if p.get('title', '').strip():
                        paper = Paper(
                            user_id=user.id,
                            title=p.get('title', ''),
                            authors=p.get('authors', ''),
                            journal=p.get('journal', ''),
                            year=p.get('year', ''),
                            doi=p.get('doi', ''),
                            citations=int(p.get('citations', 0) or 0),
                            source=p.get('source', 'manual'),
                        )
                        db.session.add(paper)
            except json.JSONDecodeError:
                logger.warning("解析论文 JSON 数据失败")

            # 保存专利列表
            patents_json = request.form.get('patents_json', '[]')
            try:
                patents_data = json.loads(patents_json)
                Patent.query.filter_by(user_id=user.id).delete()
                for p in patents_data:
                    if p.get('title', '').strip():
                        patent = Patent(
                            user_id=user.id,
                            title=p.get('title', ''),
                            inventors=p.get('inventors', ''),
                            number=p.get('number', ''),
                            year=p.get('year', ''),
                            patent_type=p.get('patent_type', ''),
                            status=p.get('status', ''),
                        )
                        db.session.add(patent)
            except json.JSONDecodeError:
                logger.warning("解析专利 JSON 数据失败")

            user.updated_at = datetime.utcnow()
            db.session.commit()
            logger.info(f"用户信息已保存：{user.name}")
            flash('个人信息保存成功！', 'success')
            return redirect(url_for('profile'))

    return render_template('profile.html',
                           user=user,
                           projects=user.projects,
                           papers=user.papers,
                           patents=user.patents)


@app.route('/api/profile', methods=['GET'])
def api_profile():
    """API：获取用户信息（JSON 格式，供前端动态加载）"""
    user = get_or_create_user()
    return jsonify({
        'user': user.to_dict(),
        'projects': [p.to_dict() for p in user.projects],
        'papers': [p.to_dict() for p in user.papers],
        'patents': [p.to_dict() for p in user.patents],
    })


# ─── 谷歌学术同步 ───

@app.route('/sync', methods=['GET'])
def sync_page():
    """谷歌学术同步页面"""
    user = get_or_create_user()
    return render_template('sync.html', user=user)


@app.route('/sync', methods=['POST'])
def sync():
    """执行谷歌学术同步"""
    scholar_url = request.form.get('scholar_url', '').strip()
    if not scholar_url:
        return jsonify({'success': False, 'message': '请提供谷歌学术主页 URL'})

    # 验证 URL 格式
    if 'scholar.google' not in scholar_url:
        return jsonify({'success': False, 'message': 'URL 格式不正确，请提供谷歌学术作者主页链接'})

    try:
        papers = _fetch_scholar_papers(scholar_url)
        if not papers:
            return jsonify({'success': False, 'message': '未能抓取到论文数据，请检查 URL 是否正确或网络是否可用'})

        # 保存到数据库
        user = get_or_create_user()
        added = 0
        for paper_data in papers:
            # 检查是否已存在（按标题去重）
            existing = Paper.query.filter_by(
                user_id=user.id,
                title=paper_data['title']
            ).first()
            if not existing:
                paper = Paper(
                    user_id=user.id,
                    title=paper_data.get('title', ''),
                    authors=paper_data.get('authors', ''),
                    journal=paper_data.get('journal', ''),
                    year=str(paper_data.get('year', '')),
                    citations=int(paper_data.get('citations', 0) or 0),
                    source='scholar',
                )
                db.session.add(paper)
                added += 1

        db.session.commit()
        logger.info(f"谷歌学术同步完成，新增 {added} 篇论文")
        return jsonify({
            'success': True,
            'message': f'同步成功！共抓取 {len(papers)} 篇论文，新增 {added} 篇',
            'total': len(papers),
            'added': added,
            'papers': papers[:5]  # 只返回前5篇预览
        })

    except ImportError:
        return jsonify({
            'success': False,
            'message': '缺少 scholarly 库，请运行：pip install scholarly'
        })
    except Exception as e:
        logger.error(f"谷歌学术同步失败：{e}", exc_info=True)
        # 尝试备用抓取方案
        try:
            papers = _fetch_scholar_papers_fallback(scholar_url)
            if papers:
                user = get_or_create_user()
                added = 0
                for paper_data in papers:
                    existing = Paper.query.filter_by(user_id=user.id, title=paper_data['title']).first()
                    if not existing:
                        paper = Paper(
                            user_id=user.id,
                            title=paper_data.get('title', ''),
                            authors=paper_data.get('authors', ''),
                            journal=paper_data.get('journal', ''),
                            year=str(paper_data.get('year', '')),
                            citations=int(paper_data.get('citations', 0) or 0),
                            source='scholar',
                        )
                        db.session.add(paper)
                        added += 1
                db.session.commit()
                return jsonify({
                    'success': True,
                    'message': f'同步成功（备用方案）！共抓取 {len(papers)} 篇，新增 {added} 篇',
                    'total': len(papers),
                    'added': added,
                    'papers': papers[:5]
                })
        except Exception as e2:
            logger.error(f"备用方案也失败：{e2}")

        return jsonify({
            'success': False,
            'message': f'同步失败：{str(e)}\n可能原因：网络受限或谷歌学术需要代理访问'
        })


def _fetch_scholar_papers(scholar_url):
    """使用 scholarly 库抓取谷歌学术论文"""
    from scholarly import scholarly as s
    import re

    # 从 URL 提取 user_id
    match = re.search(r'user=([^&]+)', scholar_url)
    if not match:
        raise ValueError("无法从 URL 中提取用户 ID")

    user_id = match.group(1)
    author = s.search_author_id(user_id)
    author = s.fill(author, sections=['publications'])

    papers = []
    for pub in author.get('publications', []):
        bib = pub.get('bib', {})
        papers.append({
            'title': bib.get('title', ''),
            'authors': bib.get('author', ''),
            'journal': bib.get('venue', '') or bib.get('journal', ''),
            'year': bib.get('pub_year', ''),
            'citations': pub.get('num_citations', 0),
        })
    return papers


def _fetch_scholar_papers_fallback(scholar_url):
    """备用方案：使用 BeautifulSoup 直接爬取"""
    import requests
    from bs4 import BeautifulSoup

    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
    }
    resp = requests.get(scholar_url, headers=headers, timeout=15)
    resp.raise_for_status()

    soup = BeautifulSoup(resp.text, 'html.parser')
    papers = []

    # 解析论文列表
    for item in soup.select('.gsc_a_tr'):
        title_el = item.select_one('.gsc_a_at')
        journal_el = item.select_one('.gs_gray:last-child')
        year_el = item.select_one('.gsc_a_y span')
        cite_el = item.select_one('.gsc_a_ac')

        if title_el:
            papers.append({
                'title': title_el.get_text(strip=True),
                'authors': '',
                'journal': journal_el.get_text(strip=True) if journal_el else '',
                'year': year_el.get_text(strip=True) if year_el else '',
                'citations': int(cite_el.get_text(strip=True) or 0) if cite_el else 0,
            })

    return papers


# ─── 结果页面 ───

@app.route('/result')
def result():
    """填表结果页面"""
    # 列出所有输出文件
    output_dir = app.config['OUTPUT_FOLDER']
    files = []
    if os.path.exists(output_dir):
        for f in sorted(os.listdir(output_dir), key=lambda x: os.path.getmtime(
                os.path.join(output_dir, x)), reverse=True):
            if f.endswith(('.docx', '.xlsx')):
                fpath = os.path.join(output_dir, f)
                files.append({
                    'name': f,
                    'size': os.path.getsize(fpath),
                    'mtime': datetime.fromtimestamp(os.path.getmtime(fpath)).strftime('%Y-%m-%d %H:%M'),
                    'ext': f.rsplit('.', 1)[1].lower() if '.' in f else '',
                })

    return render_template('result.html', files=files)


@app.route('/download/<path:filename>')
def download(filename):
    """下载文件"""
    output_dir = app.config['OUTPUT_FOLDER']
    filepath = os.path.join(output_dir, filename)
    if not os.path.exists(filepath):
        flash('文件不存在或已被删除', 'danger')
        return redirect(url_for('result'))
    logger.info(f"用户下载文件：{filename}")
    return send_from_directory(output_dir, filename, as_attachment=True)


@app.route('/delete_output/<path:filename>', methods=['POST'])
def delete_output(filename):
    """删除输出文件"""
    output_dir = app.config['OUTPUT_FOLDER']
    filepath = os.path.join(output_dir, filename)
    if os.path.exists(filepath):
        os.remove(filepath)
        flash(f'文件 {filename} 已删除', 'success')
    else:
        flash('文件不存在', 'warning')
    return redirect(url_for('result'))


# ─── 扫描占位符 API ───

@app.route('/api/scan', methods=['POST'])
def api_scan():
    """API：扫描上传文件中的占位符"""
    if 'file' not in request.files:
        return jsonify({'success': False, 'message': '未收到文件'})

    file = request.files['file']
    if not allowed_file(file.filename):
        return jsonify({'success': False, 'message': '不支持的文件类型'})

    filename = secure_filename(file.filename)
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S_')
    save_filename = timestamp + filename
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], save_filename)
    file.save(filepath)

    try:
        ext = filename.rsplit('.', 1)[1].lower()
        if ext == 'docx':
            placeholders = extract_placeholders_from_docx(filepath)
        else:
            placeholders = extract_placeholders_from_xlsx(filepath)

        return jsonify({
            'success': True,
            'filename': save_filename,
            'placeholders': placeholders,
            'count': len(placeholders)
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)})


# ─────────────────────────────────────
# 错误处理
# ─────────────────────────────────────

@app.errorhandler(404)
def not_found(e):
    return render_template('error.html', code=404, message='页面未找到'), 404


@app.errorhandler(413)
def too_large(e):
    flash('文件太大，最大支持 16MB', 'danger')
    return redirect(url_for('upload'))


@app.errorhandler(500)
def server_error(e):
    logger.error(f"服务器内部错误：{e}")
    return render_template('error.html', code=500, message='服务器内部错误'), 500


# ─────────────────────────────────────
# 初始化数据库并启动
# ─────────────────────────────────────

def init_db():
    """初始化数据库（首次运行时创建表）"""
    with app.app_context():
        db.create_all()
        # 确保存在默认用户
        get_or_create_user()
        logger.info("数据库初始化完成")


if __name__ == '__main__':
    # 确保上传和输出目录存在
    os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
    os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)
    os.makedirs(os.path.join(os.path.dirname(__file__), 'instance'), exist_ok=True)

    init_db()
    logger.info(f"自动填表小助手启动，访问：http://localhost:{app.config['PORT']}")
    app.run(
        host=app.config['HOST'],
        port=app.config['PORT'],
        debug=app.config['DEBUG'],
        use_reloader=False
    )
