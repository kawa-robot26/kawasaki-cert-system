from flask import Flask, render_template_string, request, redirect, flash, send_file, url_for, session
import sqlite3
import datetime
import os
import pandas as pd
import re
from werkzeug.utils import secure_filename
import tempfile
from collections import defaultdict

# ==============================
# 云端部署专用路径（自动创建）
# ==============================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SHARE_BASE = os.path.join(BASE_DIR, "cer_system_data")

if not os.path.exists(SHARE_BASE):
    os.makedirs(SHARE_BASE)

UPLOAD_FOLDER = os.path.join(SHARE_BASE, 'cert_files')
DB_PATH = os.path.join(SHARE_BASE, 'cert.db')

if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)

ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'pdf', 'xlsx', 'xls'}

app = Flask(__name__)
app.secret_key = 'cert_system_2025_cloud'
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024

# ========== 数据库初始化 ==========
def init_db():
    db = sqlite3.connect(DB_PATH, timeout=20)
    c = db.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS user 
                 (id INTEGER PRIMARY KEY AUTOINCREMENT, 
                  username TEXT UNIQUE, 
                  password TEXT,
                  role TEXT DEFAULT 'user')''')
    
    c.execute('''CREATE TABLE IF NOT EXISTS certs 
                 (id INTEGER PRIMARY KEY AUTOINCREMENT, 
                  cert_no TEXT UNIQUE, 
                  name TEXT, 
                  serial_no TEXT, 
                  issue_date TEXT, 
                  calibrate_date TEXT, 
                  expire_date TEXT, 
                  issuer TEXT, 
                  status TEXT, 
                  file_path TEXT, 
                  create_time TEXT)''')
    
    c.execute('''CREATE TABLE IF NOT EXISTS notice 
                 (id INTEGER PRIMARY KEY AUTOINCREMENT,
                  title TEXT,
                  content TEXT,
                  create_time TEXT)''')
    
    try:
        c.execute("INSERT INTO user (username,password,role) VALUES (?,?,?)", ['admin', '123456', 'admin'])
    except:
        pass
    db.commit()
    db.close()

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

# ========== 登录校验 ==========
def check_login():
    return session.get('login') == 'ok'

def get_current_user():
    if not check_login():
        return None
    username = session.get('username')
    db = sqlite3.connect(DB_PATH, timeout=20)
    db.row_factory = sqlite3.Row
    user = db.execute("SELECT * FROM user WHERE username=?", (username,)).fetchone()
    db.close()
    return user

def is_admin():
    user = get_current_user()
    return user and user['role'] == 'admin'

# ========== 预警工具函数 ==========
def get_warning_certs():
    today = datetime.date.today()
    warning_list = []
    try:
        db = sqlite3.connect(DB_PATH, timeout=20)
        db.row_factory = sqlite3.Row
        all_certs = db.execute("SELECT * FROM certs WHERE expire_date != ''").fetchall()
        for c in all_certs:
            try:
                expire_dt = datetime.datetime.strptime(c['expire_date'], '%Y-%m-%d').date()
                days_left = (expire_dt - today).days
                if 0 <= days_left <= 30:
                    warning_list.append(c)
            except:
                continue
        db.close()
    except:
        pass
    return warning_list

# ========== OCR 简易识别 ==========
def ocr_recognize(filepath):
    try:
        text = ""
        with open(filepath, 'rb') as f:
            text = str(f.read(2048))
        cert_no = re.findall(r'证书编号[:：\s]?([A-Za-z0-9\-]+)', text)
        name = re.findall(r'证书名称[:：\s]?([^\n\r]+)', text)
        serial_no = re.findall(r'编号[:：\s]?([A-Za-z0-9\-]+)', text)
        issue_date = re.findall(r'颁发日期[:：\s]?(\d{4}-\d{1,2}-\d{1,2})', text)
        calibrate_date = re.findall(r'校准日期[:：\s]?(\d{4}-\d{1,2}-\d{1,2})', text)
        return {
            'cert_no': cert_no[0] if cert_no else '',
            'name': name[0] if name else '',
            'serial_no': serial_no[0] if serial_no else '',
            'issue_date': issue_date[0] if issue_date else '',
            'calibrate_date': calibrate_date[0] if calibrate_date else ''
        }
    except:
        return {}

# ========== 上传证书文件 ==========
@app.route('/upload_file/<int:id>', methods=['POST'])
def upload_file(id):
    if not check_login():
        return redirect('/login')
    if not is_admin():
        flash("无权限！仅管理员可上传")
        return redirect('/list')
    
    file = request.files.get('single_file')
    if not file or not allowed_file(file.filename):
        flash('请上传有效的证书文件（png/jpg/pdf）')
        return redirect('/list')
    filename = secure_filename(file.filename)
    save_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    file.save(save_path)
    db = sqlite3.connect(DB_PATH, timeout=20)
    db.execute('UPDATE certs SET file_path=? WHERE id=?', (filename, id))
    db.commit()
    db.close()
    flash('证书上传成功')
    return redirect('/list')

# ========== Excel导入 ==========
@app.route('/import', methods=['POST'])
def import_excel():
    if not check_login():
        return redirect('/login')
    if not is_admin():
        flash("无权限！仅管理员可导入")
        return redirect('/list')
    
    file = request.files.get('import_file')
    if not file or not file.filename.endswith(('.xlsx', '.xls')):
        flash('请上传正确的Excel文件（.xlsx / .xls）')
        return redirect('/list')
    try:
        temp_path = tempfile.mktemp(suffix='.xlsx')
        file.save(temp_path)
        df = pd.read_excel(temp_path, dtype=str)
        os.remove(temp_path)
        required_cols = ['证书编号','证书名称','设备编号','颁发日期','校准日期','到期日期','颁发机构','状态']
        for col in required_cols:
            if col not in df.columns:
                flash(f'导入失败：Excel缺少必须列【{col}】')
                return redirect('/list')
        db = sqlite3.connect(DB_PATH, timeout=20)
        success = 0
        skip = 0
        for _, row in df.iterrows():
            cert_no = str(row['证书编号']).strip()
            name = str(row['证书名称']).strip()
            serial_no = str(row['设备编号']).strip()
            issue_date = str(row['颁发日期']).strip()
            calibrate_date = str(row['校准日期']).strip()
            expire_date = str(row['到期日期']).strip()
            issuer = str(row['颁发机构']).strip()
            status = str(row['状态']).strip()
            if not cert_no or not name:
                skip +=1
                continue
            try:
                db.execute('INSERT INTO certs (cert_no,name,serial_no,issue_date,calibrate_date,expire_date,issuer,status,file_path,create_time) VALUES (?,?,?,?,?,?,?,?,?,?)',
                    (cert_no,name,serial_no,issue_date,calibrate_date,expire_date,issuer,status,'',datetime.datetime.now().strftime('%Y-%m-%d %H:%M')))
                success +=1
            except sqlite3.IntegrityError:
                skip +=1
        db.commit()
        db.close()
        flash(f'导入完成：成功 {success} 条，重复/无效 {skip} 条')
        return redirect('/list')
    except Exception as e:
        flash(f'导入失败：{str(e)}')
        return redirect('/list')

# ==============================
# 账号管理功能
# ==============================
@app.route('/user/list')
def user_list():
    if not check_login():
        return redirect('/login')
    if not is_admin():
        flash("无权限访问账号管理")
        return redirect('/')
    
    db = sqlite3.connect(DB_PATH, timeout=20)
    db.row_factory = sqlite3.Row
    users = db.execute("SELECT id,username,role FROM user").fetchall()
    db.close()
    current_user = get_current_user()
    
    html = '''
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<title>账号管理</title>
<style>
*{box-sizing:border-box;margin:0;padding:0;font-family:"Microsoft YaHei"}
body{background:#f5f7fa;padding:20px}
.container{max-width:1000px;margin:0 auto}
.top-bar{background:#004080;color:white;padding:18px 28px;border-radius:12px;margin-bottom:24px;display:flex;justify-content:space-between;align-items:center}
.btn{padding:10px 20px;border:none;border-radius:8px;color:white;cursor:pointer;text-decoration:none;margin-right:6px}
.btn-primary{background:#004080}
.btn-success{background:#007c52}
.btn-danger{background:#d92525}
.btn-warning{background:#ff7d00}
.card{background:white;padding:24px;border-radius:12px;margin-bottom:16px;box-shadow:0 2px 10px rgba(0,0,0,0.05)}
table{width:100%;border-collapse:collapse}
th{background:#004080;color:white;padding:14px;text-align:left}
td{padding:14px;border-bottom:1px solid #eee}
.msg{padding:16px;border-radius:8px;margin-bottom:20px;background:#e6ffeb;color:#007c52}
</style>
</head>
<body>
<div class="container">
<div class="top-bar">
<h2>👤 账号管理</h2>
<div>
<a href="/" class="btn btn-primary">返回主页</a>
<a href="/user/add" class="btn btn-success">➕ 新增账号</a>
<a href="/change_pwd" class="btn btn-warning">修改密码</a>
<a href="/logout" class="btn btn-danger">退出登录</a>
</div>
</div>

{% with m=get_flashed_messages() %}{% if m %}<div class="msg">{{m[0]}}</div>{% endif %}{% endwith %}

<div class="card">
<table>
<tr>
<th>ID</th>
<th>用户名</th>
<th>权限</th>
<th>状态</th>
<th>操作</th>
</tr>
{% for u in users %}
<tr>
<td>{{u.id}}</td>
<td>{{u.username}}</td>
<td>{{'管理员' if u.role=='admin' else '普通用户'}}</td>
<td style="color:#007c52;font-weight:bold">{{'当前登录' if current_user.id == u.id else ''}}</td>
<td>
    {% if current_user.id != u.id %}
    <a href="/user/edit/{{u.id}}" class="btn btn-warning" style="padding:6px 12px">权限</a>
    <a href="/user/delete/{{u.id}}" class="btn btn-danger" style="padding:6px 12px" onclick="return confirm('确定删除该账号？')">删除</a>
    {% else %}
    <span style="color:#999">不可操作</span>
    {% endif %}
</td>
</tr>
</table>
</div>
</div>
</body>
</html>
    '''
    return render_template_string(html, users=users, current_user=current_user)

@app.route('/user/add', methods=['GET','POST'])
def user_add():
    if not check_login():
        return redirect('/login')
    if not is_admin():
        flash("无权限新增账号")
        return redirect('/')
    
    if request.method == 'POST':
        username = request.form['username'].strip()
        password = request.form['password'].strip()
        role = request.form['role']
        
        if not username or not password:
            flash('用户名和密码不能为空')
            return redirect('/user/add')
        
        try:
            db = sqlite3.connect(DB_PATH, timeout=20)
            db.execute("INSERT INTO user (username,password,role) VALUES (?,?,?)", 
                      (username, password, role))
            db.commit()
            db.close()
            flash(f'账号【{username}】新增成功')
            return redirect('/user/list')
        except:
            flash('用户名已存在')
            return redirect('/user/add')
    
    html = '''
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<title>新增账号</title>
<style>
*{box-sizing:border-box;margin:0;padding:0;font-family:"Microsoft YaHei"}
body{background:#f5f7fa;padding:20px}
.container{max-width:600px;margin:0 auto}
.top-bar{background:#004080;color:white;padding:18px 28px;border-radius:12px;margin-bottom:24px;display:flex;justify-content:space-between;align-items:center}
.btn{padding:10px 20px;border:none;border-radius:8px;color:white;cursor:pointer;text-decoration:none}
.btn-primary{background:#004080}
.btn-success{background:#007c52}
.card{background:white;padding:30px;border-radius:12px;box-shadow:0 2px 10px rgba(0,0,0,0.05)}
.form-item{margin-bottom:20px}
.form-item input,.form-item select{width:100%;padding:14px;border:1px solid #dcdee5;border-radius:8px}
.msg{padding:16px;border-radius:8px;margin-bottom:20px;background:#e6ffeb;color:#007c52}
</style>
</head>
<body>
<div class="container">
<div class="top-bar">
<h2>➕ 新增账号</h2>
<div>
<a href="/user/list" class="btn btn-primary">返回账号列表</a>
</div>
</div>

{% with m=get_flashed_messages() %}{% if m %}<div class="msg">{{m[0]}}</div>{% endif %}{% endwith %}

<div class="card">
<form method="post">
<div class="form-item">
<input name="username" placeholder="用户名" required>
</div>
<div class="form-item">
<input name="password" type="password" placeholder="密码" required>
</div>
<div class="form-item">
<select name="role" required>
<option value="user">普通用户（仅查看）</option>
<option value="admin">管理员（全部权限）</option>
</select>
</div>
<button class="btn btn-success" style="width:100%">保存账号</button>
</form>
</div>
</div>
</body>
</html>
    '''
    return render_template_string(html)

@app.route('/user/edit/<int:id>', methods=['GET','POST'])
def user_edit(id):
    if not check_login():
        return redirect('/login')
    if not is_admin():
        flash("无权限操作")
        return redirect('/user/list')

    current_user = get_current_user()
    if current_user['id'] == id:
        flash("不能修改自己的权限")
        return redirect('/user/list')

    db = sqlite3.connect(DB_PATH, timeout=20)
    db.row_factory = sqlite3.Row
    user = db.execute("SELECT * FROM user WHERE id=?", (id,)).fetchone()
    if not user:
        db.close()
        flash("账号不存在")
        return redirect('/user/list')

    if request.method == 'POST':
        role = request.form['role']
        db.execute("UPDATE user SET role=? WHERE id=?", (role, id))
        db.commit()
        db.close()
        flash("账号权限已更新")
        return redirect('/user/list')

    html = '''
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<title>修改权限</title>
<style>
*{box-sizing:border-box;margin:0;padding:0;font-family:"Microsoft YaHei"}
body{background:#f5f7fa;padding:20px}
.container{max-width:600px;margin:0 auto}
.top-bar{background:#004080;color:white;padding:18px 28px;border-radius:12px;margin-bottom:24px}
.btn{padding:10px 20px;background:#004080;color:white;border:none;border-radius:8px;text-decoration:none}
.card{background:white;padding:30px;border-radius:12px}
.form-item{margin:20px 0}
select,button{width:100%;padding:14px;border-radius:8px;border:1px solid #dcdee5}
button{background:#007c52;color:white;border:none}
</style>
</head>
<body>
<div class="container">
<div class="top-bar">
<h2>修改账号权限</h2>
</div>
<div class="card">
<form method="post">
<div class="form-item">
<label>当前用户：{{user.username}}</label>
</div>
<div class="form-item">
<select name="role" required>
<option value="user" {% if user.role == 'user' %}selected{% endif %}>普通用户</option>
<option value="admin" {% if user.role == 'admin' %}selected{% endif %}>管理员</option>
</select>
</div>
<button type="submit">保存权限</button>
</form>
<br>
<a href="/user/list" class="btn">返回列表</a>
</div>
</div>
</body>
</html>
    '''
    return render_template_string(html, user=user)

@app.route('/user/delete/<int:id>')
def user_delete(id):
    if not check_login():
        return redirect('/login')
    if not is_admin():
        flash("无权限删除")
        return redirect('/user/list')

    current_user = get_current_user()
    if current_user['id'] == id:
        flash("不能删除自己的账号")
        return redirect('/user/list')

    db = sqlite3.connect(DB_PATH, timeout=20)
    db.execute("DELETE FROM user WHERE id=?", (id,))
    db.commit()
    db.close()
    flash("账号已删除")
    return redirect('/user/list')

# ========== 修改密码 ==========
@app.route('/change_pwd', methods=['GET', 'POST'])
def change_pwd():
    if not check_login():
        return redirect('/login')
    
    user = get_current_user()
    if request.method == 'POST':
        old_pwd = request.form['old_pwd'].strip()
        new_pwd = request.form['new_pwd'].strip()
        confirm_pwd = request.form['confirm_pwd'].strip()

        if user['password'] != old_pwd:
            flash('原密码不正确')
            return redirect('/change_pwd')
        if not new_pwd:
            flash('新密码不能为空')
            return redirect('/change_pwd')
        if new_pwd != confirm_pwd:
            flash('两次输入的新密码不一致')
            return redirect('/change_pwd')

        db = sqlite3.connect(DB_PATH, timeout=20)
        db.execute("UPDATE user SET password=? WHERE id=?", (new_pwd, user['id']))
        db.commit()
        db.close()
        flash('密码修改成功，请牢记新密码！')
        return redirect('/')

    html = '''
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<title>修改密码</title>
<style>
*{box-sizing:border-box;margin:0;padding:0;font-family:"Microsoft YaHei"}
body{background:#f5f7fa;padding:20px}
.container{max-width:600px;margin:0 auto}
.top-bar{background:#004080;color:white;padding:18px 28px;border-radius:12px;margin-bottom:24px}
.btn{padding:10px 20px;background:#004080;color:white;border:none;border-radius:8px;text-decoration:none;cursor:pointer}
.btn-success{background:#007c52}
.card{background:white;padding:30px;border-radius:12px;box-shadow:0 2px 10px rgba(0,0,0,0.05)}
.form-item{margin:20px 0}
input{width:100%;padding:14px;border-radius:8px;border:1px solid #dcdee5}
.msg{padding:16px;border-radius:8px;margin-bottom:20px;background:#e6ffeb;color:#007c52}
.err{color:#d92525;padding:10px 0}
</style>
</head>
<body>
<div class="container">
<div class="top-bar">
<h2>🔐 修改个人密码</h2>
</div>

{% with m=get_flashed_messages() %}{% if m %}<div class="msg">{{m[0]}}</div>{% endif %}{% endwith %}

<div class="card">
<form method="post">
<div class="form-item">
<label>当前账号：{{user.username}}</label>
</div>
<div class="form-item">
<input type="password" name="old_pwd" placeholder="请输入原密码" required>
</div>
<div class="form-item">
<input type="password" name="new_pwd" placeholder="请输入新密码" required>
</div>
<div class="form-item">
<input type="password" name="confirm_pwd" placeholder="请再次确认新密码" required>
</div>
<button type="submit" class="btn btn-success" style="width:100%">确认修改</button>
</form>
<br>
<a href="/" class="btn">返回主页</a>
</div>
</div>
</body>
</html>
    '''
    return render_template_string(html, user=user)

# ========== 公告功能 ==========
@app.route('/notice', methods=['GET', 'POST'])
def notice_page():
    if not check_login():
        return redirect('/login')
    warning_certs = get_warning_certs()

    if request.method == 'POST':
        if not is_admin():
            flash("无权限发布公告")
            return redirect('/notice')
        
        title = request.form.get('title', '').strip()
        content = request.form.get('content', '').strip()
        if not title or not content:
            flash('标题和内容不能为空')
            return redirect('/notice')
        try:
            db = sqlite3.connect(DB_PATH, timeout=20)
            now = datetime.datetime.now().strftime('%Y-%m-%d %H:%M')
            db.execute("INSERT INTO notice (title, content, create_time) VALUES (?,?,?)",
                       (title, content, now))
            db.commit()
            db.close()
            flash('公告发布成功')
        except Exception as e:
            flash(f'发布失败：{str(e)}')
        return redirect('/notice')

    try:
        db = sqlite3.connect(DB_PATH, timeout=20)
        db.row_factory = sqlite3.Row
        notices = db.execute("SELECT * FROM notice ORDER BY create_time DESC").fetchall()
        db.close()
    except:
        notices = []

    html = '''
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<title>系统公告</title>
<style>
*{box-sizing:border-box;margin:0;padding:0;font-family:"Microsoft YaHei"}
body{background:#f5f7fa;padding:20px}
.container{max-width:1000px;margin:0 auto}
.top-bar{background:#004080;color:white;padding:18px 28px;border-radius:12px;margin-bottom:24px;display:flex;justify-content:space-between;align-items:center}
.btn{padding:10px 20px;border:none;border-radius:8px;color:white;cursor:pointer;text-decoration:none}
.btn-primary{background:#004080}
.btn-success{background:#007c52}
.btn-danger{background:#d92525}
.btn-warning{background:#ff7d00}
.card{background:white;padding:24px;border-radius:12px;margin-bottom:16px;box-shadow:0 2px 10px rgba(0,0,0,0.05)}
.notice{border-left:4px solid #004080;padding-left:16px}
.notice h3{color:#004080;margin-bottom:8px}
.notice .time{color:#999;font-size:12px;margin-bottom:10px}
.notice-content{line-height:1.7}
.form-card{background:white;padding:30px;border-radius:12px;margin-bottom:24px}
.form-card input,.form-card textarea{width:100%;padding:14px;border:1px solid #dcdee5;border-radius:8px;margin-bottom:16px}
.form-card textarea{min-height:120px}
.msg{padding:16px;border-radius:8px;margin-bottom:20px;background:#e6ffeb;color:#007c52}
.warning-bar{background:#ffebee;color:#d92525;padding:12px 20px;border-radius:8px;margin-bottom:20px;border-left:4px solid #d92525}
</style>
</head>
<body>
<div class="container">

{% if warning_certs|length > 0 %}
<div class="warning-bar">
    ⚠️ 共有 <strong>{{ warning_certs|length }}</strong> 个证书将在 30 天内到期！
    <a href="/warning" style="color:#d92525;font-weight:bold;margin-left:10px">查看预警清单</a>
</div>
{% endif %}

<div class="top-bar">
<h2>📢 系统公告管理</h2>
<div>
<a href="/" class="btn btn-primary">返回主页</a>
<a href="/change_pwd" class="btn btn-warning">修改密码</a>
<a href="/warning" class="btn btn-warning">预警中心</a>
<a href="/logout" class="btn btn-danger">退出登录</a>
</div>
</div>

{% with m=get_flashed_messages() %}{% if m %}<div class="msg">{{m[0]}}</div>{% endif %}{% endwith %}

{% if is_admin %}
<div class="form-card">
<form method="post">
<input name="title" placeholder="公告标题" required>
<textarea name="content" placeholder="公告内容" required></textarea>
<button class="btn btn-success">发布新公告</button>
</form>
</div>
{% endif %}

{% for n in notices %}
<div class="card notice">
<h3>{{n.title}}</h3>
<div class="time">发布时间：{{n.create_time}}</div>
<div class="notice-content">{{n.content}}</div>
{% if is_admin %}
<br>
<a href="/delete_notice/{{n.id}}" class="btn btn-danger" onclick="return confirm('确认删除？')">删除公告</a>
{% endif %}
</div>
{% endfor %}

</div>
</body>
</html>
    '''
    return render_template_string(html, notices=notices, warning_certs=warning_certs, is_admin=is_admin())

@app.route('/delete_notice/<int:id>')
def delete_notice(id):
    if not check_login():
        return redirect('/login')
    if not is_admin():
        flash("无权限删除")
        return redirect('/notice')
    
    try:
        db = sqlite3.connect(DB_PATH, timeout=20)
        db.execute("DELETE FROM notice WHERE id=?", (id,))
        db.commit()
        db.close()
        flash('公告已删除')
    except:
        flash('删除失败')
    return redirect('/notice')

# ========== 预警中心页面 ==========
@app.route('/warning')
def warning_page():
    if not check_login():
        return redirect('/login')
    warning_list = get_warning_certs()
    today = datetime.date.today()
    html = '''
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<title>证书预警中心</title>
<style>
*{box-sizing:border-box;margin:0;padding:0;font-family:"Microsoft YaHei"}
body{background:#f5f7fa;padding:20px}
.container{max-width:1200px;margin:0 auto}
.top-bar{background:#d92525;color:white;padding:18px 28px;border-radius:12px;margin-bottom:24px;display:flex;justify-content:space-between;align-items:center}
.btn{padding:10px 20px;border:none;border-radius:8px;color:white;cursor:pointer;text-decoration:none;background:#004080}
.table-box{background:white;padding:24px;border-radius:12px;box-shadow:0 2px 10px rgba(0,0,0,0.05)}
table{width:100%;border-collapse:collapse}
th{background:#004080;color:white;padding:14px;text-align:left}
td{padding:14px;border-bottom:1px solid #eee}
.warning{color:#d92525;font-weight:bold}
</style>
</head>
<body>
<div class="container">
<div class="top-bar">
<h2>⚠️ 证书预警清单（30天内到期）</h2>
<a href="/" class="btn">返回主页</a>
</div>

<div class="table-box">
<table>
<tr>
<th>证书编号</th>
<th>证书名称</th>
<th>设备编号</th>
<th>到期日期</th>
<th>剩余天数</th>
</tr>
{% for c in warning_list %}
{% set expire_dt = datetime.datetime.strptime(c.expire_date, '%Y-%m-%d').date() %}
{% set days = (expire_dt - today).days %}
<tr>
<td>{{c.cert_no}}</td>
<td>{{c.name}}</td>
<td>{{c.serial_no}}</td>
<td class="warning">{{c.expire_date}}</td>
<td class="warning">{{ days }} 天</td>
</tr>
{% endfor %}
</table>
</div>
</div>
</body>
</html>
    '''
    return render_template_string(html, warning_list=warning_list, today=today, datetime=datetime)

# ========== 主页 ==========
@app.route('/')
def index():
    if not check_login():
        return redirect('/login')

    warning_certs = get_warning_certs()
    user = get_current_user()

    try:
        db = sqlite3.connect(DB_PATH, timeout=20)
        db.row_factory = sqlite3.Row
        notices = db.execute("SELECT * FROM notice ORDER BY create_time DESC LIMIT 5").fetchall()
        
        certs = db.execute("SELECT * FROM certs").fetchall()
        today = datetime.date.today()
        total = len(certs)
        normal = warning = expired = 0
        month_map = defaultdict(int)

        for c in certs:
            ed = c['expire_date']
            if ed:
                try:
                    expire_dt = datetime.datetime.strptime(ed, '%Y-%m-%d').date()
                    if expire_dt < today:
                        expired +=1
                    elif (expire_dt - today).days <=30:
                        warning +=1
                    else:
                        normal +=1
                except:
                    normal +=1
            else:
                normal +=1
            issue = c['issue_date']
            if issue and len(issue)>=7:
                month_map[issue[:7]] +=1

        months = sorted(month_map.keys())[-6:]
        month_counts = [month_map[m] for m in months]
        db.close()
    except:
        notices = []
        total=normal=warning=expired=0
        months=[]
        month_counts=[]

    html = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<title>主页 - 证书管理系统</title>
<style>
* {box-sizing:border-box;margin:0;padding:0}
body {font-family:"Microsoft YaHei",sans-serif;background:#f5f7fa;min-height:100vh;padding:20px;line-height:1.6}
.container {max-width:1600px;margin:0 auto}
.warning-bar{background:#ffe5e5;color:#d92525;padding:14px 20px;border-radius:10px;margin-bottom:20px;border-left:4px solid #d92525;font-weight:bold}
.top-bar {background:#004080;color:white;padding:18px 28px;border-radius:12px;margin-bottom:24px;display:flex;justify-content:space-between;align-items:center;box-shadow:0 4px 12px rgba(0,64,128,0.15)}
.top-bar .logo {font-size:20px;font-weight:600}
.dashboard {display:grid;grid-template-columns:repeat(4,1fr);gap:20px;margin-bottom:24px}
.stat-card {background:white;padding:24px;border-radius:12px;box-shadow:0 2px 10px rgba(0,0,0,0.05);text-align:center}
.stat-card h3 {font-size:14px;color:#666;margin-bottom:8px}
.stat-card .num {font-size:32px;font-weight:bold;color:#004080}
.stat-normal .num{color:#007c52}
.stat-warning .num{color:#ff7d00}
.stat-expire .num{color:#d92525}
.chart-row {display:grid;grid-template-columns:1fr 1fr;gap:20px;margin-bottom:24px}
.chart-box {background:white;padding:24px;border-radius:12px;box-shadow:0 2px 10px rgba(0,0,0,0.05)}
.chart-box h3 {margin-bottom:16px;color:#004080}
.chart {width:100% !important;height:320px !important}
.btn {padding:10px 20px;border:none;border-radius:8px;cursor:pointer;font-size:14px;font-weight:50;transition:all 0.3s ease;text-decoration:none;margin-right:6px}
.btn:hover {transform:translateY(-2px)}
.btn-primary {background:#004080;color:white}
.btn-success {background:#007c52;color:white}
.btn-danger {background:#d92525;color:white}
.btn-warning{background:#ff7d00;color:white}
.btn-download {background:#0078d7;color:white}
.btn-import {background:#6a0dad;color:white}
.btn-list {background:#20c997;color:white}
.btn-notice {background:#ff9500;color:white}
.search {background:white;padding:22px;border-radius:12px;box-shadow:0 2px 8px rgba(0,0,0,.06);margin-bottom:20px;display:flex;gap:12px}
.search input {flex:1;padding:14px;border:1px solid #dcdee5;border-radius:8px}
.search input:focus {outline:none;border-color:#004080}
.notice-box {background:#fff9e6;border-left:4px solid #ff9500;padding:16px 20px;border-radius:8px;margin-bottom:20px}
.notice-box h4 {color:#cc7000;margin-bottom:10px}
.notice-item {margin-bottom:8px;padding-bottom:8px;border-bottom:1px dashed #ffe4b5}
</style>
<script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
</head>
<body>
<div class="container">

{% if warning_certs|length > 0 %}
<div class="warning-bar">
    ⚠️ 系统提醒：共有 <span style="font-size:16px">{{ warning_certs|length }}</span> 个证书将在 30 天内到期！
    <a href="/warning" style="color:#d92525;margin-left:10px">→ 查看预警清单</a>
</div>
{% endif %}

<div class="top-bar">
<div class="logo">昆山川崎机器人｜计量器具证书管理系统</div>
<div>
<a href="/list" class="btn btn-list">📋 证书列表</a>
<a href="/warning" class="btn btn-warning">⚠️ 预警中心</a>
<a href="/notice" class="btn btn-notice">📢 公告栏</a>
<a href="/change_pwd" class="btn btn-warning">修改密码</a>
{% if is_admin %}
<a href="/user/list" class="btn btn-success">👤 账号管理</a>
{% endif %}
<a href="/logout" class="btn btn-danger">退出登录</a>
</div>
</div>

{% if notices %}
<div class="notice-box">
    <h4>📢 最新系统公告</h4>
    {% for n in notices %}
    <div class="notice-item">
        <strong>{{n.title}}</strong> <span style="font-size:12px;color:#999">{{n.create_time}}</span>
    </div>
    {% endfor %}
</div>
{% endif %}

<div class="dashboard">
<div class="stat-card"><h3>证书总数</h3><div class="num">{{total}}</div></div>
<div class="stat-card stat-normal"><h3>有效证书</h3><div class="num">{{normal}}</div></div>
<div class="stat-card stat-warning"><h3>即将到期</h3><div class="num">{{warning}}</div></div>
<div class="stat-card stat-expire"><h3>已过期</h3><div class="num">{{expired}}</div></div>
</div>

<div class="chart-row">
<div class="chart-box"><h3>📊 证书状态分布</h3><canvas id="statusChart" class="chart"></canvas></div>
<div class="chart-box"><h3>📅 近6个月颁发数量</h3><canvas id="monthChart" class="chart"></canvas></div>
</div>

</div>

<script>
new Chart(document.getElementById('statusChart'),{
type:'pie',
data:{
labels:['有效','即将到期','已过期'],
datasets:[{data:[{{normal}},{{warning}},{{expired}}],
backgroundColor:['#007c52','#ff7d00','#d92525']}]
},
options:{responsive:true,maintainAspectRatio:false}
});
new Chart(document.getElementById('monthChart'),{
type:'bar',
data:{
labels:{{months|safe}},
datasets:[{label:'数量',data:{{month_counts|safe}},backgroundColor:'#004080'}]
},
options:{responsive:true,maintainAspectRatio:false}
});
</script>
</body>
</html>
    '''
    return render_template_string(
        html, notices=notices, warning_certs=warning_certs, is_admin=is_admin(),
        total=total, normal=normal, warning=warning, expired=expired,
        months=months, month_counts=month_counts
    )

# ========== 证书列表 ==========
@app.route('/list', methods=['GET','POST'])
def cert_list():
    if not check_login():
        return redirect('/login')

    search = request.args.get('search','')
    warning_certs = get_warning_certs()
    admin_flag = is_admin()

    if request.method == 'POST':
        if not admin_flag:
            flash("无权限新增证书")
            return redirect('/list')
        
        d = request.form
        file = request.files.get('file')
        filepath = ''

        calibrate_date = d.get('calibrate_date', '')
        expire_date = d.get('expire_date', '')
        if calibrate_date and not expire_date:
            try:
                cal_dt = datetime.datetime.strptime(calibrate_date, '%Y-%m-%d')
                expire_date = (cal_dt + datetime.timedelta(days=365)).strftime('%Y-%m-%d')
            except:
                expire_date = ''

        if file and allowed_file(file.filename):
            filename = secure_filename(file.filename)
            save_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            file.save(save_path)
            filepath = filename
            
        try:
            db = sqlite3.connect(DB_PATH, timeout=20)
            db.execute('INSERT INTO certs (cert_no,name,serial_no,issue_date,calibrate_date,expire_date,issuer,status,file_path,create_time) VALUES (?,?,?,?,?,?,?,?,?,?)',
                (d['cert_no'],d['name'],d['serial_no'],d['issue_date'],calibrate_date,expire_date,d['issuer'],d['status'],filepath,
                 datetime.datetime.now().strftime('%Y-%m-%d %H:%M')))
            db.commit()
            db.close()
            flash('添加成功')
        except Exception as e:
            flash('证书编号重复')
        return redirect('/list')

    db = sqlite3.connect(DB_PATH, timeout=20)
    db.row_factory = sqlite3.Row
    if search:
        certs = db.execute("SELECT * FROM certs WHERE cert_no LIKE ? OR name LIKE ? OR serial_no LIKE ?",
                          (f'%{search}%',f'%{search}%',f'%{search}%')).fetchall()
    else:
        certs = db.execute("SELECT * FROM certs").fetchall()
    today = datetime.date.today()
    db.close()

    html = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<title>证书列表</title>
<style>
* {box-sizing:border-box;margin:0;padding:0}
body {font-family:"Microsoft YaHei",sans-serif;background:#f5f7fa;min-height:100vh;padding:20px;line-height:1.6}
.container {max-width:1600px;margin:0 auto}
.warning-bar{background:#ffe5e5;color:#d92525;padding:14px 20px;border-radius:10px;margin-bottom:20px;border-left:4px solid #d92525;font-weight:bold}
.top-bar {background:#004080;color:white;padding:18px 28px;border-radius:12px;margin-bottom:24px;display:flex;justify-content:space-between;align-items:center;box-shadow:0 4px 12px rgba(0,64,128,0.15)}
.top-bar .logo {font-size:20px;font-weight:600}
.btn {padding:10px 20px;border:none;border-radius:8px;cursor:pointer;font-size:14px;font-weight:50;transition:all 0.3s ease;text-decoration:none;margin-right:6px}
.btn:hover {transform:translateY(-2px)}
.btn-primary {background:#004080;color:white}
.btn-success {background:#007c52;color:white}
.btn-danger {background:#d92525;color:white}
.btn-warning{background:#ff7d00;color:white}
.btn-download {background:#0078d7;color:white}
.btn-upload {background:#ff6600;color:white}
.search {background:white;padding:22px;border-radius:12px;box-shadow:0 2px 8px rgba(0,0,0,.06);margin-bottom:20px;display:flex;gap:12px}
.search input {flex:1;padding:14px;border:1px solid #dcdee5;border-radius:8px}
.search input:focus {outline:none;border-color:#004080}
.msg {padding:16px;border-radius:8px;margin-bottom:20px;background:#e6ffeb;color:#007c52}
.card {background:white;padding:30px;border-radius:12px;box-shadow:0 2px 10px rgba(0,0,0,0.05);margin-bottom:24px}
.grid {display:grid;grid-template-columns:repeat(4,1fr);gap:18px;margin-bottom:20px}
@media (max-width:1200px){.grid{grid-template-columns:repeat(2,1fr)}}
input,select {padding:14px;border:1px solid #dcdee5;border-radius:8px;width:100%}
input:focus,select:focus {outline:none;border-color:#004080}
table {width:100%;border-collapse:collapse;background:white;border-radius:12px;overflow:hidden;box-shadow:0 2px 10px rgba(0,0,0,0.06)}
th {background:#004080;color:white;padding:16px;text-align:left}
td {padding:16px;border-bottom:1px solid #f2f3f5}
tr:hover {background:#f9fafb}
.status {padding:5px 14px;border-radius:20px;font-size:12px;font-weight:600}
.status-normal {background:#e6ffeb;color:#007c52}
.status-warning {background:#fff7e6;color:#ff7d00}
.status-expire {background:#ffebee;color:#d92525}
</style>
<script>
async function uploadFile(file){
    let formData = new FormData();formData.append('file',file);
    let res = await fetch('/ocr',{method:'POST',body:formData});
    let data = await res.json();
    document.querySelector('[name=cert_no]').value = data.cert_no||'';
    document.querySelector('[name=name]').value = data.name||'';
    document.querySelector('[name=serial_no]').value = data.serial_no||'';
    document.querySelector('[name=issue_date]').value = data.issue_date||'';
    document.querySelector('[name=calibrate_date]').value = data.calibrate_date||'';
}
function triggerUpload(id){
    let input = document.createElement('input');
    input.type='file';
    input.accept='.png,.jpg,.jpeg,.pdf';
    input.onchange=function(){
        let formData=new FormData();
        formData.append('single_file',this.files[0]);
        fetch('/upload_file/'+id,{method:'POST',body:formData}).then(()=>location.reload());
    };input.click();
}
</script>
</head>
<body>
<div class="container">
<div class="top-bar">
<div class="logo">证书列表管理</div>
<div>
<a href="/" class="btn btn-primary">🏠 返回主页</a>
<a href="/change_pwd" class="btn btn-warning">修改密码</a>
<a href="/warning" class="btn btn-warning">⚠️ 预警中心</a>
<a href="/notice" class="btn btn-warning">📢 公告栏</a>
{% if is_admin %}
<a href="/export" class="btn btn-success">导出 Excel</a>
<form method="post" action="/import" enctype="multipart/form-data" style="display:inline;">
    <input type="file" name="import_file" id="import_file" accept=".xlsx,.xls" style="display:none;" onchange="this.form.submit()">
    <button type="button" class="btn btn-import" onclick="document.getElementById('import_file').click()">导入 Excel</button>
</form>
{% endif %}
<a href="/logout" class="btn btn-danger">退出登录</a>
</div>
</div>

<div class="search">
<form method="get" style="display:flex;flex:1;gap:10px">
<input type="text" name="search" placeholder="搜索证书编号 / 名称 / 设备编号" value="{{search}}">
<button class="btn btn-primary">搜索</button>
</form>
</div>

{% with m=get_flashed_messages() %}{% if m %}<div class="msg">{{m[0]}}</div>{% endif %}{% endwith %}

{% if is_admin %}
<div class="card">
<form method="post" enctype="multipart/form-data">
<div class="grid">
<input name="cert_no" placeholder="证书编号" required>
<input name="name" placeholder="证书名称" required>
<input name="serial_no" placeholder="设备编号">
<input type="date" name="issue_date" required>
<input type="date" name="calibrate_date">
<input type="date" name="expire_date" placeholder="不填则自动按 1 年计算">
<input name="issuer" placeholder="颁发机构">
<select name="status"><option>有效</option><option>即将到期</option><option>已过期</option></select>
<input type="file" name="file" onchange="uploadFile(this.files[0])" accept=".png,.jpg,.jpeg,.pdf">
</div>
<button class="btn btn-primary">➕ 新增证书信息</button>
</form>
</div>
{% endif %}

<table>
<tr>
<th>证书编号</th><th>证书名称</th><th>设备编号</th><th>颁发日期</th><th>校准日期</th><th>到期日期</th><th>颁发机构</th><th>状态</th><th>操作</th>
</tr>
{% for c in certs %}
<tr>
<td>{{c.cert_no}}</td><td>{{c.name}}</td><td>{{c.serial_no}}</td>
<td>{{c.issue_date}}</td><td>{{c.calibrate_date}}</td><td>{{c.expire_date}}</td><td>{{c.issuer}}</td>
<td>
{% if c.expire_date %}
    {% set expire = c.expire_date|string %}
    {% set expire_dt = datetime.datetime.strptime