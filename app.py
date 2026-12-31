import os
import io
import zipfile
import requests
import sqlite3
import re
import random
import smtplib
import threading
import time
import tempfile
from email.mime.text import MIMEText
from email.header import Header
from datetime import datetime, timedelta
from flask import Flask, Request, current_app, g, render_template, request, redirect, url_for, flash, send_from_directory, send_file, jsonify, session, after_this_request
from flask_sqlalchemy import SQLAlchemy
from flask_login import LoginManager, UserMixin, login_user, login_required, logout_user, current_user
from werkzeug.security import generate_password_hash, check_password_hash
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

app = Flask(__name__)

SUBMISSION_EXTENSIONS = ('.pdf', '.doc', '.docx', '.zip', '.rar')
SUBMISSION_FORMATS = '/'.join(ext[1:].upper() for ext in SUBMISSION_EXTENSIONS)

app.config['SECRET_KEY'] = os.environ.get('SECRET_KEY', os.urandom(24).hex())
app.config['SESSION_COOKIE_HTTPONLY'] = True
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
DATA_DIR = os.path.join(BASE_DIR, 'data')

if not os.path.exists(DATA_DIR):
    os.makedirs(DATA_DIR)

app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///' + os.path.join(DATA_DIR, 'database.db')
app.config['UPLOAD_FOLDER'] = os.path.join(DATA_DIR, 'uploads')
MB = 1024 * 1024
app.config['MAX_CONTENT_LENGTH'] = 20 * MB
app.config['DEFAULT_SUBMISSION_MB'] = 20
app.config['MAX_SUBMISSION_MB'] = 100

# Flask 3.0 的 max_content_length 只读，直接按路由提供请求上限。
class HomeworkRequest(Request):
    @property
    def max_content_length(self):
        if self.endpoint == 'student' and self.method == 'POST':
            # 留出 multipart 表单开销，单文件大小在 student 中单独校验。
            return (current_app.config['MAX_SUBMISSION_MB'] + 1) * MB
        return super().max_content_length


app.request_class = HomeworkRequest
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

db = SQLAlchemy(app)
login_manager = LoginManager(app)
login_manager.login_view = 'login'

@app.after_request
def add_security_headers(response):
    response.headers['X-Content-Type-Options'] = 'nosniff'
    response.headers['X-Frame-Options'] = 'DENY'
    response.headers['X-XSS-Protection'] = '1; mode=block'
    response.headers['Strict-Transport-Security'] = 'max-age=31536000; includeSubDomains'
    return response

# ==========================================
# 错误拦截器
# ==========================================
@app.errorhandler(413)
def request_entity_too_large(error):
    if request.endpoint == 'student':
        message = f"上传请求过大，系统单个作业文件最大为 {app.config['MAX_SUBMISSION_MB']} MB。"
    else:
        message = "上传请求超过 20 MB，请压缩后重试。"
    return jsonify({"success": False, "message": message}), 413


def read_upload_limit():
    value = request.form.get('upload_limit_mb', str(app.config['DEFAULT_SUBMISSION_MB']))
    maximum = app.config['MAX_SUBMISSION_MB']
    if value.isdecimal() and len(value) <= len(str(maximum)) and 1 <= int(value) <= maximum:
        return int(value)
    flash(f'上传上限必须为 1 到 {maximum} 之间的整数（MB）。', 'error')
    return None

@app.errorhandler(500)
def internal_server_error(error):
    error_id = os.urandom(6).hex()
    stage = g.get('upload_stage', '处理请求')
    cause = getattr(error, 'original_exception', None) or error
    app.logger.error("error_id=%s endpoint=%s stage=%s error=%s",
                     error_id, request.endpoint, stage, type(cause).__name__, exc_info=cause)
    return jsonify({"success": False, "message": f"服务器在{stage}时出错，请联系管理员。错误编号 {error_id}"}), 500
# ==========================================

def get_bj_time():
    return datetime.utcnow() + timedelta(hours=8)

def get_folder_size(folder_path):
    total_size = 0
    for dirpath, dirnames, filenames in os.walk(folder_path):
        for f in filenames:
            fp = os.path.join(dirpath, f)
            if not os.path.islink(fp):
                try:
                    total_size += os.path.getsize(fp)
                except:
                    pass
    return round(total_size / (1024 * 1024), 2)

# ==========================================
# 核心增强：通用的 Word 文本提取器
# ==========================================
def extract_text_from_word(file_bytes):
    text_content = ""
    has_macro = False
    
    try:
        with zipfile.ZipFile(io.BytesIO(file_bytes)) as zf:
            if 'word/vbaProject.bin' in zf.namelist():
                has_macro = True
            
            if 'word/document.xml' in zf.namelist():
                xml_content = zf.read('word/document.xml').decode('utf-8', errors='ignore')
                text_content = re.sub(r'<[^>]+>', ' ', xml_content)
                return text_content, has_macro
    except Exception:
        pass 
        
    try:
        text_utf16 = file_bytes.decode('utf-16-le', errors='ignore')
        text_utf8 = file_bytes.decode('utf-8', errors='ignore')
        text_gbk = file_bytes.decode('gbk', errors='ignore')
        text_content = text_utf16 + " " + text_utf8 + " " + text_gbk
    except Exception:
        pass
        
    return text_content, has_macro
# ==========================================

class User(UserMixin, db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(50), unique=True, nullable=False)
    password_hash = db.Column(db.String(128), nullable=False)
    role = db.Column(db.String(20), nullable=False)
    name = db.Column(db.String(50), nullable=False)
    class_name = db.Column(db.String(50), default='默认班级')
    major = db.Column(db.String(100), nullable=True)
    email = db.Column(db.String(100), nullable=True)
    known_fingerprints = db.Column(db.String(255), nullable=True)

    @property
    def email_status(self):
        if not self.email or not self.email.strip():
            return 'missing'
        if self.major and self.email.strip() == self.major.strip():
            return 'major'
        if not re.fullmatch(r'[^@\s\\]+@[^@\s\\.]+(?:\.[^@\s\\.]+)+', self.email):
            return 'invalid'
        return 'present'


class Assignment(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(100), nullable=False)
    publish_time = db.Column(db.DateTime, default=get_bj_time) 
    deadline = db.Column(db.DateTime, nullable=False)
    is_active = db.Column(db.Boolean, default=False)
    is_forced_closed = db.Column(db.Boolean, default=False) 
    is_archived = db.Column(db.Boolean, default=False)
    last_download_count = db.Column(db.Integer, default=0)
    class_name = db.Column(db.String(50), default='全部班级')
    upload_limit_mb = db.Column(db.Integer, nullable=False, default=app.config['DEFAULT_SUBMISSION_MB'])
    use_major_filename = db.Column(db.Boolean, default=False)
    check_keyword = db.Column(db.String(50), nullable=True)
    materials = db.Column(db.Text, nullable=True) 
    reminder_sent = db.Column(db.Boolean, default=False)

def filename_part(value):
    return re.sub(r'[\\/:*?"<>|\x00-\x1f]', '_', value).strip(' .') or '_'


class Submission(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    assignment_id = db.Column(db.Integer, db.ForeignKey('assignment.id'), nullable=False)
    student_id = db.Column(db.String(50), nullable=False)
    student_name = db.Column(db.String(50), nullable=False)
    file_name = db.Column(db.String(150), nullable=False)
    submit_time = db.Column(db.DateTime, server_default=db.func.now())
    is_cleared = db.Column(db.Boolean, default=False) 

    def download_name(self, assignment, student):
        if not assignment or not assignment.use_major_filename:
            return self.file_name
        major = student.major if student else None
        class_name = student.class_name if student else None
        parts = (major or '未填专业', class_name or '未填班级', self.student_id, self.student_name)
        return '-'.join(filename_part(part) for part in parts) + os.path.splitext(self.file_name)[1]


class SystemConfig(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    is_maintenance = db.Column(db.Boolean, default=False)
    message = db.Column(db.String(255), default='系统正在进行维护升级，暂时无法访问。预计很快恢复，请稍后再试。')
    start_time = db.Column(db.DateTime, nullable=True)
    end_time = db.Column(db.DateTime, nullable=True)

class ActionLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.String(100), nullable=False) 
    action = db.Column(db.String(150), nullable=False)
    ip_address = db.Column(db.String(50))
    user_agent = db.Column(db.String(255))
    time = db.Column(db.DateTime, default=get_bj_time)

@login_manager.user_loader
def load_user(user_id):
    return User.query.get(int(user_id))

# ==========================================
# 修复：真实 IP、极限容错 UA、姓名学号拼接
# ==========================================
def log_action(student_id, action, req_obj=None):
    try:
        ip = 'unknown'
        ua = 'unknown'
        
        user = User.query.filter_by(username=student_id).first()
        display_name = user.name if user else "未知用户"
        display_id = f"{student_id} ({display_name})"
        
        if req_obj:
            x_forwarded_for = req_obj.headers.get('X-Forwarded-For')
            if x_forwarded_for:
                ip = x_forwarded_for.split(',')[0].strip()
            else:
                ip = req_obj.remote_addr or 'unknown'
                
            raw_ua = req_obj.headers.get('User-Agent')
            if not raw_ua:
                raw_ua = str(req_obj.user_agent)
                
            if raw_ua and raw_ua != 'None':
                ua = raw_ua[:250]

        log = ActionLog(student_id=display_id, action=action, ip_address=ip, user_agent=ua)
        db.session.add(log)
        db.session.commit()
    except Exception as e:
        print("记录日志失败", e)
# ==========================================

@app.context_processor
def inject_sys_config():
    return dict(sys_config=SystemConfig.query.first())

# ==========================================
# 核心：邮件发信逻辑与懒加载触发（按学生聚合版）
# ==========================================
def send_aggregated_reminder_email(to_email, student_name, assignments):
    mail_user = os.environ.get('GMAIL_USER')
    mail_pass = os.environ.get('GMAIL_PASS')
    if not mail_user or not mail_pass:
        print("未配置发信邮箱环境变量，跳过发送")
        return

    try:
        task_list_str = ""
        for i, a in enumerate(assignments, 1):
            task_list_str += f"{i}. 《{a.title}》，截止时间：{a.deadline.strftime('%Y-%m-%d %H:%M')}\n"
            
        subject = f"【作业提醒】您有 {len(assignments)} 项作业即将截止"
        body = f"您好，{student_name}：\n\n系统提醒您，以下作业即将截止，您目前尚未提交：\n\n{task_list_str}\n请您抓紧时间登录系统完成提交。\n\n祝您学习顺利！"
        
        message = MIMEText(body, 'plain', 'utf-8')
        message['From'] = Header(f"作业提交系统 <{mail_user}>")
        message['To'] = Header(to_email)
        message['Subject'] = Header(subject)

        smtpObj = smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=10)
        smtpObj.login(mail_user, mail_pass)
        smtpObj.sendmail(mail_user, [to_email], message.as_string())
        smtpObj.quit()
        print(f"[{get_bj_time()}] 成功发送汇总提醒给 {student_name} ({to_email})，共 {len(assignments)} 项作业")
    except Exception as e:
        print(f"[{get_bj_time()}] 发送提醒邮件给 {to_email} 失败: {e}")

def check_and_send_reminders():
    with app.app_context():
        try:
            now = get_bj_time()
            target_time = now + timedelta(hours=6)
            
            assignments = Assignment.query.filter(
                Assignment.deadline <= target_time,
                Assignment.deadline > now,
                Assignment.reminder_sent == False,
                Assignment.is_forced_closed == False,
                Assignment.is_active == False,
                Assignment.is_archived == False
            ).all()

            if not assignments:
                return

            all_students = User.query.filter(User.role.in_(['student', 'admin']), User.username != 'admin').all()
            student_tasks = {}

            for a in assignments:
                result = db.session.execute(
                    db.text("UPDATE assignment SET reminder_sent = 1 WHERE id = :id AND reminder_sent = 0"),
                    {"id": a.id}
                )
                db.session.commit()
                
                if result.rowcount > 0:
                    if a.class_name == '全部班级':
                        target_students = all_students
                    else:
                        target_students = [u for u in all_students if u.class_name == a.class_name]
                        
                    subs = Submission.query.filter_by(assignment_id=a.id).all()
                    sub_ids = [s.student_id for s in subs]
                    not_submitted = [u for u in target_students if u.username not in sub_ids and u.email]
                    
                    for stu in not_submitted:
                        if stu.username not in student_tasks:
                            student_tasks[stu.username] = {'user': stu, 'assignments': []}
                        student_tasks[stu.username]['assignments'].append(a)

            for username, data in student_tasks.items():
                stu = data['user']
                pending_assigns = data['assignments']
                send_aggregated_reminder_email(stu.email, stu.name, pending_assigns)
                
        except Exception as e:
            print(f"自动检查任务出错: {e}")

_last_reminder_check = 0

@app.before_request
def lazy_check_reminders():
    global _last_reminder_check
    if request.endpoint == 'static':
        return
        
    current_time = time.time()
    if current_time - _last_reminder_check < 900:
        return
        
    _last_reminder_check = current_time
    
    try:
        config = SystemConfig.query.first()
        if config and config.is_maintenance:
            return
    except Exception:
        pass
        
    threading.Thread(target=check_and_send_reminders).start()
# ==========================================

@app.before_request
def check_maintenance():
    # 静态资源直接放行，不消耗性能
    if request.endpoint == 'static':
        return

    try:
        config = SystemConfig.query.first()
        
        # 【核心修复 1】：不管是谁（包括管理员），只要发出请求，第一件事就是检查是否过期
        if config and config.is_maintenance:
            now_bj = get_bj_time()
            if config.end_time and now_bj > config.end_time:
                config.is_maintenance = False
                db.session.commit()
                # 如果用户此时正在访问维护页，过期后直接帮他跳回正常的首页
                if request.endpoint == 'maintenance_page':
                    return redirect(url_for('index'))

        # 检查白名单
        allowed_endpoints = ['login', 'logout', 'maintenance_page', 'api_send_email_code', 'api_verify_email_code']
        if request.endpoint in allowed_endpoints:
            return

        # 管理员和教师已登录，直接放行
        if current_user.is_authenticated and current_user.role in ['admin', 'teacher']:
            return

        # 如果系统依然在维护状态（针对学生）
        if config and config.is_maintenance:
            if request.endpoint == 'change_password':
                flash('系统维护中，暂时无法修改密码。', 'error')
                return redirect(url_for('maintenance_page'))

            if not current_user.is_authenticated:
                return redirect(url_for('login'))

            if request.method == 'POST' or request.path.startswith('/api/'):
                return jsonify({"error": "maintenance", "message": config.message}), 503

            return redirect(url_for('maintenance_page'))
    except Exception:
        pass 

@app.route('/maintenance')
def maintenance_page():
    config = SystemConfig.query.first()
    msg = config.message if config else '系统维护中...'
    start_str = config.start_time.strftime('%Y-%m-%d %H:%M') if config and config.start_time else None
    end_str = config.end_time.strftime('%Y-%m-%d %H:%M') if config and config.end_time else None
    return render_template('maintenance.html', message=msg, start_time=start_str, end_time=end_str)

def get_pa_stats():
    token = os.environ.get('PA_TOKEN')
    username = os.environ.get('PA_USERNAME')
    
    cpu_data = {}
    if token and username:
        try:
            headers = {'Authorization': f'Token {token}'}
            cpu_res = requests.get(f'https://www.pythonanywhere.com/api/v0/user/{username}/cpu/', headers=headers, timeout=3)
            if cpu_res.status_code == 200:
                cpu_data = cpu_res.json()
        except Exception:
            pass

    cpu_usage = cpu_data.get('daily_cpu_total_usage_seconds', 0)
    cpu_limit = cpu_data.get('daily_cpu_limit_seconds', 100)
    cpu_pct = round((cpu_usage / cpu_limit) * 100, 1) if cpu_limit else 0
    
    upload_size = get_folder_size(app.config['UPLOAD_FOLDER'])
    base_size = 5.25 
    app_disk_usage = round(base_size + upload_size, 2)
    
    disk_limit = 512.0
    disk_pct = round((app_disk_usage / disk_limit) * 100, 1)
    
    return {
        'cpu_usage': round(cpu_usage, 1),
        'cpu_limit': cpu_limit,
        'cpu_pct': cpu_pct,
        'cpu_color': 'bg-red-500' if cpu_pct > 70 else 'bg-yellow-400' if cpu_pct > 40 else 'bg-green-500',
        'disk_usage': app_disk_usage,
        'disk_limit': disk_limit,
        'disk_pct': disk_pct,
        'disk_color': 'bg-red-500' if disk_pct > 80 else 'bg-yellow-400' if disk_pct > 50 else 'bg-green-500',
        'api_connected': bool(token and username)
    }

@app.route('/')
def index():
    if not current_user.is_authenticated:
        return redirect(url_for('login'))
    return redirect(url_for(f'{current_user.role}'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        user = User.query.filter_by(username=request.form.get('username')).first()
        if user and check_password_hash(user.password_hash, request.form.get('password')):
            login_user(user)
            
            fp = request.form.get('device_fingerprint', 'unknown')
            if fp != 'unknown':
                fps = user.known_fingerprints.split(',') if user.known_fingerprints else []
                if fp not in fps:
                    fps.insert(0, fp)
                    user.known_fingerprints = ','.join(fps[:3])
                    db.session.commit()
            
            recent_log = ActionLog.query.filter(
                ActionLog.student_id.like(f"{user.username}%"),
                ActionLog.action == "登录了系统",
                ActionLog.time >= get_bj_time() - timedelta(seconds=60)
            ).first()
            
            if not recent_log:
                log_action(user.username, "登录了系统", request)
            
            # 如果当前在维护，且登录的是学生，直接踢到维护页
            config = SystemConfig.query.first()
            if config and config.is_maintenance and user.role == 'student':
                now_bj = get_bj_time()
                if config.end_time and now_bj > config.end_time:
                    config.is_maintenance = False
                    db.session.commit()
                    return redirect(url_for('index'))
                    
                return redirect(url_for('maintenance_page'))

            return redirect(url_for('index'))
        flash('学号或密码错误', 'error')
    
    contact_email = os.environ.get('CONTACT_EMAIL', '')
    return render_template('login.html', contact_email=contact_email)

@app.route('/api/send_email_code', methods=['POST'])
def api_send_email_code():
    data = request.get_json()
    student_id = data.get('student_id', '').strip()
    student_name = data.get('student_name', '').strip()
    req_fp = data.get('fingerprint', 'unknown')

    user = User.query.filter_by(username=student_id).first()
    
    if not user or user.name != student_name:
        return jsonify({"success": False, "message": "学号或姓名错误，请检查输入"})
        
    if not user.email:
        return jsonify({"success": False, "message": "⚠️ 您未绑定邮箱，无法自助重置密码。请直接联系管理员核实身份后进行人工重置。"})

    code = str(random.randint(100000, 999999))
    session['reset_code'] = code
    session['reset_id'] = student_id
    session['reset_time'] = datetime.now().timestamp()

    is_known = False
    if req_fp != 'unknown' and user.known_fingerprints and req_fp in user.known_fingerprints.split(','):
        is_known = True
        
    warning_text = ""
    if not is_known and user.known_fingerprints:
        warning_text = "\n\n⚠️【安全警告】系统检测到此次请求来自一台您从未使用过的新设备！如果这不是您本人的操作，请忽略此邮件，并立即联系管理员！"

    mail_user = os.environ.get('GMAIL_USER')
    mail_pass = os.environ.get('GMAIL_PASS')

    if not mail_user or not mail_pass:
        return jsonify({"success": False, "message": "管理员未配置发信邮箱，无法发送验证码。"})

    try:
        message = MIMEText(f"您好，{user.name}：\n\n您正在申请重置作业系统的密码。您的验证码是：{code}\n\n验证码5分钟内有效。如非本人操作，请忽略本邮件。{warning_text}", 'plain', 'utf-8')
        message['From'] = Header(f"作业提交系统 <{mail_user}>")
        message['To'] = Header(user.email)
        message['Subject'] = Header("【作业系统】密码重置验证码")

        smtpObj = smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=10)
        smtpObj.login(mail_user, mail_pass)
        smtpObj.sendmail(mail_user, [user.email], message.as_string())
        smtpObj.quit()
        
        return jsonify({"success": True, "message": f"验证码已发送至您的邮箱：{user.email[:3]}***{user.email[-4:]}\n\n(如果没收到，请留意垃圾箱)"})
    except smtplib.SMTPAuthenticationError:
        return jsonify({"success": False, "message": "邮箱认证失败，请检查管理员配置的应用专用密码是否正确。"})
    except Exception as e:
        return jsonify({"success": False, "message": f"邮件发送失败，请稍后再试。错误信息：{str(e)}"})

@app.route('/api/verify_email_code', methods=['POST'])
def api_verify_email_code():
    data = request.get_json()
    code = data.get('code', '').strip()

    save_code = session.get('reset_code')
    save_id = session.get('reset_id')
    save_time = session.get('reset_time')

    if not save_code or not save_id or not save_time:
        return jsonify({"success": False, "message": "请先获取验证码"})

    if datetime.now().timestamp() - save_time > 300:
        return jsonify({"success": False, "message": "验证码已过期，请重新获取"})

    if code != save_code:
        return jsonify({"success": False, "message": "验证码错误，请检查输入"})

    user = User.query.filter_by(username=save_id).first()
    if user:
        user.password_hash = generate_password_hash(user.username)
        db.session.commit()
        log_action(user.username, "通过邮箱重置了密码", request)
        session.pop('reset_code', None)
        session.pop('reset_id', None)
        session.pop('reset_time', None)
        return jsonify({"success": True, "message": f"密码已成功重置为您的学号【{user.username}】，请返回登录！"})
        
    return jsonify({"success": False, "message": "用户不存在"})

@app.route('/logout')
@login_required
def logout():
    logout_user()
    return redirect(url_for('login'))

@app.route('/change_password', methods=['GET', 'POST'])
@login_required
def change_password():
    if request.method == 'POST':
        old_pwd = request.form.get('old_password')
        new_pwd = request.form.get('new_password')
        confirm_pwd = request.form.get('confirm_password')

        if not old_pwd or not new_pwd or not confirm_pwd:
            flash('所有输入框均为必填项！', 'error')
            return redirect(url_for('change_password'))

        if not check_password_hash(current_user.password_hash, old_pwd):
            flash('原密码错误，请重试！', 'error')
            return redirect(url_for('change_password'))

        if len(new_pwd.strip()) < 6:
            flash('新密码长度不能少于6位！', 'error')
            return redirect(url_for('change_password'))

        if new_pwd != confirm_pwd:
            flash('两次输入的新密码不一致！', 'error')
            return redirect(url_for('change_password'))

        if new_pwd == old_pwd:
            flash('新密码不能与原密码相同！', 'error')
            return redirect(url_for('change_password'))

        current_user.password_hash = generate_password_hash(new_pwd.strip())
        db.session.commit()
        log_action(current_user.username, "修改了登录密码", request)
        flash('密码修改成功！请牢记新密码。', 'success')
        return redirect(url_for(f'{current_user.role}'))

    contact_email = os.environ.get('CONTACT_EMAIL', '')
    return render_template('change_password.html', contact_email=contact_email)

@app.route('/api/submission_count')
@login_required
def submission_count():
    if current_user.role not in ['admin', 'teacher']:
        return jsonify({"error": "unauthorized"}), 403
    total = Submission.query.count()
    return jsonify({"total": total})

@app.route('/admin/toggle_maintenance', methods=['POST'])
@login_required
def toggle_maintenance():
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    config = SystemConfig.query.first()
    if config:
        config.message = request.form.get('message', config.message).strip()
        start_str = request.form.get('start_time')
        end_str = request.form.get('end_time')
        
        if start_str:
            config.start_time = datetime.strptime(start_str, '%Y-%m-%dT%H:%M')
        if end_str:
            config.end_time = datetime.strptime(end_str, '%Y-%m-%dT%H:%M')
            
        action = request.form.get('action', 'toggle')
        
        if action == 'save':
            db.session.commit()
            flash('维护设置已保存！(当前维护状态未改变)', 'success')
        else:
            config.is_maintenance = not config.is_maintenance
            db.session.commit()
            status = "开启" if config.is_maintenance else "关闭"
            flash(f'系统维护模式已{status}！', 'success')
            
    return redirect(url_for('admin'))

@app.route('/admin/upload_materials/<int:assignment_id>', methods=['POST'])
@login_required
def upload_materials(assignment_id):
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    a = Assignment.query.get(assignment_id)
    if not a: return "作业不存在", 404
    
    material_files = request.files.getlist('material_files')
    saved_materials = a.materials.split(',') if a.materials else []
    
    for mat in material_files:
        if mat and mat.filename != '':
            ext_m = os.path.splitext(mat.filename)[1].lower()
            safe_m_name = f"mat_{a.id}_{mat.filename}"
            for char in ['\\', '/', ':', '*', '?', '"', '<', '>', '|', '\n', '\r']:
                safe_m_name = safe_m_name.replace(char, '')
            
            mat.save(os.path.join(app.config['UPLOAD_FOLDER'], safe_m_name))
            if safe_m_name not in saved_materials:
                saved_materials.append(safe_m_name)
                
    if saved_materials:
        a.materials = ",".join(saved_materials)
        db.session.commit()
    
    flash('材料补传成功！', 'success')
    return redirect(request.referrer or url_for('admin'))

@app.route('/admin/delete_material/<int:assignment_id>/<path:filename>')
@login_required
def delete_material(assignment_id, filename):
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    a = Assignment.query.get(assignment_id)
    if a and a.materials:
        mats = a.materials.split(',')
        if filename in mats:
            mats.remove(filename)
            a.materials = ",".join(mats) if mats else None
            db.session.commit()
            
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            if os.path.exists(filepath):
                os.remove(filepath)
                
            flash('材料已成功删除', 'success')
    return redirect(request.referrer or url_for('admin'))

@app.route('/admin', methods=['GET', 'POST'])
@login_required
def admin():
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    
    all_users = User.query.all()
    valid_classes = sorted(list(set([u.class_name for u in all_users if u.role in ['student', 'admin'] and u.username != 'admin' and u.class_name])))

    if request.method == 'POST' and 'create_assignment' in request.form:
        upload_limit = read_upload_limit()
        if upload_limit is None:
            return redirect(url_for(request.endpoint))
        title = request.form.get('title')
        deadline_str = request.form.get('deadline')
        target_class = request.form.get('target_class', '').strip()
        check_keyword = request.form.get('check_keyword', '').strip()
        
        if not target_class:
            flash('发布失败：目标班级不能为空！如果要发给所有人，请填“全部班级”。', 'error')
            return redirect(url_for('admin'))

        if title and deadline_str:
            deadline = datetime.strptime(deadline_str, '%Y-%m-%dT%H:%M')
            
            if deadline < get_bj_time():
                flash('🚨 发布失败：截止时间不能早于当前时间，请重新选择！', 'error')
                return redirect(url_for('admin'))
                
            if target_class != '全部班级' and target_class not in valid_classes:
                flash(f'⚠️ 发布失败：系统里不存在名为 [{target_class}] 的班级，请检查是否打错字！', 'error')
                return redirect(url_for('admin'))

            new_assignment = Assignment(
                title=title, 
                deadline=deadline, 
                class_name=target_class,
                upload_limit_mb=upload_limit,
                use_major_filename=request.form.get('use_major_filename') == '1',
                check_keyword=check_keyword if check_keyword else None,
                publish_time=get_bj_time()
            )
            db.session.add(new_assignment)
            db.session.commit()

            material_files = request.files.getlist('material_files')
            saved_materials = []
            
            for mat in material_files:
                if mat and mat.filename != '':
                    ext_m = os.path.splitext(mat.filename)[1].lower()
                    safe_m_name = f"mat_{new_assignment.id}_{mat.filename}"
                    for char in ['\\', '/', ':', '*', '?', '"', '<', '>', '|', '\n', '\r']:
                        safe_m_name = safe_m_name.replace(char, '')
                    
                    mat.save(os.path.join(app.config['UPLOAD_FOLDER'], safe_m_name))
                    saved_materials.append(safe_m_name)
            
            if saved_materials:
                new_assignment.materials = ",".join(saved_materials)
                db.session.commit()

            flash('作业创建成功！', 'success')
            
    if request.method == 'POST' and 'batch_import' in request.form:
        student_data = request.form.get('student_data')
        include_major = request.form.get('include_major') == '1'
        updated_count = 0
        major_count = 0
        cleared_email_count = 0
        lines = student_data.splitlines()
        count = 0
        invalid_count = 0 
        
        for line in lines:
            # 兼容从带反斜杠换行的文本中粘贴名单，保留空列。
            line = line.rstrip(' ').removesuffix('\\')
            line_str = line.strip()
            if not line_str or '学号' in line_str or '姓名' in line_str:
                continue
            
            if '\t' in line:
                parts = [field.strip() for field in line.split('\t')]
            elif re.search(r'[,，]', line):
                parts = [field.strip() for field in re.split(r'[,，]', line)]
            else:
                parts = line_str.split()

            # 旧名单第 4 列是邮箱或 QQ，第 5 列可为角色。
            fourth = parts[3] if len(parts) >= 4 else ''
            has_major = include_major or (
                bool(fourth) and '@' not in fourth and not fourth.isdigit()
                and fourth.lower() not in ('admin', 'teacher', 'student')
            )
            if has_major and (not fourth or '@' in fourth or fourth.isdigit() or not all(parts[:3])):
                invalid_count += 1
                continue
            if len(parts) >= 2:
                major = parts.pop(3) if has_major else None
                username = parts[0].strip()
                name = parts[1].strip()
                
                if not username.isdigit() or not name:
                    invalid_count += 1
                    continue

                class_name = parts[2].strip() if len(parts) >= 3 else '默认班级'
                email = parts[3].strip() if len(parts) >= 4 else None 
                role = 'student'
                
                if len(parts) >= 5 and parts[4].strip().lower() in ['admin', 'teacher']:
                    role = parts[4].strip().lower()

                if email and email.isdigit():
                    email = f"{email}@qq.com"
                elif email and '@' not in email:
                    invalid_count += 1
                    continue
                if major:
                    major_count += 1

                existing_user = User.query.filter_by(username=username).first()
                if not existing_user:
                    new_user = User(
                        username=username,
                        password_hash=generate_password_hash(username),
                        role=role,
                        name=name,
                        class_name=class_name,
                        major=major,
                        email=email
                    )
                    db.session.add(new_user)
                    count += 1
                else:
                    updated_count += 1
                    # 在更新专业前同时核对原专业和本次导入的专业。
                    old_email = (existing_user.email or '').strip()
                    if email:
                        existing_user.email = email
                    elif old_email and '@' not in old_email and (
                        existing_user.email_status == 'major' or old_email == major
                    ):
                        existing_user.email = None
                        cleared_email_count += 1
                    if major:
                        existing_user.major = major
                    existing_user.class_name = class_name
                    if role != 'student': existing_user.role = role
        db.session.commit()
        
        summary = f'新增 {count} 人，更新 {updated_count} 人，其中写入专业 {major_count} 人。'
        if cleared_email_count:
            summary += f'已清除 {cleared_email_count} 人邮箱栏中的专业名称。'
        if invalid_count:
            summary += f'跳过 {invalid_count} 行，请检查列顺序。邮箱可留空。'
        flash(summary, 'success' if count or updated_count else 'error')

    if request.method == 'POST' and 'change_password' in request.form:
        user = User.query.get(request.form.get('user_id'))
        action = request.form.get('action')
        if user:
            if action == 'reset':
                user.password_hash = generate_password_hash(user.username)
                db.session.commit()
                flash(f'已将 {user.name} 的密码重置为学号', 'success')
            elif action == 'change':
                new_pwd = request.form.get('new_password')
                if new_pwd:
                    user.password_hash = generate_password_hash(new_pwd)
                    db.session.commit()
                    flash(f'已修改 {user.name} 的密码', 'success')

    assignments = Assignment.query.order_by(Assignment.id.desc()).all()
    users = User.query.order_by(User.role.asc(), User.class_name.asc(), User.username.asc()).all()
    
    all_classes = sorted(list(set([u.class_name for u in users if u.role in ['student', 'admin'] and u.username != 'admin' and u.class_name])))
    student_class_map = {u.username: u.class_name for u in users if u.role in ['student', 'admin'] and u.username != 'admin'}
    
    stats = {}
    report = {}
    need_backup = []
    now_bj = get_bj_time()
    
    for a in assignments:
        subs = Submission.query.filter_by(assignment_id=a.id).all()
        submitted_ids = [s.student_id for s in subs]
        
        for sub in subs:
            sub.class_name = student_class_map.get(sub.student_id, '默认班级')
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], sub.file_name)
            sub.file_exists = os.path.exists(filepath)
            sub_time_bj = sub.submit_time + timedelta(hours=8)
            sub.is_late = sub_time_bj > a.deadline
        
        if a.class_name == '全部班级':
            target_students = [u for u in users if u.role in ['student', 'admin'] and u.username != 'admin']
        else:
            target_students = [u for u in users if u.role in ['student', 'admin'] and u.username != 'admin' and u.class_name == a.class_name]
            
        not_submitted = [s for s in target_students if s.username not in submitted_ids]
        
        stats[a.id] = {'total': len(subs), 'files': [s.file_name for s in subs]}
        
        subs.sort(key=lambda x: (x.class_name, x.student_id))
        not_submitted.sort(key=lambda x: (x.class_name, x.username))
        
        lost_names = [sub.student_name for sub in subs if not sub.file_exists and not sub.is_cleared]
        
        report[a.id] = {
            'submitted': subs, 
            'not_submitted': not_submitted,
            'lost_names': lost_names,
            'lost_names_str': '、'.join(lost_names)
        }
        
        is_closed = a.is_forced_closed or (now_bj > a.deadline and not a.is_active)
        if is_closed and len(subs) > 0 and len(subs) > a.last_download_count:
            need_backup.append(a.title)

    pa_stats = get_pa_stats()
    current_total_subs = Submission.query.count()
    sys_config = SystemConfig.query.first()
    action_logs = ActionLog.query.order_by(ActionLog.id.desc()).limit(50).all()

    return render_template('admin.html', 
                           users=users, 
                           assignments=assignments, 
                           stats=stats, 
                           report=report, 
                           now=now_bj,
                           need_backup=need_backup,
                           current_total_subs=current_total_subs,
                           pa_stats=pa_stats,
                           all_classes=all_classes,
                           sys_config=sys_config,
                           action_logs=action_logs)

@app.route('/admin/export_summary')
@login_required
def export_summary():
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    
    users = User.query.order_by(User.class_name.asc(), User.username.asc()).all()
    assignments = Assignment.query.order_by(Assignment.id.asc()).all()
    all_classes = sorted(list(set([u.class_name for u in users if u.role in ['student', 'admin'] and u.username != 'admin' and u.class_name])))
    
    style_submitted = {'font': Font(color="000000")} 
    style_late = {'font': Font(color="000000")} 
    style_pending = {'font': Font(color="ED7D31", bold=True)} 
    style_overdue = {'fill': PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"), 'font': Font(color="9C0006", bold=True)}
    
    now_bj = get_bj_time()

    memory_file = io.BytesIO()
    with zipfile.ZipFile(memory_file, 'w', zipfile.ZIP_DEFLATED) as zf:
        for cls in all_classes:
            students = [u for u in users if u.role in ['student', 'admin'] and u.username != 'admin' and u.class_name == cls]
            if not students: continue
            cls_assignments = [a for a in assignments if a.class_name == cls or a.class_name == '全部班级']
            
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = f"{cls}班总表"
            header = ['学号', '姓名'] + [a.title for a in cls_assignments]
            ws.append(header)
            header_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
            for cell in ws[1]:
                cell.font = Font(bold=True)
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center', vertical='center')
            
            for stu in students:
                row = [str(stu.username), stu.name]
                col_styles = [] 
                for a in cls_assignments:
                    is_overdue = now_bj > a.deadline
                    sub = Submission.query.filter_by(assignment_id=a.id, student_id=stu.username).first()
                    if sub:
                        sub_time_bj = sub.submit_time + timedelta(hours=8)
                        if sub_time_bj > a.deadline:
                            row.append('已交(补交)')
                            col_styles.append(style_late)
                        else:
                            row.append('已交')
                            col_styles.append(style_submitted)
                    else:
                        row.append('未交')
                        if is_overdue: col_styles.append(style_overdue) 
                        else: col_styles.append(style_pending) 
                ws.append(row)
                current_row = ws.max_row
                for idx, style_dict in enumerate(col_styles):
                    cell = ws.cell(row=current_row, column=idx + 3)
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    if 'fill' in style_dict: cell.fill = style_dict['fill']
                    if 'font' in style_dict: cell.font = style_dict['font']
            
            for col_idx, column_cells in enumerate(ws.columns, 1):
                max_length = 0
                column_letter = get_column_letter(col_idx)
                for cell in column_cells:
                    try:
                        if cell.value:
                            length = sum(2 if ord(c) > 127 else 1 for c in str(cell.value))
                            if length > max_length: max_length = length
                    except: pass
                ws.column_dimensions[column_letter].width = max_length + 4
                
            excel_stream = io.BytesIO()
            wb.save(excel_stream)
            excel_stream.seek(0)
            zf.writestr(f"{cls}_作业总表.xlsx", excel_stream.getvalue())
            
    memory_file.seek(0)
    return send_file(memory_file, mimetype='application/zip', as_attachment=True, download_name=f"分班作业总表_{get_bj_time().strftime('%Y%m%d')}.zip")

@app.route('/admin/toggle_archive/<int:assignment_id>')
@login_required
def toggle_archive(assignment_id):
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    a = Assignment.query.get(assignment_id)
    if a:
        if not a.is_archived:
            now_bj = get_bj_time()
            is_closed = a.is_forced_closed or (now_bj > a.deadline and not a.is_active)
            if not is_closed:
                flash('🚨 归档失败：该作业目前仍在开放中！请先点击【强制截止】或等待截止时间结束，再进行归档整理。', 'error')
                return redirect(request.referrer or url_for('admin'))
        
        a.is_archived = not a.is_archived
        db.session.commit()
        status = "已归档" if a.is_archived else "已取消归档"
        flash(f'作业 [{a.title}] {status}', 'success')
    return redirect(request.referrer or url_for('admin'))

@app.route('/admin/delete_user/<int:user_id>')
@login_required
def delete_user(user_id):
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    user = User.query.get(user_id)
    if user and user.username != 'admin' and user.username != current_user.username:
        db.session.delete(user)
        db.session.commit()
        flash(f'用户 {user.name} 已删除', 'success')
    return redirect(url_for('admin'))

@app.route('/admin/delete_assignment/<int:id>')
@login_required
def delete_assignment(id):
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    a = Assignment.query.get(id)
    if a:
        subs = Submission.query.filter_by(assignment_id=id).all()
        if len(subs) > 0 and len(subs) > a.last_download_count:
            flash('🚨 危险操作被拦截：该作业还有未打包下载的文件，为防止数据丢失，禁止删除！请先打包下载。', 'error')
            return redirect(request.referrer or url_for('admin'))

        for sub in subs:
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], sub.file_name)
            if os.path.exists(filepath): os.remove(filepath)
            db.session.delete(sub)
            
        if a.materials:
            for mat_name in a.materials.split(','):
                mat_path = os.path.join(app.config['UPLOAD_FOLDER'], mat_name)
                if os.path.exists(mat_path):
                    os.remove(mat_path)

        db.session.delete(a)
        db.session.commit()
        flash('作业及所有材料、提交文件已彻底删除', 'success')
    return redirect(request.referrer or url_for('admin'))

@app.route('/admin/clear_files/<int:assignment_id>')
@login_required
def clear_files(assignment_id):
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    a = Assignment.query.get(assignment_id)
    subs = Submission.query.filter_by(assignment_id=assignment_id).all()
    count = 0
    
    if len(subs) > a.last_download_count:
        flash('🚨 危险操作被拦截：该作业还有未打包下载的文件，为防止数据丢失，禁止清空！请先打包下载。', 'error')
        return redirect(request.referrer or url_for('admin'))

    for sub in subs:
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], sub.file_name)
        if os.path.exists(filepath):
            os.remove(filepath)
            count += 1
        sub.is_cleared = True
    
    db.session.commit()
    flash(f'已清空 {count} 个物理文件，已交名单和记录已保留！', 'success')
    return redirect(request.referrer or url_for('admin'))

@app.route('/admin/mark_lost_as_cleared/<int:assignment_id>')
@login_required
def mark_lost_as_cleared(assignment_id):
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    subs = Submission.query.filter_by(assignment_id=assignment_id).all()
    fixed_count = 0
    for sub in subs:
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], sub.file_name)
        if not os.path.exists(filepath) and not sub.is_cleared:
            sub.is_cleared = True
            fixed_count += 1
    db.session.commit()
    flash(f'已将 {fixed_count} 个丢失的文件记录标记为“管理员已清理”，名单已保留。', 'success')
    return redirect(request.referrer or url_for('admin'))

@app.route('/admin/toggle_assignment/<int:id>')
@login_required
def toggle_assignment(id):
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    a = Assignment.query.get(id)
    if a:
        if a.is_active:
            a.is_active = False
        else:
            a.is_active = True
            a.is_forced_closed = False 
        db.session.commit()
        flash(f'作业 [{a.title}] 状态已切换', 'success')
    return redirect(request.referrer or url_for('admin'))

@app.route('/admin/force_close/<int:assignment_id>')
@login_required
def force_close(assignment_id):
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    a = Assignment.query.get(assignment_id)
    if a:
        a.is_active = False
        a.is_forced_closed = True
        db.session.commit()
        flash(f'作业 [{a.title}] 已强制截止', 'success')
    return redirect(request.referrer or url_for('admin'))

@app.route('/admin/cancel_force_close/<int:assignment_id>')
@login_required
def cancel_force_close(assignment_id):
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    a = Assignment.query.get(assignment_id)
    if a:
        a.is_forced_closed = False
        db.session.commit()
        flash(f'作业 [{a.title}] 已解除强制截止', 'success')
    return redirect(request.referrer or url_for('admin'))

@app.route('/admin/update_deadline/<int:assignment_id>', methods=['POST'])
@login_required
def update_deadline(assignment_id):
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    a = Assignment.query.get(assignment_id)
    new_time_str = request.form.get('new_deadline')
    if a and new_time_str:
        try:
            new_time = datetime.strptime(new_time_str, '%Y-%m-%dT%H:%M')
            
            if new_time < get_bj_time():
                flash('🚨 修改失败：截止时间不能早于当前时间！', 'error')
                return redirect(request.referrer or url_for('admin'))

            a.deadline = new_time
            a.is_forced_closed = False 
            a.reminder_sent = False 
            db.session.commit()
            flash(f'作业 [{a.title}] 截止时间已更新', 'success')
        except Exception:
            flash('时间格式错误，更新失败', 'error')
    return redirect(request.referrer or url_for('admin'))

@app.route('/admin/update_class/<int:assignment_id>', methods=['POST'])
@login_required
def update_class(assignment_id):
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    a = Assignment.query.get(assignment_id)
    new_class = request.form.get('new_class', '').strip()
    if a:
        if not new_class:
            new_class = '全部班级'
        a.class_name = new_class
        db.session.commit()
        flash(f'作业 [{a.title}] 目标班级已修改为: {new_class}', 'success')
    return redirect(request.referrer or url_for('admin'))

@app.post('/admin/update_upload_limit/<int:assignment_id>')
@login_required
def update_upload_limit(assignment_id):
    if current_user.role not in ['admin', 'teacher']:
        return "无权限访问", 403
    assignment = db.get_or_404(Assignment, assignment_id)
    limit = read_upload_limit()
    if limit is not None:
        assignment.upload_limit_mb = limit
        db.session.commit()
        flash(f'《{assignment.title}》上传上限已修改为 {limit} MB。', 'success')
    return redirect(url_for(current_user.role))


@app.route('/admin/update_naming/<int:assignment_id>', methods=['POST'])
@login_required
def update_naming(assignment_id):
    if current_user.role not in ['admin', 'teacher']:
        return "无权限访问", 403
    assignment = db.get_or_404(Assignment, assignment_id)
    assignment.use_major_filename = request.form.get('use_major_filename') == '1'
    db.session.commit()
    flash(f'《{assignment.title}》下载文件名已更新，已交作业也会使用新格式。', 'success')
    return redirect(url_for(current_user.role))

@app.route('/admin/update_keyword/<int:assignment_id>', methods=['POST'])
@login_required
def update_keyword(assignment_id):
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    a = Assignment.query.get(assignment_id)
    new_keyword = request.form.get('new_keyword', '').strip()
    if a:
        a.check_keyword = new_keyword[:50] if new_keyword else None
        db.session.commit()
        if a.check_keyword:
            flash(f'作业 [{a.title}] 的必含词已更新为: {a.check_keyword}', 'success')
        else:
            flash(f'作业 [{a.title}] 的必含词已清除（不再校验）', 'success')
    return redirect(request.referrer or url_for('admin'))

@app.route('/admin/delete_submission/<int:submission_id>')
@login_required
def delete_submission(submission_id):
    if current_user.role not in ['admin', 'teacher']: return "无权限访问", 403
    sub = Submission.query.get(submission_id)
    if sub:
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], sub.file_name)
        if os.path.exists(filepath): os.remove(filepath)
        db.session.delete(sub)
        db.session.commit()
        flash(f'已删除 {sub.student_name} 的提交记录。', 'success')
    return redirect(request.referrer or url_for('admin'))

@app.route('/teacher', methods=['GET', 'POST'])
@login_required
def teacher():
    if current_user.role != 'teacher': return "无权限访问", 403
    
    all_users = User.query.all()
    valid_classes = sorted(list(set([u.class_name for u in all_users if u.role in ['student', 'admin'] and u.username != 'admin' and u.class_name])))

    if request.method == 'POST' and 'create_assignment' in request.form:
        upload_limit = read_upload_limit()
        if upload_limit is None:
            return redirect(url_for(request.endpoint))
        title = request.form.get('title')
        deadline_str = request.form.get('deadline')
        target_class = request.form.get('target_class', '').strip()
        check_keyword = request.form.get('check_keyword', '').strip()
        
        if not target_class:
            flash('发布失败：目标班级不能为空！如果要发给所有人，请填“全部班级”。', 'error')
            return redirect(url_for('teacher'))

        if title and deadline_str:
            deadline = datetime.strptime(deadline_str, '%Y-%m-%dT%H:%M')
            
            if deadline < get_bj_time():
                flash('🚨 发布失败：截止时间不能早于当前时间，请重新选择！', 'error')
                return redirect(url_for('teacher'))
                
            if target_class != '全部班级' and target_class not in valid_classes:
                flash(f'⚠️ 发布失败：系统里不存在名为 [{target_class}] 的班级，请检查是否打错字！', 'error')
                return redirect(url_for('teacher'))

            new_assignment = Assignment(
                title=title, 
                deadline=deadline, 
                class_name=target_class,
                upload_limit_mb=upload_limit,
                use_major_filename=request.form.get('use_major_filename') == '1',
                check_keyword=check_keyword if check_keyword else None,
                publish_time=get_bj_time()
            )
            db.session.add(new_assignment)
            db.session.commit()

            material_files = request.files.getlist('material_files')
            saved_materials = []
            
            for mat in material_files:
                if mat and mat.filename != '':
                    ext_m = os.path.splitext(mat.filename)[1].lower()
                    safe_m_name = f"mat_{new_assignment.id}_{mat.filename}"
                    for char in ['\\', '/', ':', '*', '?', '"', '<', '>', '|', '\n', '\r']:
                        safe_m_name = safe_m_name.replace(char, '')
                    
                    mat.save(os.path.join(app.config['UPLOAD_FOLDER'], safe_m_name))
                    saved_materials.append(safe_m_name)
            
            if saved_materials:
                new_assignment.materials = ",".join(saved_materials)
                db.session.commit()

            flash('作业创建成功！', 'success')
            return redirect(url_for('teacher'))

    assignments = Assignment.query.order_by(Assignment.id.desc()).all()
    submissions = Submission.query.all()
    
    all_students = User.query.filter(User.role.in_(['student', 'admin']), User.username != 'admin').all()
    student_class_map = {u.username: u.class_name for u in all_students}
    all_classes = sorted(list(set([u.class_name for u in all_students if u.class_name])))
    
    now_bj = get_bj_time()
    report = {}
    for a in assignments:
        sub_list = [s for s in submissions if s.assignment_id == a.id]
        submitted_ids = [s.student_id for s in sub_list]
        
        for sub in sub_list:
            sub.class_name = student_class_map.get(sub.student_id, '默认班级')
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], sub.file_name)
            sub.file_exists = os.path.exists(filepath)
            sub_time_bj = sub.submit_time + timedelta(hours=8)
            sub.is_late = sub_time_bj > a.deadline
        
        if a.class_name == '全部班级':
            target_students = all_students
        else:
            target_students = [s for s in all_students if s.class_name == a.class_name]
            
        not_submitted = [s for s in target_students if s.username not in submitted_ids]
        
        sub_list.sort(key=lambda x: (x.class_name, x.student_id))
        not_submitted.sort(key=lambda x: (x.class_name, x.username))
            
        report[a.id] = {'submitted': sub_list, 'not_submitted': not_submitted}
        
    current_total_subs = Submission.query.count()
    return render_template('teacher.html', assignments=assignments, report=report, now=now_bj, current_total_subs=current_total_subs, all_classes=all_classes)

@app.route('/student', methods=['GET', 'POST'])
@login_required
def student():
    if current_user.role not in ['student', 'admin']: 
        flash('老师不需要交作业哦！', 'error')
        return redirect(url_for('teacher'))
        
    if request.method == 'POST':
        g.upload_stage = '接收上传文件'
        assignment_id = request.form.get('assignment_id')
        file = request.files.get('file')
        g.upload_stage = '读取作业设置'
        assignment = Assignment.query.get(assignment_id)
        force_submit = request.form.get('force_submit')
        
        now_bj = get_bj_time()
        if not assignment or (assignment.class_name != '全部班级' and assignment.class_name != current_user.class_name):
            return jsonify({"success": False, "message": "越权操作：该作业不属于你的班级！"}), 403
            
        if assignment.is_forced_closed or (now_bj > assignment.deadline and not assignment.is_active):
            return jsonify({"success": False, "message": "该作业已截止提交！"}), 403

        ext = os.path.splitext(file.filename)[1].lower() if file else ''
        if ext in SUBMISSION_EXTENSIONS:
            g.upload_stage = '校验文件'
            file.stream.seek(0, os.SEEK_END)
            size = file.stream.tell()
            file.stream.seek(0)
            if size > assignment.upload_limit_mb * MB:
                return jsonify({"success": False, "message": f"本次作业的文件不能超过 {assignment.upload_limit_mb} MB。"}), 413

            if ext in ['.doc', '.docx']:
                file_bytes = file.read()
                file.stream.seek(0)
                
                text_content, has_macro = extract_text_from_word(file_bytes)
                
                if has_macro:
                    return jsonify({"success": False, "message": "安全拦截：检测到文件包含恶意宏，已被拒绝提交！"}), 400
                
                if assignment.check_keyword and not force_submit:
                    clean_text = re.sub(r'\s+', '', text_content)
                    if assignment.check_keyword not in clean_text:
                        return jsonify({
                            "success": False, 
                            "warning": True, 
                            "message": f"系统检测到您的 Word 文件中似乎没有包含【{assignment.check_keyword}】。\n\n可能传错了文件。\n\n如果确认无误，请点击“确定”继续提交。"
                        }), 400

            safe_title = assignment.title
            for char in ['\\', '/', ':', '*', '?', '"', '<', '>', '|', '\n', '\r']:
                safe_title = safe_title.replace(char, '')
            filename = f"{current_user.username}_{current_user.name}_{safe_title}{ext}"
            
            g.upload_stage = '保存作业文件'
            file.save(os.path.join(app.config['UPLOAD_FOLDER'], filename))

            g.upload_stage = '更新提交记录'
            old_sub = Submission.query.filter_by(assignment_id=assignment_id, student_id=current_user.username).first()
            if old_sub:
                old_path = os.path.join(app.config['UPLOAD_FOLDER'], old_sub.file_name)
                if old_sub.file_name != filename and os.path.exists(old_path):
                    os.remove(old_path)
                db.session.delete(old_sub)
            
            db.session.add(Submission(assignment_id=assignment_id, student_id=current_user.username, student_name=current_user.name, file_name=filename, is_cleared=False))
            db.session.commit()
            
            log_action(current_user.username, f"提交了《{assignment.title}》 (ID:{assignment_id})", request)
            
            return jsonify({"success": True, "message": "作业提交成功！"})
        else:
            return jsonify({"success": False, "message": f"只支持上传 {SUBMISSION_FORMATS} 格式！"}), 400
            
    assignments = Assignment.query.filter(
        (Assignment.class_name == current_user.class_name) | (Assignment.class_name == '全部班级')
    ).order_by(Assignment.id.desc()).all()
    
    my_subs = {s.assignment_id: s for s in Submission.query.filter_by(student_id=current_user.username).all()}
    
    for s in my_subs.values():
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], s.file_name)
        s.file_exists = os.path.exists(filepath)
        
    now_bj = get_bj_time()

    pending_assignments = []
    overdue_assignments = []
    submitted_assignments = []
    lost_files = [] 

    for a in assignments:
        sub = my_subs.get(a.id)
        is_expired = a.is_forced_closed or (now_bj > a.deadline and not a.is_active)
        
        if sub:
            submitted_assignments.append(a)
            if not sub.file_exists and not sub.is_cleared:
                lost_files.append(a)
        elif is_expired:
            overdue_assignments.append(a)
        else:
            pending_assignments.append(a)

    total_count = len(assignments)
    submitted_count = len(submitted_assignments)
    pending_count = len(pending_assignments)
    overdue_count = len(overdue_assignments)

    percent = 0
    if total_count > 0:
        percent = int(round(submitted_count / total_count * 100))

    return render_template('student.html', 
                           submission_extensions=SUBMISSION_EXTENSIONS,
                           submission_formats=SUBMISSION_FORMATS,
                           pending_assignments=pending_assignments,
                           overdue_assignments=overdue_assignments,
                           submitted_assignments=submitted_assignments,
                           lost_files=lost_files, 
                           my_subs=my_subs, 
                           now=now_bj,
                           total_count=total_count,
                           submitted_count=submitted_count,
                           pending_count=pending_count,
                           overdue_count=overdue_count,
                           percent=percent)

@app.route('/student/delete/<int:assignment_id>')
@login_required
def student_delete(assignment_id):
    if current_user.role not in ['student', 'admin']: return "无权限访问", 403
    sub = Submission.query.filter_by(assignment_id=assignment_id, student_id=current_user.username).first()
    if sub:
        assignment = Assignment.query.get(assignment_id)
        title = assignment.title if assignment else "未知作业"
        
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], sub.file_name)
        if os.path.exists(filepath): os.remove(filepath)
        db.session.delete(sub)
        db.session.commit()
        
        log_action(current_user.username, f"撤回了《{title}》 (ID:{assignment_id})", request)
        
        flash('提交已撤回，你可以重新上传了。', 'success')
    return redirect(url_for('student'))

@app.route('/download/<filename>')
@login_required
def download_file(filename):
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    if not os.path.exists(filepath):
        flash('文件不存在或已被清理！', 'error')
        return redirect(request.referrer or url_for('index'))

    submissions = Submission.query.filter_by(file_name=filename)
    if current_user.role not in ['admin', 'teacher']:
        sub = submissions.filter_by(student_id=current_user.username).first()
        is_material = filename.startswith('mat_')
        
        if not sub and not is_material:
            flash('安全拦截：你无权下载其他人的作业！', 'error')
            return redirect(request.referrer or url_for('index'))

    else:
        sub = submissions.first()

    download_name = filename
    if sub:
        assignment = db.session.get(Assignment, sub.assignment_id)
        if assignment and assignment.use_major_filename:
            student = User.query.filter_by(username=sub.student_id).first()
            download_name = sub.download_name(assignment, student)
    return send_from_directory(app.config['UPLOAD_FOLDER'], filename, as_attachment=True, download_name=download_name)

# ==========================================
# 优化：带有压缩的打包下载逻辑
# ==========================================
@app.route('/download_zip/<int:assignment_id>')
@login_required
def download_zip(assignment_id):
    if current_user.role not in ['admin', 'teacher']: return "无权限", 403
    assignment = Assignment.query.get(assignment_id)
    subs = Submission.query.filter_by(assignment_id=assignment_id).all()
    
    if not subs:
        flash('该作业暂无学生提交，无法打包。', 'error')
        return redirect(request.referrer or url_for('index'))

    assignment.last_download_count = len(subs)
    db.session.commit()

    temp_zip = tempfile.NamedTemporaryFile(delete=False, suffix='.zip')
    temp_zip_path = temp_zip.name
    temp_zip.close()

    try:
        with zipfile.ZipFile(temp_zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
            all_students = User.query.filter(User.role.in_(['student', 'admin']), User.username != 'admin').all()
            students_by_id = {u.username: u for u in all_students}
            
            if assignment.class_name != '全部班级':
                target_students = [s for s in all_students if s.class_name == assignment.class_name]
                sub_ids = [s.student_id for s in subs]
                not_sub = [f"{s.username}-{s.name}" for s in target_students if s.username not in sub_ids]
                
                submitted_lines = []
                for s in subs:
                    sub_time_bj = s.submit_time + timedelta(hours=8)
                    filepath = os.path.join(app.config['UPLOAD_FOLDER'], s.file_name)
                    file_exists = os.path.exists(filepath)
                    
                    if sub_time_bj > assignment.deadline:
                        late_tag = " (补交)"
                    elif not file_exists:
                        late_tag = " (已清理)" if s.is_cleared else " (文件丢失)"
                    else:
                        late_tag = ""
                        
                    submitted_lines.append(f"{s.student_id}-{s.student_name}{late_tag}")
                
                list_content = f"【{assignment.title}】(目标: {assignment.class_name})\n\n已交名单({len(subs)}人):\n" + "\n".join(submitted_lines)
                list_content += f"\n\n未交名单({len(not_sub)}人):\n" + "\n".join(not_sub)
                zf.writestr('名单汇总.txt', list_content.encode('utf-8'))
                
                for sub in subs:
                    filepath = os.path.join(app.config['UPLOAD_FOLDER'], sub.file_name)
                    if os.path.exists(filepath):
                        zf.write(filepath, sub.download_name(assignment, students_by_id.get(sub.student_id)))
            else:
                classes_involved = sorted(list(set([u.class_name for u in all_students if u.class_name])))
                
                for cls in classes_involved:
                    folder = filename_part(cls)
                    cls_students = [s for s in all_students if s.class_name == cls]
                    cls_subs = [s for s in subs if s.student_id in students_by_id and students_by_id[s.student_id].class_name == cls]
                    cls_sub_ids = [s.student_id for s in cls_subs]
                    cls_not_sub = [f"{s.username}-{s.name}" for s in cls_students if s.username not in cls_sub_ids]
                    
                    cls_submitted_lines = []
                    for s in cls_subs:
                        sub_time_bj = s.submit_time + timedelta(hours=8)
                        filepath = os.path.join(app.config['UPLOAD_FOLDER'], s.file_name)
                        file_exists = os.path.exists(filepath)
                        
                        if sub_time_bj > assignment.deadline:
                            late_tag = " (补交)"
                        elif not file_exists:
                            late_tag = " (已清理)" if s.is_cleared else " (文件丢失)"
                        else:
                            late_tag = ""
                            
                        cls_submitted_lines.append(f"{s.student_id}-{s.student_name}{late_tag}")
                    
                    cls_list_content = f"【{assignment.title}】- {cls}班\n\n已交名单({len(cls_subs)}人):\n" + "\n".join(cls_submitted_lines)
                    cls_list_content += f"\n\n未交名单({len(cls_not_sub)}人):\n" + "\n".join(cls_not_sub)
                    
                    zf.writestr(f"{folder}/名单汇总_{folder}.txt", cls_list_content.encode('utf-8'))
                    
                    for sub in cls_subs:
                        filepath = os.path.join(app.config['UPLOAD_FOLDER'], sub.file_name)
                        if os.path.exists(filepath):
                            name = sub.download_name(assignment, students_by_id[sub.student_id])
                            zf.write(filepath, f"{folder}/{name}")

        safe_class = assignment.class_name.replace('/', '_').replace('\\', '_')
        safe_title = assignment.title.replace('/', '_').replace('\\', '_')
        download_name = f"{safe_class}_{safe_title}_打包.zip"
        
        @after_this_request
        def remove_file(response):
            try:
                os.remove(temp_zip_path)
            except Exception:
                pass
            return response

        return send_file(temp_zip_path, as_attachment=True, download_name=download_name)

    except Exception as e:
        if os.path.exists(temp_zip_path):
            os.remove(temp_zip_path)
        flash(f'打包下载失败: {str(e)}', 'error')
        return redirect(request.referrer or url_for('index'))
# ==========================================

with app.app_context():
    db.create_all()
    
    db_path = os.path.join(DATA_DIR, 'database.db')
    if os.path.exists(db_path):
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        
        cursor.execute("PRAGMA table_info(user)")
        user_columns = [col[1] for col in cursor.fetchall()]
        if 'class_name' not in user_columns:
            cursor.execute("ALTER TABLE user ADD COLUMN class_name VARCHAR(50) DEFAULT '默认班级'")
        if 'major' not in user_columns:
            cursor.execute("ALTER TABLE user ADD COLUMN major VARCHAR(100)")
        if 'email' not in user_columns:
            cursor.execute("ALTER TABLE user ADD COLUMN email VARCHAR(100)")
        if 'known_fingerprints' not in user_columns:
            cursor.execute("ALTER TABLE user ADD COLUMN known_fingerprints VARCHAR(255)")
        conn.commit()
            
        cursor.execute("PRAGMA table_info(assignment)")
        assign_columns = [col[1] for col in cursor.fetchall()]
        if 'class_name' not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN class_name VARCHAR(50) DEFAULT '全部班级'")
        if 'is_forced_closed' not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN is_forced_closed BOOLEAN DEFAULT 0")
        if 'is_archived' not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN is_archived BOOLEAN DEFAULT 0")
        if 'publish_time' not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN publish_time DATETIME")
            cursor.execute("UPDATE assignment SET publish_time = CURRENT_TIMESTAMP WHERE publish_time IS NULL")
        if 'upload_limit_mb' not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN upload_limit_mb INTEGER NOT NULL DEFAULT 20")
        if 'use_major_filename' not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN use_major_filename BOOLEAN DEFAULT 0")
        if 'check_keyword' not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN check_keyword VARCHAR(50)")
        if 'materials' not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN materials TEXT")
        if 'reminder_sent' not in assign_columns:
            cursor.execute("ALTER TABLE assignment ADD COLUMN reminder_sent BOOLEAN DEFAULT 0")
        conn.commit()

        cursor.execute("PRAGMA table_info(submission)")
        sub_columns = [col[1] for col in cursor.fetchall()]
        if 'is_cleared' not in sub_columns:
            cursor.execute("ALTER TABLE submission ADD COLUMN is_cleared BOOLEAN DEFAULT 0")
        conn.commit()

        cursor.execute("PRAGMA table_info(system_config)")
        sys_columns = [col[1] for col in cursor.fetchall()]
        if sys_columns: 
            if 'start_time' not in sys_columns:
                cursor.execute("ALTER TABLE system_config ADD COLUMN start_time DATETIME")
            if 'end_time' not in sys_columns:
                cursor.execute("ALTER TABLE system_config ADD COLUMN end_time DATETIME")
        conn.commit()
            
        conn.close()

    if not User.query.filter_by(username='admin').first():
        db.session.add(User(username='admin', password_hash=generate_password_hash('admin123'), role='admin', name='超级管理员', class_name='系统'))
        db.session.commit()
    
    if not SystemConfig.query.first():
        db.session.add(SystemConfig())
        db.session.commit()

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 8080))
    app.run(host='0.0.0.0', port=port, debug=False)