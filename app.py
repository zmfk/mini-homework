import hmac
import os
import re
import secrets
import smtplib
import tempfile
import threading
import time
import zipfile
from collections import defaultdict
from datetime import datetime, timedelta
from email.header import Header
from email.mime.text import MIMEText
from functools import wraps

import click
import openpyxl
import requests
from flask import (
    Flask,
    Request,
    current_app,
    flash,
    g,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    send_from_directory,
    session,
    url_for,
)
from flask_login import (
    LoginManager,
    current_user,
    login_required,
    login_user,
    logout_user,
)
from flask_wtf.csrf import CSRFError, CSRFProtect
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from sqlalchemy.dialects.sqlite import insert
from werkzeug.security import check_password_hash, generate_password_hash

from database import initialize, secret_key
from files import (
    build_archive,
    inspect_word,
    remove_unused,
    save_materials,
    save_submission,
)
from models import (
    ActionLog,
    Assignment,
    ResetChallenge,
    Submission,
    SystemConfig,
    User,
    db,
    filename_part,
    get_bj_time,
)
from reminders import check_and_send_reminders, poll_reminders

app = Flask(__name__)

SUBMISSION_EXTENSIONS = ('.pdf', '.doc', '.docx', '.zip', '.rar')
SUBMISSION_FORMATS = '/'.join(ext[1:].upper() for ext in SUBMISSION_EXTENSIONS)

app.config['SESSION_COOKIE_HTTPONLY'] = True
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
DATA_DIR = os.path.abspath(os.getenv('HOMEWORK_DATA_DIR') or os.path.join(BASE_DIR, 'data'))
os.makedirs(DATA_DIR, exist_ok=True)
app.config['SECRET_KEY'] = secret_key(DATA_DIR)
app.config['WTF_CSRF_TIME_LIMIT'] = None
CSRFProtect(app)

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

db.init_app(app)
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
    return error_response(message, 413)


def error_response(message, status):
    if request.is_json or request.path.startswith('/api/') or request.accept_mimetypes.best_match(['text/html', 'application/json']) == 'application/json':
        return jsonify(success=False, message=message), status
    return render_template('error.html', message=message), status


@app.errorhandler(CSRFError)
def invalid_csrf(error):
    return error_response('页面验证失败，请刷新页面后重试。', 400)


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
    db.session.rollback()
    return error_response(f"服务器在{stage}时出错，请联系管理员。错误编号 {error_id}", 500)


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

@login_manager.user_loader
def load_user(user_id):
    return db.session.get(User, int(user_id))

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
        db.session.rollback()
        print("记录日志失败", e)
# ==========================================

def system_config():
    if 'sys_config' not in g:
        g.sys_config = SystemConfig.query.first()
    return g.sys_config


@app.context_processor
def inject_sys_config():
    return dict(sys_config=g.get('sys_config'))


@app.cli.command("send-reminders")
def send_reminders():
    """Check upcoming deadlines once, outside the web worker."""
    if not os.getenv("GMAIL_USER") or not os.getenv("GMAIL_PASS"):
        raise click.ClickException("请给任务进程配置 GMAIL_USER 和 GMAIL_PASS。")
    if not check_and_send_reminders(app):
        raise click.ClickException("部分提醒未完成，请检查邮件服务并稍后重试。")
    click.echo("提醒检查完成。")


_last_reminder_check = 0

@app.before_request
def lazy_check_reminders():
    global _last_reminder_check
    if request.endpoint == 'static' or not (os.getenv('GMAIL_USER') and os.getenv('GMAIL_PASS')):
        return
    if os.getenv('HOMEWORK_REMINDER_THREAD') != '1':
        # UptimeRobot can follow the homepage redirect to /login. The same
        # database slot throttles both requests, regardless of the worker.
        if request.method not in ('HEAD', 'GET') or request.endpoint not in ('index', 'login'):
            return
        if request.endpoint == 'login' and request.method == 'GET' and 'uptimerobot' not in request.user_agent.string.lower():
            return
        if os.getenv('HOMEWORK_REMINDER_POLL', '1') == '1':
            try:
                poll_reminders(app)
            except Exception:
                app.logger.exception('截止提醒检查失败，稍后重试')
        return
    if app.testing:
        return
        
    current_time = time.time()
    if current_time - _last_reminder_check < 900:
        return
        
    _last_reminder_check = current_time
    
    config = system_config()
    if config and config.is_maintenance:
        return
        
    threading.Thread(target=check_and_send_reminders, args=(app,), daemon=True).start()
# ==========================================

@app.before_request
def check_maintenance():
    # 静态资源直接放行，不消耗性能
    if request.endpoint == 'static':
        return

    try:
        config = system_config()
        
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
        db.session.rollback()
        raise

@app.route('/maintenance')
def maintenance_page():
    config = system_config()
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
            session.clear()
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
            config = system_config()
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
    for key in ('reset_id', 'reset_time', 'reset_code'):
        session.pop(key, None)
    return render_template('login.html', contact_email=contact_email)

@app.route('/api/send_email_code', methods=['POST'])
def api_send_email_code():
    data = request.get_json(silent=True)
    if not isinstance(data, dict) or not all(isinstance(data.get(k), str) and data[k].strip() for k in ('student_id', 'student_name')):
        return jsonify(success=False, message='请提供学号和姓名'), 400
    student_id = data['student_id'].strip()
    student_name = data['student_name'].strip()
    req_fp = data.get('fingerprint', 'unknown')

    user = User.query.filter_by(username=student_id).first()
    
    if not user or user.name != student_name:
        return jsonify({"success": False, "message": "学号或姓名错误，请检查输入"})
        
    if user.email_status != 'present':
        return jsonify({"success": False, "message": "⚠️ 您未绑定邮箱，无法自助重置密码。请直接联系管理员核实身份后进行人工重置。"})
    mail_user = os.environ.get('GMAIL_USER')
    mail_pass = os.environ.get('GMAIL_PASS')
    if not mail_user or not mail_pass:
        return jsonify(success=False, message='管理员未配置发信邮箱，无法发送验证码。')
    code = str(secrets.randbelow(900000) + 100000)
    token = secrets.token_hex(32)
    issued = int(time.time())
    values = dict(token=token, issued=issued, attempts=0, digest=reset_digest(token, code))
    claim = insert(ResetChallenge).values(user_id=user.id, **values).on_conflict_do_update(
        index_elements=['user_id'], set_=values, where=ResetChallenge.issued <= issued - 60)
    result = db.session.execute(claim)
    db.session.commit()
    if not result.rowcount:
        return jsonify(success=False, message='请等待60秒后再发送'), 429

    is_known = False
    if req_fp != 'unknown' and user.known_fingerprints and req_fp in user.known_fingerprints.split(','):
        is_known = True
        
    warning_text = ""
    if not is_known and user.known_fingerprints:
        warning_text = "\n\n⚠️【安全警告】系统检测到此次请求来自一台您从未使用过的新设备！如果这不是您本人的操作，请忽略此邮件，并立即联系管理员！"

    try:
        message = MIMEText(f"您好，{user.name}：\n\n您正在申请重置作业系统的密码。您的验证码是：{code}\n\n验证码5分钟内有效。如非本人操作，请忽略本邮件。{warning_text}", 'plain', 'utf-8')
        message['From'] = Header(f"作业提交系统 <{mail_user}>")
        message['To'] = Header(user.email)
        message['Subject'] = Header("【作业系统】密码重置验证码")

        smtpObj = smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=10)
        smtpObj.login(mail_user, mail_pass)
        smtpObj.sendmail(mail_user, [user.email], message.as_string())
        smtpObj.quit()
        session['reset_token'] = token
        return jsonify({"success": True, "message": f"验证码已发送至您的邮箱：{user.email[:3]}***{user.email[-4:]}\n\n(如果没收到，请留意垃圾箱)"})
    except smtplib.SMTPAuthenticationError:
        return jsonify({"success": False, "message": "邮箱认证失败，请检查管理员配置的应用专用密码是否正确。"})
    except Exception:
        return jsonify(success=False, message='邮件发送失败，请稍后再试。')

@app.route('/api/verify_email_code', methods=['POST'])
def api_verify_email_code():
    data = request.get_json(silent=True)
    if not isinstance(data, dict) or not isinstance(data.get('code'), str) or not isinstance(data.get('new_password'), str):
        return jsonify(success=False, message='请提供验证码和新密码'), 400
    password = data['new_password'].strip()
    if not 6 <= len(password) <= 128:
        return jsonify(success=False, message='新密码长度必须为6到128位'), 400
    token = session.get('reset_token')
    usable = ResetChallenge.query.filter(ResetChallenge.token == token,
        ResetChallenge.issued > int(time.time()) - 300, ResetChallenge.attempts < 5)
    if not token or not usable.update({ResetChallenge.attempts: ResetChallenge.attempts + 1}, synchronize_session=False):
        return jsonify(success=False, message='验证码已失效，请重新获取'), 400
    challenge = ResetChallenge.query.filter_by(token=token).one()
    if not hmac.compare_digest(challenge.digest, reset_digest(token, data['code'].strip())):
        db.session.commit()
        return jsonify(success=False, message='验证码错误'), 400
    user = db.get_or_404(User, challenge.user_id)
    user.password_hash = generate_password_hash(password)
    db.session.delete(challenge)
    db.session.commit()
    session.pop('reset_token', None)
    log_action(user.username, "通过邮箱重置了密码", request)
    return jsonify(success=True, message='密码已重置，请使用新密码登录。')


def reset_digest(token, code):
    return hmac.digest(app.secret_key.encode(), (token + ':' + code).encode(), 'sha256').hex()
@app.post('/logout')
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

        ResetChallenge.query.filter_by(user_id=current_user.id).delete()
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

def roles_required(*roles):
    def decorate(view):
        @wraps(view)
        @login_required
        def checked(*args, **kwargs):
            if current_user.role not in roles:
                return "无权限访问", 403
            return view(*args, **kwargs)
        return checked
    return decorate


admin_required = roles_required('admin')
assignment_manager_required = roles_required('admin', 'teacher')


@app.route('/admin/toggle_maintenance', methods=['POST'])
@admin_required
def toggle_maintenance():
    config = system_config()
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
@assignment_manager_required
def upload_materials(assignment_id):
    db.session.execute(db.text('BEGIN IMMEDIATE'))
    a = db.session.get(Assignment, assignment_id)
    if not a: return "作业不存在", 404
    
    material_files = request.files.getlist('material_files')
    save_materials(a, material_files)
    
    flash('材料补传成功！', 'success')
    return redirect(url_for(current_user.role))

@app.post('/admin/delete_material/<int:assignment_id>/<path:filename>')
@assignment_manager_required
def delete_material(assignment_id, filename):
    db.session.execute(db.text('BEGIN IMMEDIATE'))
    a = db.session.get(Assignment, assignment_id)
    if a and a.materials:
        mats = a.material_names
        if filename in mats:
            mats.remove(filename)
            a.set_materials(mats)
            db.session.commit()
            
            remove_unused(filename)
                
            flash('材料已成功删除', 'success')
    return redirect(url_for(current_user.role))

def create_assignment():
    valid_classes = {c for c, in db.session.query(User.class_name).filter(
        User.role.in_(['student', 'admin']), User.username != 'admin').distinct()}
    upload_limit = read_upload_limit()
    if upload_limit is None:
        return redirect(url_for(request.endpoint))
    title = request.form.get('title')
    deadline_str = request.form.get('deadline')
    target_class = request.form.get('target_class', '').strip()
    check_keyword = request.form.get('check_keyword', '').strip()

    if not target_class:
        flash('发布失败：目标班级不能为空！如果要发给所有人，请填“全部班级”。', 'error')
        return redirect(url_for(request.endpoint))

    if title and deadline_str:
        try:
            deadline = datetime.strptime(deadline_str, '%Y-%m-%dT%H:%M')
        except ValueError:
            flash('截止时间格式错误。', 'error')
            return redirect(url_for(request.endpoint))

        if deadline < get_bj_time():
            flash('🚨 发布失败：截止时间不能早于当前时间，请重新选择！', 'error')
            return redirect(url_for(request.endpoint))

        if target_class != '全部班级' and target_class not in valid_classes:
            flash(f'⚠️ 发布失败：系统里不存在名为 [{target_class}] 的班级，请检查是否打错字！', 'error')
            return redirect(url_for(request.endpoint))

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

        db.session.flush()
        save_materials(new_assignment, request.files.getlist('material_files'))
        flash('作业创建成功！', 'success')
    return redirect(url_for(request.endpoint))


@app.route('/admin', methods=['GET', 'POST'])
@admin_required
def admin():
    if request.method == 'POST' and 'create_assignment' in request.form:
        return create_assignment()
            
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
                    if old_email != (existing_user.email or ''):
                        ResetChallenge.query.filter_by(user_id=existing_user.id).delete()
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
        user = db.session.get(User, request.form.get('user_id'))
        action = request.form.get('action')
        if user and user.role != 'admin' and user.username != 'admin':
            ResetChallenge.query.filter_by(user_id=user.id).delete()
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
    
    grouped = defaultdict(list)
    for submission in Submission.query.all():
        grouped[submission.assignment_id].append(submission)
    for a in assignments:
        subs = grouped[a.id]
        submitted_ids = {s.student_id for s in subs}
        
        for sub in subs:
            sub.class_name = student_class_map.get(sub.student_id, '默认班级')
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], sub.file_name)
            sub.file_exists = not sub.is_cleared and os.path.exists(filepath)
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
    current_total_subs = sum(map(len, grouped.values()))
    sys_config = system_config()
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
@assignment_manager_required
def export_summary():
    
    users = User.query.order_by(User.class_name.asc(), User.username.asc()).all()
    assignments = Assignment.query.order_by(Assignment.id.asc()).all()
    all_classes = sorted(list(set([u.class_name for u in users if u.role in ['student', 'admin'] and u.username != 'admin' and u.class_name])))
    
    now_bj = get_bj_time()

    submitted = {(s.assignment_id, s.student_id): s for s in Submission.query.all()}
    archive = tempfile.TemporaryFile()
    try:
        write_summary(archive, users, assignments, all_classes, submitted, now_bj)
        archive.seek(0)
        return send_file(archive, mimetype='application/zip', as_attachment=True,
                         download_name=f"分班作业总表_{now_bj:%Y%m%d}.zip")
    except Exception:
        archive.close()
        raise


def write_summary(archive, users, assignments, all_classes, submitted, now_bj):
    style_submitted = {'font': Font(color="000000")} 
    style_late = {'font': Font(color="000000")} 
    style_pending = {'font': Font(color="ED7D31", bold=True)} 
    style_overdue = {'fill': PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"), 'font': Font(color="9C0006", bold=True)}
    
    with zipfile.ZipFile(archive, 'w', zipfile.ZIP_DEFLATED) as zf:
        for cls in all_classes:
            students = [u for u in users if u.role in ['student', 'admin'] and u.username != 'admin' and u.class_name == cls]
            if not students: continue
            cls_assignments = [a for a in assignments if a.class_name == cls or a.class_name == '全部班级']
            
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = re.sub(r'[\[\]]', '_', filename_part(cls))[:28] + '班总表'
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
                    sub = submitted.get((a.id, stu.username))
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
                
            with zf.open(f"{filename_part(cls)}_作业总表.xlsx", "w") as excel_stream:
                wb.save(excel_stream)
            

@app.post('/admin/toggle_archive/<int:assignment_id>')
@assignment_manager_required
def toggle_archive(assignment_id):
    a = db.session.get(Assignment, assignment_id)
    if a:
        if not a.is_archived:
            now_bj = get_bj_time()
            is_closed = a.is_forced_closed or (now_bj > a.deadline and not a.is_active)
            if not is_closed:
                flash('🚨 归档失败：该作业目前仍在开放中！请先点击【强制截止】或等待截止时间结束，再进行归档整理。', 'error')
                return redirect(url_for(current_user.role))
        
        a.is_archived = not a.is_archived
        db.session.commit()
        status = "已归档" if a.is_archived else "已取消归档"
        flash(f'作业 [{a.title}] {status}', 'success')
    return redirect(url_for(current_user.role))

@app.post('/admin/delete_user/<int:user_id>')
@admin_required
def delete_user(user_id):
    user = db.session.get(User, user_id)
    if user and user.role != 'admin' and user.username != 'admin' and user.id != current_user.id:
        ResetChallenge.query.filter_by(user_id=user.id).delete()
        db.session.delete(user)
        db.session.commit()
        flash(f'用户 {user.name} 已删除', 'success')
    return redirect(url_for('admin'))

@app.post('/admin/delete_assignment/<int:id>')
@assignment_manager_required
def delete_assignment(id):
    db.session.execute(db.text("BEGIN IMMEDIATE"))
    a = db.session.get(Assignment, id)
    if a:
        subs = Submission.query.filter_by(assignment_id=id).all()
        if len(subs) > 0 and len(subs) > a.last_download_count:
            flash('🚨 危险操作被拦截：该作业还有未打包下载的文件，为防止数据丢失，禁止删除！请先打包下载。', 'error')
            return redirect(url_for(current_user.role))

        names = [s.file_name for s in subs] + a.material_names
        for sub in subs:
            db.session.delete(sub)
        db.session.delete(a)
        db.session.commit()
        for name in names:
            remove_unused(name)
        flash('作业及所有材料、提交文件已彻底删除', 'success')
    return redirect(url_for(current_user.role))

@app.post('/admin/clear_files/<int:assignment_id>')
@assignment_manager_required
def clear_files(assignment_id):
    db.session.execute(db.text("BEGIN IMMEDIATE"))
    a = db.get_or_404(Assignment, assignment_id)
    subs = Submission.query.filter_by(assignment_id=assignment_id).all()
    count = 0
    
    if len(subs) > a.last_download_count:
        flash('🚨 危险操作被拦截：该作业还有未打包下载的文件，为防止数据丢失，禁止清空！请先打包下载。', 'error')
        return redirect(url_for(current_user.role))

    names = [s.file_name for s in subs]
    for sub in subs:
        sub.is_cleared = True
    db.session.commit()
    count = sum(remove_unused(name) for name in names)
    flash(f'已清空 {count} 个物理文件，已交名单和记录已保留！', 'success')
    return redirect(url_for(current_user.role))

@app.post('/admin/mark_lost_as_cleared/<int:assignment_id>')
@assignment_manager_required
def mark_lost_as_cleared(assignment_id):
    subs = Submission.query.filter_by(assignment_id=assignment_id).all()
    fixed_count = 0
    for sub in subs:
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], sub.file_name)
        if not os.path.exists(filepath) and not sub.is_cleared:
            sub.is_cleared = True
            fixed_count += 1
    db.session.commit()
    flash(f'已将 {fixed_count} 个丢失的文件记录标记为“管理员已清理”，名单已保留。', 'success')
    return redirect(url_for(current_user.role))

@app.post('/admin/toggle_assignment/<int:id>')
@assignment_manager_required
def toggle_assignment(id):
    a = db.session.get(Assignment, id)
    if a:
        if a.is_active:
            a.is_active = False
        else:
            a.is_active = True
            a.is_forced_closed = False 
        db.session.commit()
        flash(f'作业 [{a.title}] 状态已切换', 'success')
    return redirect(url_for(current_user.role))

@app.post('/admin/force_close/<int:assignment_id>')
@assignment_manager_required
def force_close(assignment_id):
    a = db.session.get(Assignment, assignment_id)
    if a:
        a.is_active = False
        a.is_forced_closed = True
        db.session.commit()
        flash(f'作业 [{a.title}] 已强制截止', 'success')
    return redirect(url_for(current_user.role))

@app.post('/admin/cancel_force_close/<int:assignment_id>')
@assignment_manager_required
def cancel_force_close(assignment_id):
    a = db.session.get(Assignment, assignment_id)
    if a:
        a.is_forced_closed = False
        db.session.commit()
        flash(f'作业 [{a.title}] 已解除强制截止', 'success')
    return redirect(url_for(current_user.role))

@app.route('/admin/update_deadline/<int:assignment_id>', methods=['POST'])
@assignment_manager_required
def update_deadline(assignment_id):
    a = db.session.get(Assignment, assignment_id)
    new_time_str = request.form.get('new_deadline')
    if a and new_time_str:
        try:
            new_time = datetime.strptime(new_time_str, '%Y-%m-%dT%H:%M')
            
            if new_time < get_bj_time():
                flash('🚨 修改失败：截止时间不能早于当前时间！', 'error')
                return redirect(url_for(current_user.role))

            a.deadline = new_time
            a.is_forced_closed = False 
            a.reminder_sent = False 
            db.session.commit()
            flash(f'作业 [{a.title}] 截止时间已更新', 'success')
        except Exception:
            flash('时间格式错误，更新失败', 'error')
    return redirect(url_for(current_user.role))

@app.route('/admin/update_class/<int:assignment_id>', methods=['POST'])
@assignment_manager_required
def update_class(assignment_id):
    a = db.session.get(Assignment, assignment_id)
    new_class = request.form.get('new_class', '').strip()
    if a:
        if not new_class:
            new_class = '全部班级'
        a.class_name = new_class
        db.session.commit()
        flash(f'作业 [{a.title}] 目标班级已修改为: {new_class}', 'success')
    return redirect(url_for(current_user.role))

@app.post('/admin/update_upload_limit/<int:assignment_id>')
@assignment_manager_required
def update_upload_limit(assignment_id):
    assignment = db.get_or_404(Assignment, assignment_id)
    limit = read_upload_limit()
    if limit is not None:
        assignment.upload_limit_mb = limit
        db.session.commit()
        flash(f'《{assignment.title}》上传上限已修改为 {limit} MB。', 'success')
    return redirect(url_for(current_user.role))


@app.route('/admin/update_naming/<int:assignment_id>', methods=['POST'])
@assignment_manager_required
def update_naming(assignment_id):
    assignment = db.get_or_404(Assignment, assignment_id)
    assignment.use_major_filename = request.form.get('use_major_filename') == '1'
    db.session.commit()
    flash(f'《{assignment.title}》下载文件名已更新，已交作业也会使用新格式。', 'success')
    return redirect(url_for(current_user.role))

@app.route('/admin/update_keyword/<int:assignment_id>', methods=['POST'])
@assignment_manager_required
def update_keyword(assignment_id):
    a = db.session.get(Assignment, assignment_id)
    new_keyword = request.form.get('new_keyword', '').strip()
    if a:
        a.check_keyword = new_keyword[:50] if new_keyword else None
        db.session.commit()
        if a.check_keyword:
            flash(f'作业 [{a.title}] 的必含词已更新为: {a.check_keyword}', 'success')
        else:
            flash(f'作业 [{a.title}] 的必含词已清除（不再校验）', 'success')
    return redirect(url_for(current_user.role))

@app.post('/admin/delete_submission/<int:submission_id>')
@assignment_manager_required
def delete_submission(submission_id):
    sub = db.session.get(Submission, submission_id)
    if sub:
        remove_submission(sub)
        flash(f'已删除 {sub.student_name} 的提交记录。', 'success')
    return redirect(url_for(current_user.role))

@app.route('/teacher', methods=['GET', 'POST'])
@login_required
def teacher():
    if current_user.role != 'teacher': return "无权限访问", 403
    
    if request.method == 'POST' and 'create_assignment' in request.form:
        return create_assignment()

    assignments = Assignment.query.order_by(Assignment.id.desc()).all()
    submissions = Submission.query.all()
    grouped = defaultdict(list)
    for submission in submissions:
        grouped[submission.assignment_id].append(submission)
    
    all_students = User.query.filter(User.role.in_(['student', 'admin']), User.username != 'admin').all()
    student_class_map = {u.username: u.class_name for u in all_students}
    all_classes = sorted(list(set([u.class_name for u in all_students if u.class_name])))
    
    now_bj = get_bj_time()
    report = {}
    for a in assignments:
        sub_list = grouped[a.id]
        submitted_ids = {s.student_id for s in sub_list}
        
        for sub in sub_list:
            sub.class_name = student_class_map.get(sub.student_id, '默认班级')
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], sub.file_name)
            sub.file_exists = not sub.is_cleared and os.path.exists(filepath)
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
        
    current_total_subs = len(submissions)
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
        assignment = db.session.get(Assignment, assignment_id)
        force_submit = request.form.get('force_submit')
        
        if not assignment or (assignment.class_name != '全部班级' and assignment.class_name != current_user.class_name):
            return jsonify({"success": False, "message": "越权操作：该作业不属于你的班级！"}), 403
            
        if not assignment.accepts(current_user):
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
                matched, has_macro = inspect_word(file.stream, assignment.check_keyword if not force_submit else None)
                
                if has_macro:
                    return jsonify({"success": False, "message": "安全拦截：检测到文件包含恶意宏，已被拒绝提交！"}), 400
                
                if assignment.check_keyword and not force_submit:
                    if not matched:
                        return jsonify({
                            "success": False, 
                            "warning": True, 
                            "message": f"系统检测到您的 Word 文件中似乎没有包含【{assignment.check_keyword}】。\n\n可能传错了文件。\n\n如果确认无误，请点击“确定”继续提交。"
                        }), 400

            g.upload_stage = '保存提交'
            save_submission(assignment, current_user._get_current_object(), file, ext)
            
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
        s.file_exists = not s.is_cleared and os.path.exists(filepath)
        
    now_bj = get_bj_time()

    pending_assignments = []
    overdue_assignments = []
    submitted_assignments = []
    lost_files = [] 

    for a in assignments:
        sub = my_subs.get(a.id)
        is_expired = not a.accepts(current_user, now_bj)
        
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

@app.post('/student/delete/<int:assignment_id>')
@login_required
def student_delete(assignment_id):
    if current_user.role not in ['student', 'admin']: return "无权限访问", 403
    db.session.execute(db.text("BEGIN IMMEDIATE"))
    sub = Submission.query.filter_by(assignment_id=assignment_id, student_id=current_user.username).first()
    if sub:
        assignment = db.get_or_404(Assignment, assignment_id)
        if sub.is_cleared or not assignment.accepts(current_user):
            return "作业已关闭、已清理或不属于你的班级", 403
        title = assignment.title
        remove_submission(sub)
        log_action(current_user.username, f"撤回了《{title}》 (ID:{assignment_id})", request)
        
        flash('提交已撤回，你可以重新上传了。', 'success')
    return redirect(url_for('student'))

@app.route('/download/<filename>')
@login_required
def download_file(filename):
    staff = current_user.role in ('admin', 'teacher')
    mat = re.match(r'^mat_([0-9]{1,18})_', filename)
    if mat:
        assignment = db.get_or_404(Assignment, int(mat[1]))
        if filename not in assignment.material_names or (not staff and assignment.class_name not in ('全部班级', current_user.class_name)):
            return '无权限访问', 403
        name = filename.split('_', 2)[2]
    else:
        matches = Submission.query.filter_by(file_name=filename, is_cleared=False).limit(2).all()
        if len(matches) != 1:
            return '文件不存在或旧记录重名，请联系管理员核实', 404
        sub = matches[0]
        if not staff and sub.student_id != current_user.username:
            return '无权限访问', 403
        assignment = db.get_or_404(Assignment, sub.assignment_id)
        student = User.query.filter_by(username=sub.student_id).first()
        name = sub.download_name(assignment, student)
    return send_from_directory(app.config['UPLOAD_FOLDER'], filename, as_attachment=True, download_name=name)


def remove_submission(sub):
    name = sub.file_name
    db.session.delete(sub)
    db.session.commit()
    remove_unused(name)


@app.post('/download_zip/<int:assignment_id>')
@assignment_manager_required
def download_zip(assignment_id):
    assignment = db.get_or_404(Assignment, assignment_id)
    subs = Submission.query.filter_by(assignment_id=assignment_id).all()
    
    if not subs:
        flash('该作业暂无学生提交，无法打包。', 'error')
        return redirect(url_for('index'))

    archive = tempfile.TemporaryFile()
    try:
        snapshot = {(s.id, s.file_name, s.is_cleared) for s in subs}
        complete = build_archive(archive, assignment, subs)
        archive.seek(0)
        name = f"{filename_part(assignment.class_name)}_{filename_part(assignment.title)}_打包.zip"
        response = send_file(archive, mimetype='application/zip', as_attachment=True, download_name=name)
        db.session.execute(db.text("BEGIN IMMEDIATE"))
        latest = set(db.session.query(Submission.id, Submission.file_name, Submission.is_cleared)
                     .filter_by(assignment_id=assignment_id))
        if latest == snapshot:
            assignment.last_download_count = len(subs) if complete else 0
        db.session.commit()
        return response
    except Exception:
        archive.close()
        db.session.rollback()
        app.logger.exception('打包失败')
        flash('打包失败，请稍后重试。', 'error')
        return redirect(url_for(current_user.role))

with app.app_context():
    initialize(DATA_DIR)
if __name__ == '__main__':
    port = int(os.environ.get('PORT', 8080))
    app.run(host='0.0.0.0', port=port, debug=False)
