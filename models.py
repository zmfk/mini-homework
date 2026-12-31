import json
import os
import re
from datetime import datetime, timedelta

from flask_login import UserMixin
from flask_sqlalchemy import SQLAlchemy

db = SQLAlchemy()


def get_bj_time():
    return datetime.utcnow() + timedelta(hours=8)


class User(UserMixin, db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(50), unique=True, nullable=False)
    password_hash = db.Column(db.String(128), nullable=False)
    role = db.Column(db.String(20), nullable=False)
    name = db.Column(db.String(50), nullable=False)
    class_name = db.Column(db.String(50), default="默认班级")
    major = db.Column(db.String(100), nullable=True)
    email = db.Column(db.String(100), nullable=True)
    known_fingerprints = db.Column(db.String(255), nullable=True)

    @property
    def email_status(self):
        if not self.email or not self.email.strip():
            return "missing"
        if self.major and self.email.strip() == self.major.strip():
            return "major"
        if not re.fullmatch(r"[^@\s\\]+@[^@\s\\.]+(?:\.[^@\s\\.]+)+", self.email):
            return "invalid"
        return "present"


class Assignment(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(100), nullable=False)
    publish_time = db.Column(db.DateTime, default=get_bj_time)
    deadline = db.Column(db.DateTime, nullable=False)
    is_active = db.Column(db.Boolean, default=False)
    is_forced_closed = db.Column(db.Boolean, default=False)
    is_archived = db.Column(db.Boolean, default=False)
    last_download_count = db.Column(db.Integer, default=0)
    class_name = db.Column(db.String(50), default="全部班级")
    upload_limit_mb = db.Column(db.Integer, nullable=False, default=20)
    use_major_filename = db.Column(db.Boolean, default=False)
    check_keyword = db.Column(db.String(50), nullable=True)
    materials = db.Column(db.Text, nullable=True)
    reminder_sent = db.Column(db.Boolean, default=False)

    def accepts(self, user, now=None):
        return (
            self.class_name in ("全部班级", user.class_name)
            and not self.is_archived
            and not self.is_forced_closed
            and (self.is_active or (now or get_bj_time()) <= self.deadline)
        )

    @property
    def material_names(self):
        if not self.materials:
            return []
        if self.materials.startswith("["):
            return json.loads(self.materials)
        return re.split(rf",(?=mat_{self.id}_)", self.materials)

    def set_materials(self, names):
        self.materials = json.dumps(names, ensure_ascii=False) if names else None


def filename_part(value):
    return re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", value).strip(" .") or "_"


class Submission(db.Model):
    __table_args__ = (db.Index("uq_submission_student", "assignment_id", "student_id", unique=True),)
    id = db.Column(db.Integer, primary_key=True)
    assignment_id = db.Column(db.Integer, db.ForeignKey("assignment.id"), nullable=False)
    student_id = db.Column(db.String(50), nullable=False)
    student_name = db.Column(db.String(50), nullable=False)
    file_name = db.Column(db.String(150), nullable=False)
    submit_time = db.Column(db.DateTime, server_default=db.func.now())
    is_cleared = db.Column(db.Boolean, default=False)

    def download_name(self, assignment, student):
        if not assignment or not assignment.use_major_filename:
            if assignment and re.fullmatch(r"sub_\d+_[a-f0-9]{32}\.\w+", self.file_name):
                return (
                    "_".join(map(filename_part, (self.student_id, self.student_name, assignment.title)))
                    + os.path.splitext(self.file_name)[1]
                )
            return self.file_name
        major = student.major if student else None
        class_name = student.class_name if student else None
        parts = (major or "未填专业", class_name or "未填班级", self.student_id, self.student_name)
        return "-".join(filename_part(part) for part in parts) + os.path.splitext(self.file_name)[1]


class SystemConfig(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    is_maintenance = db.Column(db.Boolean, default=False)
    message = db.Column(
        db.String(255), default="系统正在进行维护升级，暂时无法访问。预计很快恢复，请稍后再试。"
    )
    start_time = db.Column(db.DateTime, nullable=True)
    end_time = db.Column(db.DateTime, nullable=True)


class ActionLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.String(100), nullable=False)
    action = db.Column(db.String(150), nullable=False)
    ip_address = db.Column(db.String(50))
    user_agent = db.Column(db.String(255))
    time = db.Column(db.DateTime, default=get_bj_time)


class ResetChallenge(db.Model):
    user_id = db.Column(db.Integer, primary_key=True)
    token = db.Column(db.String(64), unique=True, nullable=False)
    digest = db.Column(db.String(64), nullable=False)
    issued = db.Column(db.Integer, nullable=False)
    attempts = db.Column(db.Integer, nullable=False, default=0)


class ReminderDelivery(db.Model):
    assignment_id = db.Column(db.Integer, primary_key=True)
    deadline = db.Column(db.DateTime, primary_key=True)
    username = db.Column(db.String(50), primary_key=True)
    claimed_until = db.Column(db.Integer, nullable=False)
    sent = db.Column(db.Boolean, nullable=False, default=False)


class ReminderPoll(db.Model):
    """Shared polling slot, including across WSGI reloads."""
    id = db.Column(db.Integer, primary_key=True)
    next_check = db.Column(db.Integer, nullable=False)
