import os
import smtplib
import time
from contextlib import ExitStack, closing
from datetime import timedelta
from email.header import Header
from email.mime.text import MIMEText

from sqlalchemy.dialects.sqlite import insert

from models import (
    Assignment,
    ReminderDelivery,
    ReminderPoll,
    Submission,
    SystemConfig,
    User,
    db,
    get_bj_time,
)

POLL_SECONDS = 900
BATCH_SIZE = 10
BATCH_SECONDS = 8


def poll_reminders(app):
    """Claim one bounded batch. Never hold a database write lock during SMTP."""
    with app.app_context():
        now = int(time.time())
        slot = db.session.get(ReminderPoll, 1)
        if slot and slot.next_check > now:
            return
        lease = now + 180
        claim = (
            insert(ReminderPoll)
            .values(id=1, next_check=lease)
            .on_conflict_do_update(
                index_elements=["id"], set_={"next_check": lease}, where=ReminderPoll.next_check <= now
            )
        )
        acquired = db.session.execute(claim).rowcount
        db.session.commit()
        if not acquired:
            return
        result = check_and_send_reminders(app, bounded=True)
        # Continue unfinished batches on the next probe, without processing
        # a redirect or simultaneous probes as separate batches.
        delay = 60 if result is None else POLL_SECONDS
        ReminderPoll.query.filter_by(id=1, next_check=lease).update(
            {"next_check": now + delay}, synchronize_session=False
        )
        db.session.commit()


def send_aggregated_reminder_email(to_email, student_name, assignments, connect):
    mail_user = os.environ.get("GMAIL_USER")
    if not mail_user or not os.getenv("GMAIL_PASS"):
        print("未配置发信邮箱环境变量，跳过发送")
        return

    try:
        task_list_str = ""
        for i, a in enumerate(assignments, 1):
            task_list_str += f"{i}. 《{a.title}》，截止时间：{a.deadline.strftime('%Y-%m-%d %H:%M')}\n"

        subject = f"【作业提醒】您有 {len(assignments)} 项作业即将截止"
        body = f"您好，{student_name}：\n\n系统提醒您，以下作业即将截止，您目前尚未提交：\n\n{task_list_str}\n请您抓紧时间登录系统完成提交。\n\n祝您学习顺利！"

        message = MIMEText(body, "plain", "utf-8")
        message["From"] = Header(f"作业提交系统 <{mail_user}>")
        message["To"] = Header(to_email)
        message["Subject"] = Header(subject)

        connect().sendmail(mail_user, [to_email], message.as_string())
        return True
    except Exception as e:
        print(f"[{get_bj_time()}] 发送提醒邮件给 {to_email} 失败: {e}")


def check_and_send_reminders(app, *, bounded=False):
    """Return success, failure, or None if the next probe must continue this batch."""
    with app.app_context(), ExitStack() as stack:
        smtp = None
        batch_start = int(time.time())
        stop_at = time.monotonic() + BATCH_SECONDS
        attempts = 0

        def connect():
            nonlocal smtp
            if smtp is None:
                server = stack.enter_context(
                    closing(smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=4 if bounded else 10))
                )
                server.login(os.environ["GMAIL_USER"], os.environ["GMAIL_PASS"])
                smtp = server
            return smtp

        now = get_bj_time()
        config = SystemConfig.query.first()
        if config and config.is_maintenance and (not config.end_time or now <= config.end_time):
            app.logger.info("维护中，跳过本轮提醒")
            return True
        tasks = Assignment.query.filter(
            Assignment.deadline <= now + timedelta(hours=6),
            Assignment.deadline > now,
            Assignment.reminder_sent.is_(False),
            Assignment.is_forced_closed.is_(False),
            Assignment.is_active.is_(False),
            Assignment.is_archived.is_(False),
        ).all()
        if not tasks:
            return True
        deadlines = {a.id: a.deadline for a in tasks}
        for task in tasks:
            db.session.expunge(task)
        submitted = set(
            db.session.query(Submission.assignment_id, Submission.student_id)
            .filter(Submission.assignment_id.in_(deadlines.keys()))
            .all()
        )
        # Skip delivered rows before trying to claim them again on each probe.
        deliveries = {
            (d.assignment_id, d.username): (d.sent, d.claimed_until)
            for d in ReminderDelivery.query.filter(ReminderDelivery.assignment_id.in_(deadlines.keys()))
            if deadlines[d.assignment_id] == d.deadline
        }
        failed = set()
        students = (
            db.session.query(User.username, User.email, User.name, User.class_name)
            .filter(User.role.in_(["student", "admin"]), User.username != "admin", User.email != "")
            .all()
        )
        # Prioritize students who have not had a delivery attempt over retries.
        attempted = {username for (_, username), (sent, _) in deliveries.items() if not sent}
        students.sort(key=lambda student: student.username in attempted)
        for student in students:
            pending = []
            lease = int(time.time()) + 180
            for task in tasks:
                aid, deadline = task.id, task.deadline
                if task.class_name not in ("全部班级", student.class_name):
                    continue
                if (aid, student.username) in submitted:
                    continue
                sent, until = deliveries.get((aid, student.username), (False, 0))
                if sent:
                    continue
                if until > int(time.time()):
                    failed.add(aid)
                    continue
                if bounded and not pending and (attempts >= BATCH_SIZE or time.monotonic() >= stop_at):
                    return None
                key = (aid, deadline, student.username)
                # Claim each delivery independently. Expired leases survive worker crashes.
                claim = (
                    insert(ReminderDelivery)
                    .values(
                        assignment_id=aid, deadline=deadline, username=student.username, claimed_until=lease
                    )
                    .on_conflict_do_update(
                        set_={"claimed_until": lease},
                        where=(
                            ReminderDelivery.sent.is_(False)
                            & (ReminderDelivery.claimed_until <= int(time.time()))
                        ),
                    )
                )
                if db.session.execute(claim).rowcount:
                    pending.append(task)
                elif not db.session.get(ReminderDelivery, key).sent:
                    failed.add(aid)
            db.session.commit()
            if not pending:
                continue
            attempts += 1
            ok = bool(send_aggregated_reminder_email(student.email, student.name, pending, connect))
            if not ok:
                stack.close()
                smtp = None
            retry_at = batch_start + POLL_SECONDS if bounded and not ok else 0
            for a in pending:
                if not ok:
                    failed.add(a.id)
                ReminderDelivery.query.filter_by(
                    assignment_id=a.id,
                    deadline=deadlines[a.id],
                    username=student.username,
                    claimed_until=lease,
                ).update(dict(sent=ok, claimed_until=retry_at))
            db.session.commit()
        for aid, deadline in deadlines.items():
            if aid not in failed:
                Assignment.query.filter_by(id=aid, deadline=deadline).update(dict(reminder_sent=True))
        db.session.commit()
        return not failed
