import io
import os
import re
import sqlite3
import tempfile
import unittest
import zipfile
from concurrent.futures import ThreadPoolExecutor
from datetime import timedelta
from pathlib import Path
from unittest.mock import patch

from sqlalchemy import event
from werkzeug.security import check_password_hash

import reminders

workspace = tempfile.TemporaryDirectory()
with patch.dict(os.environ, HOMEWORK_DATA_DIR=workspace.name, HOMEWORK_SQLITE_JOURNAL="DELETE"):
    import app as web
    from database import ensure_journal_mode, initialize, secret_key
    from files import inspect_word
    from models import Assignment, ResetChallenge, Submission, User, db, get_bj_time

app = web.app
app.config.update(TESTING=True)
uploads = Path(app.config["UPLOAD_FOLDER"])
if uploads.parent != Path(workspace.name):
    raise RuntimeError("Tests require a fresh, isolated app instance")


def tearDownModule():
    with app.app_context():
        db.session.remove()
        db.engine.dispose()
    workspace.cleanup()


def client(uid=None):
    c = app.test_client()
    if uid:
        with c.session_transaction() as session:
            session["_user_id"] = str(uid)
    token = re.search(rb'name="csrf_token" value="([^"]+)"', c.get("/login").data)[1]
    c.environ_base["HTTP_X_CSRFTOKEN"] = token.decode()
    return c


def upload(c, aid=1, body=b"pdf"):
    response = c.post("/student", data=dict(assignment_id=str(aid), file=(io.BytesIO(body), "x.pdf")))
    response.request.input_stream.close()
    response.close()
    return response


class Homework(unittest.TestCase):
    def setUp(self):
        self.env = patch.dict(
            os.environ,
            PA_TOKEN="",
            GMAIL_USER="n@example.org",
            GMAIL_PASS="test",
            HOMEWORK_REMINDER_THREAD="0",
            HOMEWORK_REMINDER_POLL="1",
            HOMEWORK_SQLITE_JOURNAL="DELETE",
        )
        self.env.start()
        self.addCleanup(self.env.stop)
        for path in uploads.iterdir():
            path.unlink()
        with app.app_context():
            db.drop_all()
            db.create_all()
            for uid, role, cls in [
                (1, "admin", "A"),
                (2, "teacher", "A"),
                (3, "student", "A"),
                (4, "student", "B"),
            ]:
                db.session.add(
                    User(
                        id=uid,
                        name="姓名",
                        username="admin" if uid == 1 else str(uid),
                        password_hash="old",
                        role=role,
                        class_name=cls,
                        email=f"{uid}@example.org",
                    )
                )
            for aid in (1, 2):
                db.session.add(
                    Assignment(
                        id=aid,
                        title="同名",
                        deadline=get_bj_time() + timedelta(hours=2),
                        class_name="A" if aid == 1 else "全部班级",
                        upload_limit_mb=1,
                    )
                )
            db.session.commit()

    def test_roles_and_csrf(self):
        t = client(2)
        self.assertEqual(t.get("/teacher").status_code, 200)
        self.assertEqual(t.get("/admin").status_code, 403)
        for path in ["/admin", "/admin/toggle_maintenance", "/admin/delete_user/3"]:
            self.assertEqual(t.post(path, data={"batch_import": 1}).status_code, 403)
        self.assertEqual(t.post("/admin/force_close/1").status_code, 302)
        a = client(1)
        self.assertEqual(
            a.post("/admin", data=dict(change_password=1, user_id=1, action="reset")).status_code, 200
        )
        with app.app_context():
            self.assertEqual(db.session.get(User, 1).password_hash, "old")
        for rule in app.url_map.iter_rules():
            if "POST" in rule.methods and rule.endpoint not in (
                "admin",
                "teacher",
                "login",
                "student",
                "change_password",
            ):
                self.assertNotIn("GET", rule.methods)
        del a.environ_base["HTTP_X_CSRFTOKEN"]
        self.assertEqual(a.post("/admin/delete_user/3").status_code, 400)
        self.assertEqual(a.get("/admin/delete_user/3").status_code, 405)

    def test_import_and_create(self):
        a = client(1)
        r = a.post(
            "/admin",
            data=dict(
                batch_import=1, student_data="55\t刘\tA\t软件\t12345\n56,张,B,example@example.org\nbad,姓名"
            ),
        )
        self.assertEqual(r.status_code, 200)
        with app.app_context():
            u = User.query.filter_by(username="55").one()
            self.assertEqual((u.major, u.email), ("软件", "12345@qq.com"))
            self.assertEqual(User.query.filter_by(username="56").one().email, "example@example.org")
        t = client(2)
        for limit in ["0", "101", "100"]:
            r = t.post(
                "/teacher",
                data=dict(
                    create_assignment=1,
                    title="作业",
                    target_class="A",
                    deadline="2099-02-01T10:00",
                    upload_limit_mb=limit,
                ),
            )
            self.assertEqual(r.status_code, 302)
        with app.app_context():
            self.assertEqual(Assignment.query.filter_by(title="作业").one().upload_limit_mb, 100)

    def test_materials(self):
        t = client(2)
        name = "mat_1_a,b#?.pdf".replace("?", "_")
        t.post("/admin/upload_materials/1", data=dict(material_files=(io.BytesIO(b"mat"), "a,b#?.pdf")))
        url = "/download/" + name.replace("#", "%23")
        self.assertEqual(client(4).get(url).status_code, 403)
        c = client(3)
        with c.get(url) as r:
            self.assertEqual(r.data, b"mat")
        self.assertIn(b"%23", c.get("/student").data)
        self.assertEqual(t.post(url.replace("/download/", "/admin/delete_material/1/")).status_code, 302)
        self.assertFalse((uploads / name).exists())
        self.assertEqual(
            Assignment(id=1, materials="mat_1_a,b,mat_1_c").material_names, ["mat_1_a,b", "mat_1_c"]
        )

    def test_upload_names_and_rollback(self):
        c = client(3)
        self.assertEqual(upload(c, body=b"x" * (1024 * 1024 + 1)).status_code, 413)
        self.assertEqual(upload(c, body=b"x" * (1024 * 1024)).status_code, 200)
        self.assertEqual(upload(c, 2, b"other").status_code, 200)
        with app.app_context():
            one, two = Submission.query.order_by(Submission.assignment_id).all()
            self.assertNotEqual(one.file_name, two.file_name)
            self.assertEqual(one.download_name(db.session.get(Assignment, 1), None), "3_姓名_同名.pdf")
            path = uploads / one.file_name
            task = db.session.get(Assignment, 2)
            task.use_major_filename = True
            self.assertEqual(two.download_name(task, db.session.get(User, 3)), "未填专业-A-3-姓名.pdf")
        with patch.object(db.session, "commit", side_effect=RuntimeError), self.assertRaises(RuntimeError):
            upload(c)
        self.assertEqual(path.stat().st_size, 1024 * 1024)
        self.assertEqual(len(list(uploads.iterdir())), 2)
        self.assertEqual(c.get("/student").status_code, 200)
        self.assertEqual(client(4).get("/download/" + path.name).status_code, 403)

    def test_parallel_upload(self):
        clients = [client(3) for _ in range(4)]
        with ThreadPoolExecutor(4) as pool:
            self.assertEqual(list(pool.map(lambda c: upload(c).status_code, clients)), [200] * 4)
        with app.app_context():
            self.assertEqual([p.name for p in uploads.iterdir()], [Submission.query.one().file_name])

    def test_withdrawal(self):
        c = client(3)
        upload(c)
        for attr, value in [
            ("deadline", get_bj_time() - timedelta(hours=1)),
            ("is_forced_closed", True),
            ("is_archived", True),
            ("class_name", "B"),
            ("is_cleared", True),
        ]:
            with app.app_context():
                obj = Submission.query.one() if attr == "is_cleared" else db.session.get(Assignment, 1)
                old = getattr(obj, attr)
                setattr(obj, attr, value)
                db.session.commit()
            self.assertEqual(c.post("/student/delete/1").status_code, 403)
            with app.app_context():
                obj = Submission.query.one() if attr == "is_cleared" else db.session.get(Assignment, 1)
                setattr(obj, attr, old)
                db.session.commit()
        self.assertEqual(c.post("/student/delete/1").status_code, 302)
        self.assertFalse(list(uploads.iterdir()))

    def test_backup(self):
        t, c = client(2), client(3)
        for url in ("/admin/clear_files/99", "/download_zip/99"):
            self.assertEqual(t.post(url).status_code, 404)
        upload(c)
        with patch("app.build_archive", side_effect=OSError), self.assertLogs(app.logger, level="ERROR"):
            self.assertEqual(t.post("/download_zip/1").status_code, 302)
        t.post("/admin/clear_files/1")
        self.assertTrue(list(uploads.iterdir()))
        for aid in (1, 2):
            if aid == 2:
                upload(c, 2)
            with t.post(f"/download_zip/{aid}") as r:
                with zipfile.ZipFile(io.BytesIO(r.data)) as z:
                    self.assertEqual(z.read(("A/" if aid == 2 else "") + "3_姓名_同名.pdf"), b"pdf")
        with app.app_context():
            self.assertEqual(db.session.get(Assignment, 1).last_download_count, 1)
        upload(c)
        with app.app_context():
            self.assertEqual(db.session.get(Assignment, 1).last_download_count, 0)

    def test_summary_and_queries(self):
        a = client(1)
        with app.app_context():
            engine = db.engine
        sql = []

        def capture(conn, cursor, statement, *args):
            sql.append(statement.lower())

        event.listen(engine, "before_cursor_execute", capture)
        try:
            for endpoint in ["/admin", "/admin/export_summary"]:
                sql.clear()
                with a.get(endpoint) as r:
                    self.assertEqual(r.status_code, 200)
                    if "export" in endpoint:
                        self.assertEqual(len(zipfile.ZipFile(io.BytesIO(r.data)).namelist()), 2)
                self.assertLessEqual(
                    sum("from submission" in q for q in sql), 2 if endpoint == "/admin" else 1
                )
                self.assertEqual(sum("from system_config" in q for q in sql), 1)
        finally:
            event.remove(engine, "before_cursor_execute", capture)

    @patch("app.smtplib.SMTP_SSL")
    @patch("app.secrets.randbelow", return_value=123456)
    def test_reset(self, random, smtp):
        c = client()
        send = "/api/send_email_code"
        verify = "/api/verify_email_code"
        data = dict(student_id="3", student_name="姓名")
        for url in [send, verify]:
            for raw in ("null", "[]", "{", '{"student_id":3}'):
                self.assertEqual(c.post(url, data=raw, content_type="application/json").status_code, 400)
        self.assertTrue(c.post(send, json=data).json["success"])
        self.assertEqual(client().post(send, json=data).status_code, 429)
        with c.session_transaction() as session:
            self.assertNotIn("reset_code", session)
            self.assertNotIn("223456", session.values())

        def attempt(code="223456"):
            return c.post(verify, json=dict(code=code, new_password="newsecret")).json["success"]

        for _ in range(5):
            self.assertFalse(attempt("000000"))
        self.assertFalse(attempt())
        with app.app_context():
            ResetChallenge.query.one().issued -= 301
            db.session.commit()
        self.assertFalse(attempt())
        self.assertTrue(c.post(send, json=data).json["success"])
        self.assertTrue(attempt())
        self.assertFalse(attempt())
        with app.app_context():
            self.assertTrue(check_password_hash(db.session.get(User, 3).password_hash, "newsecret"))

    def test_reminders(self):
        with patch("reminders.send_aggregated_reminder_email", side_effect=[True, False, True]) as send:
            web.check_and_send_reminders(app)
            with app.app_context():
                self.assertFalse(db.session.get(Assignment, 2).reminder_sent)
            web.check_and_send_reminders(app)
            self.assertEqual(send.call_count, 3)
            with app.app_context():
                self.assertTrue(db.session.get(Assignment, 2).reminder_sent)

    def test_word(self):
        f = io.BytesIO(b"a" * 65535 + "测试".encode())
        self.assertEqual(inspect_word(f, "测试"), (True, False))
        self.assertEqual(f.tell(), 0)
        for macro in (True, False):
            doc = io.BytesIO()
            with zipfile.ZipFile(doc, "w") as z:
                z.writestr("word/document.xml", "<t>测</t><t>试</t>")
                if macro:
                    z.writestr("word/vbaProject.bin", b"x")
            self.assertEqual(inspect_word(doc, "测试"), (not macro, macro))

    def test_migration(self):
        self.assertEqual(secret_key(workspace.name), app.secret_key)
        with app.app_context():
            db.session.execute(db.text("DROP INDEX uq_submission_student"))
            for name in ("old", "new"):
                db.session.add(
                    Submission(assignment_id=1, student_id="3", student_name="姓名", file_name=name)
                )
            db.session.commit()
            initialize(workspace.name)
            self.assertEqual(Submission.query.one().file_name, "new")
            self.assertEqual(
                db.session.execute(db.text("SELECT file_name FROM submission_history")).scalar(), "old"
            )
            self.assertEqual(db.session.execute(db.text("PRAGMA journal_mode")).scalar(), "delete")
            self.assertEqual(db.session.execute(db.text("PRAGMA busy_timeout")).scalar(), 15000)

    def test_journal_transition(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "legacy.db"
            with patch.dict(os.environ, HOMEWORK_SQLITE_JOURNAL="WAL"):
                ensure_journal_mode(path)
            conn = sqlite3.connect(path)
            try:
                self.assertEqual(conn.execute("PRAGMA journal_mode").fetchone()[0], "wal")
                conn.execute("CREATE TABLE sample (name TEXT)")
                conn.execute("INSERT INTO sample VALUES ('saved')")
                conn.commit()
            finally:
                conn.close()
            with patch.dict(os.environ, clear=True):
                ensure_journal_mode(path)
                ensure_journal_mode(path)
            conn = sqlite3.connect(path)
            try:
                self.assertEqual(conn.execute("PRAGMA journal_mode").fetchone()[0], "delete")
                self.assertEqual(conn.execute("SELECT name FROM sample").fetchone()[0], "saved")
                self.assertEqual(conn.execute("PRAGMA integrity_check").fetchone()[0], "ok")
            finally:
                conn.close()

    def test_default_wsgi_no_thread(self):
        with (
            patch.dict(os.environ),
            patch.dict(app.config, TESTING=False),
            patch("app.threading.Thread") as thread,
        ):
            os.environ.pop("HOMEWORK_REMINDER_THREAD", None)
            self.assertEqual(app.test_client().get("/login").status_code, 200)
            thread.assert_not_called()

    @patch("reminders.smtplib.SMTP_SSL")
    def test_uptimerobot_redirect_and_throttle(self, smtp):
        c = app.test_client()
        ua = {"User-Agent": "Mozilla/5.0 (compatible; UptimeRobot/2.0; http://www.uptimerobot.com/)"}
        with patch("reminders.check_and_send_reminders", wraps=reminders.check_and_send_reminders) as run:
            self.assertEqual(c.head("/", headers=ua, follow_redirects=True).status_code, 200)
            self.assertEqual(c.get("/", headers=ua, follow_redirects=True).status_code, 200)
            self.assertEqual(c.head("/login", headers=ua).status_code, 200)
            run.assert_called_once()
        smtp.assert_called_once()
        smtp.return_value.login.assert_called_once()
        self.assertEqual(smtp.return_value.sendmail.call_count, 2)
        smtp.return_value.close.assert_called_once()

    def test_uptimerobot_batches(self):
        c = app.test_client()
        with (
            patch("reminders.BATCH_SIZE", 1),
            patch("reminders.time.time", return_value=5000) as clock,
            patch("reminders.send_aggregated_reminder_email", return_value=True) as send,
        ):
            c.get("/", follow_redirects=True)
            self.assertEqual(send.call_count, 1)
            clock.return_value += 30
            c.head("/")
            self.assertEqual(send.call_count, 1)
            clock.return_value += 270
            c.get("/login", headers={"User-Agent": "UptimeRobot/2.0"})
            self.assertEqual(send.call_count, 2)
            self.assertEqual(
                {call.args[0] for call in send.call_args_list}, {"3@example.org", "4@example.org"}
            )
            self.assertEqual(sorted(len(call.args[2]) for call in send.call_args_list), [1, 2])
            with app.app_context():
                self.assertTrue(all(a.reminder_sent for a in Assignment.query.all()))

    def test_uptimerobot_large_class(self):
        with app.app_context():
            for n in range(100, 200):
                db.session.add(
                    User(
                        username=str(n),
                        name="学生",
                        role="student",
                        class_name="A",
                        email=f"{n}@example.org",
                        password_hash="unused",
                    )
                )
            db.session.commit()
        c = app.test_client()
        with (
            patch("reminders.time.time", return_value=5000) as clock,
            patch("reminders.send_aggregated_reminder_email", return_value=True) as send,
        ):
            for _ in range(13):
                before = send.call_count
                c.head("/", follow_redirects=True)
                self.assertLessEqual(send.call_count - before, 10)
                clock.return_value += 300
            self.assertEqual(send.call_count, 102)
            self.assertEqual(len({call.args[0] for call in send.call_args_list}), 102)
            with app.app_context():
                self.assertTrue(all(a.reminder_sent for a in Assignment.query.all()))

    def test_uptimerobot_retry(self):
        c = app.test_client()
        with (
            patch("reminders.time.time", return_value=5000) as clock,
            patch("reminders.send_aggregated_reminder_email", side_effect=[False, True, True]) as send,
        ):
            c.head("/")
            clock.return_value += 899
            c.head("/")
            self.assertEqual(send.call_count, 2)
            clock.return_value += 1
            c.head("/")
            self.assertEqual(send.call_count, 3)
            self.assertEqual(send.call_args_list[0].args[0], send.call_args_list[-1].args[0])

    def test_uptimerobot_parallel(self):
        with (
            patch("reminders.send_aggregated_reminder_email", return_value=True) as send,
            ThreadPoolExecutor(4) as pool,
        ):
            statuses = list(pool.map(lambda _: app.test_client().head("/").status_code, range(4)))
            self.assertEqual(statuses, [302] * 4)
            self.assertEqual(send.call_count, 2)

    def test_uptimerobot_disabled_and_failure(self):
        c = app.test_client()
        with patch("app.poll_reminders", side_effect=RuntimeError) as poll:
            with patch.dict(os.environ, HOMEWORK_REMINDER_POLL="0"):
                c.head("/")
            with patch.dict(os.environ, GMAIL_PASS=""):
                c.head("/")
            c.get("/login")
            c.get("/api/submission_count")
            poll.assert_not_called()
            with self.assertLogs(app.logger, level="ERROR"):
                self.assertEqual(c.head("/", follow_redirects=False).status_code, 302)

    def test_reminder_command(self):
        runner = app.test_cli_runner()
        with patch.dict(os.environ, GMAIL_PASS=""):
            self.assertNotEqual(runner.invoke(args=["send-reminders"]).exit_code, 0)
        with patch("reminders.send_aggregated_reminder_email", side_effect=[True, False, True]) as send:
            self.assertNotEqual(runner.invoke(args=["send-reminders"]).exit_code, 0)
            self.assertEqual(runner.invoke(args=["send-reminders"]).exit_code, 0)
            self.assertEqual(runner.invoke(args=["send-reminders"]).exit_code, 0)
            self.assertEqual(send.call_count, 3)

    def test_reminder_maintenance(self):
        with app.app_context():
            db.session.add(web.SystemConfig(is_maintenance=True))
            db.session.commit()
        with patch("reminders.send_aggregated_reminder_email") as send:
            self.assertEqual(app.test_cli_runner().invoke(args=["send-reminders"]).exit_code, 0)
            send.assert_not_called()

    def test_errors(self):
        c = client(1)
        with patch.dict(app.config, MAX_CONTENT_LENGTH=16):
            for accept in ["text/html", "application/json"]:
                r = c.post("/admin", data={"too_long": "x" * 50}, headers={"Accept": accept})
                self.assertEqual((r.status_code, r.mimetype), (413, accept))
        with (
            patch.dict(app.config, PROPAGATE_EXCEPTIONS=False),
            patch("app.get_pa_stats", side_effect=RuntimeError),
            self.assertLogs(app.logger, level="ERROR"),
        ):
            for accept in ["text/html", "application/json"]:
                r = c.get("/admin", headers={"Accept": accept})
                self.assertEqual((r.status_code, r.mimetype), (500, accept))

    def test_missing_file_blocks_backup(self):
        t = client(2)
        upload(client(3))
        next(uploads.iterdir()).unlink()
        with t.post("/download_zip/1") as response:
            self.assertEqual(response.status_code, 200)
        t.post("/admin/delete_assignment/1")
        with app.app_context():
            self.assertEqual(db.session.get(Assignment, 1).last_download_count, 0)

    def test_real_form_session(self):
        from werkzeug.security import generate_password_hash

        with app.app_context():
            db.session.get(User, 3).password_hash = generate_password_hash("secret")
            db.session.commit()
        c = client()
        token = c.environ_base.pop("HTTP_X_CSRFTOKEN")
        self.assertEqual(
            c.post("/login", data=dict(username="3", password="secret", csrf_token=token)).status_code, 302
        )
        html = c.get("/student").data
        token = re.search(rb'name="csrf_token" value="([^"]+)"', html)[1].decode()
        self.assertEqual(c.post("/logout", data=dict(csrf_token=token)).status_code, 302)
        self.assertEqual(c.get("/student").status_code, 302)

    def test_backup_race(self):
        t, c = client(2), client(3)
        upload(c)
        from files import build_archive

        def during(*args):
            result = build_archive(*args)
            with ThreadPoolExecutor(1) as pool:
                self.assertEqual(pool.submit(upload, c, 1, b"new").result().status_code, 200)
            return result

        with patch("app.build_archive", side_effect=during), t.post("/download_zip/1") as r:
            self.assertEqual(r.status_code, 200)
        with app.app_context():
            self.assertEqual(db.session.get(Assignment, 1).last_download_count, 0)
