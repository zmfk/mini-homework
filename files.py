import codecs
import re
import secrets
import zipfile
from collections import defaultdict
from datetime import timedelta
from pathlib import Path

from flask import abort, current_app

from models import Submission, User, db, filename_part


def upload_path(name):
    if Path(name).name != name or name in (".", ".."):
        abort(400)
    return Path(current_app.config["UPLOAD_FOLDER"]) / name


def remove_unused(name):
    if Submission.query.filter_by(file_name=name, is_cleared=False).first():
        return False
    try:
        upload_path(name).unlink()
        return True
    except FileNotFoundError:
        return False
    except OSError:
        current_app.logger.exception("清理旧文件失败")
        return False


def save_submission(assignment, user, file, ext):
    name = f"sub_{assignment.id}_{secrets.token_hex(16)}{ext}"
    path = upload_path(name)
    try:
        file.save(path)
        # Serialize only the record swap, never the file transfer.
        db.session.execute(db.text("BEGIN IMMEDIATE"))
        db.session.refresh(assignment)
        db.session.refresh(user)
        if not assignment.accepts(user):
            abort(403)
        if path.stat().st_size > assignment.upload_limit_mb * 1024 * 1024:
            abort(413)
        sub = Submission.query.filter_by(assignment_id=assignment.id, student_id=user.username).first()
        old = sub.file_name if sub else None
        if not sub:
            sub = Submission(assignment_id=assignment.id, student_id=user.username)
            db.session.add(sub)
        elif sub.is_cleared:
            abort(403)
        sub.student_name = user.name
        sub.file_name = name
        sub.submit_time = db.func.now()
        sub.is_cleared = False
        assignment.last_download_count = 0
        db.session.commit()
    except Exception:
        db.session.rollback()
        path.unlink(missing_ok=True)
        raise
    if old:
        remove_unused(old)


def save_materials(assignment, uploads):
    names = assignment.material_names
    created = []
    try:
        for file in uploads:
            if not file:
                continue
            # Never overwrite an existing attachment while its record is live.
            base = filename_part(file.filename)
            name = f"mat_{assignment.id}_{base}"
            if name in names or upload_path(name).exists():
                name = f"mat_{assignment.id}_{secrets.token_hex(6)}_{base}"
            path = upload_path(name)
            with path.open("xb") as out:
                created.append(path)
                file.save(out)
            names.append(name)
        assignment.set_materials(names)
        db.session.commit()
    except Exception:
        db.session.rollback()
        for path in created:
            path.unlink(missing_ok=True)
        raise


def contains_keyword(stream, keyword, encoding, xml=False):
    decoder = codecs.getincrementaldecoder(encoding)(errors="ignore")
    tail = ""
    inside_tag = False
    for _ in range(1024):  # Bound inspection to 64 MiB, including expanded XML.
        block = stream.read(65536)
        if not block:
            break
        text = decoder.decode(block)
        if xml:
            if inside_tag:
                if ">" not in text:
                    continue
                text = text.split(">", 1)[1]
            inside_tag = text.rfind("<") > text.rfind(">")
            text = re.sub(r"<[^>]*(?:>|$)", "", text)
        text = tail + re.sub(r"\s+", "", text)
        if keyword in text:
            return True
        tail = text[-len(keyword) :]
    return False


def inspect_word(stream, keyword):
    try:
        if zipfile.is_zipfile(stream):
            with zipfile.ZipFile(stream) as doc:
                if any(p.lower().endswith("/vbaproject.bin") for p in doc.namelist()):
                    return False, True
                if not keyword:
                    return True, False
                if "word/document.xml" in doc.namelist():
                    with doc.open("word/document.xml") as xml:
                        return contains_keyword(xml, keyword, "utf-8", xml=True), False
        if keyword:
            for encoding in ("utf-16-le", "utf-8", "gbk"):
                stream.seek(0)
                if contains_keyword(stream, keyword, encoding):
                    return True, False
        return not keyword, False
    except (zipfile.BadZipFile, RuntimeError, OSError):
        return False, False
    finally:
        stream.seek(0)


def build_archive(stream, assignment, submissions):
    users = User.query.filter(User.role.in_(["student", "admin"]), User.username != "admin").all()
    by_id = {u.username: u for u in users}
    grouped = defaultdict(list)
    roster = defaultdict(list)
    multiple = assignment.class_name == "全部班级"
    for user in users:
        if multiple or user.class_name == assignment.class_name:
            roster[user.class_name or "未分班"].append(user)
    for sub in submissions:
        user = by_id.get(sub.student_id)
        cls = (user.class_name if user else None) or "未分班"
        grouped[cls if multiple else assignment.class_name].append(sub)

    # Legacy submissions may share a filename after an overwrite. Do not certify
    # that file as a complete backup of two different assignments.
    ambiguous = {
        name
        for (name,) in db.session.query(Submission.file_name)
        .filter_by(is_cleared=False)
        .group_by(Submission.file_name)
        .having(db.func.count() > 1)
    }
    complete = True
    with zipfile.ZipFile(stream, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as archive:
        for cls in sorted(roster.keys() | grouped.keys()):
            folder = filename_part(cls)
            prefix = folder + "/" if multiple else ""
            manifest = f"{prefix}名单汇总_{folder}.txt" if multiple else "名单汇总.txt"
            submitted = set()
            lines = []
            for sub in grouped[cls]:
                submitted.add(sub.student_id)
                path = upload_path(sub.file_name)
                status = " (补交)" if sub.submit_time + timedelta(hours=8) > assignment.deadline else ""
                if sub.is_cleared:
                    status += " (已清理)"
                elif sub.file_name in ambiguous:
                    status += " (旧记录重名，请核对原始备份)"
                    complete = False
                elif not path.is_file():
                    status += " (文件丢失)"
                    complete = False
                else:
                    name = sub.download_name(assignment, by_id.get(sub.student_id))
                    archive.write(path, prefix + filename_part(name))
                lines.append(f"{sub.student_id}-{sub.student_name}{status}")
            missing = [f"{u.username}-{u.name}" for u in roster[cls] if u.username not in submitted]
            content = [
                f"【{assignment.title}】(目标: {cls})",
                "",
                f"已交名单({len(lines)}人):",
                *lines,
                "",
                f"未交名单({len(missing)}人):",
                *missing,
            ]
            archive.writestr(manifest, "\n".join(content))
    return complete
