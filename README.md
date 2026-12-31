# 📚 极简作业提交系统 (Mini-Homework)

一个专为高校班级场景设计的轻量级作业提交与管理系统。针对传统教务系统功能冗余的问题，本项目基于 Flask + SQLite 构建，仅保留“作业发布、文件提交、名单统计与批改”等核心业务链路，旨在提供开箱即用、易于部署的轻量化解决方案。

## 核心特性

*   **多级角色权限控制**：系统内置管理员（用户管理与作业发布）、教师（文件下载与批改）、学生（学号认证提交）三类角色，实现底层数据与业务逻辑的严格隔离。
*   **按作业设置下载文件名**：管理员导入名单时勾选“第 4 列为专业”，按 `学号 姓名 班级 专业 [邮箱/QQ] [角色]` 粘贴，例如 `2023001 张三 1班 软件工程`。系统也可自动识别第 4 列的专业。第 5 列邮箱留空时，系统仅清除与原专业或本次专业相同且不含 @ 的旧值，并提示清理人数。其他邮箱保持不变。已有学号可补录专业，按旧格式导入会保留专业。发布时选择“专业-班级-学号-姓名”，或在已有作业的“文件命名”中修改。单独下载及打包下载均生效，例如 `软件工程-1班-2023001-张三.zip`。专业缺失时显示“未填专业”。
*   **作业上传**：支持 PDF、DOC、DOCX、ZIP 和 RAR，后端按扩展名校验，每份作业的单文件上限默认为 20 MB。管理员和教师可在发布时填写上限，或在已发布作业的“上传上限”中修改（1–100 MB），已交文件不受影响。系统对直接上传的 DOCX 文件检测 VBA 宏特征。压缩包原样保存，不解压或检查包内文件。
*   **异步交互与状态防护**：前端采用 AJAX 实现无刷新文件上传；内置页面卸载拦截机制，防止因误操作导致的上传中断；后台通过轮询机制实时监测新提交，动态向管理员推送通知。
*   **现代化响应式管理面板**：基于 Tailwind CSS 构建管理后台，采用三列独立滚动布局（CSS Grid + Flexbox），在桌面端与移动端均具备良好的浏览体验。
*   **存储空间优化策略**：针对云服务器存储资源受限的痛点，系统提供“清空物理文件”功能。在完成作业打包备份后，可一键清理服务器冗余文件，同时完整保留 SQLite 数据库中的提交记录与成绩名单。

## 技术栈

*   **后端框架**：Python 3 / Flask / Flask-SQLAlchemy / Flask-Login
*   **数据库**：SQLite (零配置，轻量级单文件存储)
*   **前端技术**：Tailwind CSS（本地预编译） / 原生 JavaScript
*   **部署环境**：兼容 PythonAnywhere / Render / 通用云服务器

## 本地运行指南

1. 克隆代码仓库并进入目录：

```bash
git clone https://github.com/zmfk/mini-homework.git
cd mini-homework
```

2. 安装项目依赖：

```bash
pip install -r requirements.txt
```

3. 启动应用服务：

```bash
python app.py
```

> 系统初始化说明：首次运行应用时，程序会自动在 data/ 目录下创建 SQLite 数据库，并生成默认的管理员账号（账号：admin，密码：admin123）。


## 升级与验证

- 升级前停服并备份整个 `data/` 目录，安装新版依赖。首次启动会为每个学生和作业建立唯一索引。旧库中同一学生同一作业有多条记录时，按提交时间、记录 ID 降序保留第一条，其余移入 `submission_history`，不删除对应文件。不同作业已被旧版覆盖的同名文件需要从原始备份恢复。
- 生产环境请设置固定的 `SECRET_KEY` 并及时修改初始密码。未配置密钥时，系统在持久化数据目录生成 `.secret_key`。可用 `HOMEWORK_DATA_DIR` 指定目录。切换密钥会使旧登录失效。
- 邮箱功能使用 `GMAIL_USER` 和 `GMAIL_PASS`。验证码每个账号每 60 秒可发送一次，5 分钟内有效，最多试错 5 次。验证时填写新密码。截止提醒默认由首页访问触发，支持 UptimeRobot 和手动命令。
- 所有 POST 表单均需要 CSRF 令牌，异步请求使用 `X-CSRFToken`。作业打包也改为 POST。系统只能确认压缩包生成成功，清空前请核对本地下载文件是否完整。
- Word 关键词检查按块读取，单次扫描最多处理前 64 MiB 文本或原始数据。未命中时学生可按提示确认继续。
- 运行 `python -m unittest -v` 使用临时数据库和模拟邮件服务进行回归测试。
- 模板样式已提交到 `static/tailwind.css`。修改样式后在仓库根目录运行 `npx --yes tailwindcss@3.4.17 --content "./templates/**/*.html,./app.py" --minify -o static/tailwind.css`，部署无需 Node.js。

## PythonAnywhere 升级

新版本默认使用 SQLite 的 DELETE 回滚日志模式并等待数据库锁最多 15 秒。DELETE 指事务完成后移除回滚日志，保留数据库和用户记录。首次启动会尝试将旧版 WAL 数据库切回该模式。PythonAnywhere 上无需设置 `HOMEWORK_SQLITE_JOURNAL` 或 `HOMEWORK_REMINDER_THREAD`。仅在支持 WAL 的本地磁盘和支持后台线程的部署中，才考虑像 `render.yaml` 一样显式启用这两个选项。

1. 避开交作业高峰，暂停定时任务、停止网站写入，关闭其他 SQLite 连接。若已运行过 WAL 版本，切换前尤其要确保旧 Web 进程已释放数据库。不要手动删除 `-wal`、`-shm` 或 `-journal` 文件。
2. 备份整个数据目录，包括隐藏文件，并保留在仓库和公开静态目录之外。先确认账户剩余配额，空间不足时下载到本地。下面以默认路径为例，如设置了 `HOMEWORK_DATA_DIR`，请备份实际目录。
3. 在 Bash Console 中进入项目并激活 **Web** 页列出的虚拟环境。没有虚拟环境时，使用与 Web 应用相同版本的 Python，安装依赖时加 `--user`。

```bash
cd ~/mini-homework
git status --short
du -sh data
# 确认路径和剩余配额后执行，备份失败时先停止升级
cp -a data "$HOME/homework_backup_$(date +%Y%m%d_%H%M%S)"
git pull --ff-only origin master
python -m pip install -r requirements.txt
python -m unittest -v
```

4. 保持原 WSGI 的 `from app import app as application` 和原有环境变量。若 **Web → Static files** 已映射 `/static/`，确认目录指向本仓库的 `static/`。无映射时可由 Flask 提供静态文件。
5. 在 **Web** 页点 **Reload**。刷新旧页面以获取新的 CSRF 令牌，核对样式、登录、历史名单和文件下载。若出现 `database is locked`，先停止其他访问该库的进程，再重新加载。启动报错请查看 **Web → Error log**。

### UptimeRobot 截止提醒

保持 UptimeRobot 的 HTTP(S) 监控地址为网站首页 `/`，建议每 5 分钟访问一次。Web 应用需配置 `GMAIL_USER` 和 `GMAIL_PASS`。无需 PythonAnywhere 定时任务或后台线程。首页的 HEAD 和 GET 都可触发检查，包括普通首页访问。登录页 `/login` 接受 HEAD 或 User-Agent 含 UptimeRobot 的 GET。监控无法选择收件人或邮件内容。

- 常规检查间隔为 15 分钟，由访问触发。网站无人访问且监控停止时不会自动运行。维护期间暂停发送。密码找回验证码仍随重置请求单独发送。
- 每次只提醒未来 6 小时内截止、所属班级匹配且尚未提交的学生。同一学生的多项作业合并发信。已成功的投递会记入数据库，重定向、并发访问和重载后都会检查投递记录。
- 每轮最多尝试 10 位收件人，耗时达到 8 秒后不再开始下一封。当前 SMTP 操作可能继续等待网络响应，监控响应时间可能增加。未处理完的名单在至少 60 秒后的下一次访问继续，发送失败的记录约 15 分钟后可重试。大班请留意监控频率和邮件服务限额。
- UptimeRobot 报告正常仅代表网页可以访问。若未收到提醒，请检查 PythonAnywhere 日志及邮箱配置。

### 可选的手动或定时任务

若只希望通过命令运行，可以在 Web 环境设置 `HOMEWORK_REMINDER_POLL=0`，同时保持 `HOMEWORK_REMINDER_THREAD` 未设置。以下命令会实际向符合条件的学生发送提醒，不受网页批次大小限制。

```bash
python -m flask --app app send-reminders
```

任务进程需要单独配置 `GMAIL_USER` 和 `GMAIL_PASS`，如自定义了数据目录，还需使用与网站相同的绝对路径。仅写在 WSGI 文件中的变量不会自动传给 Bash。可将 `export` 语句放入仓库外、仅自己可读的 `~/.homework-env` 文件（权限 600），不要把密码写进任务命令或 Git。

若 **Tasks** 支持每小时任务，建议每小时执行一次。示例中的虚拟环境名和项目路径需按实际情况调整。

```bash
cd ~/mini-homework && source ~/.homework-env && ~/.virtualenvs/myenv/bin/python -m flask --app app send-reminders
```

若仅支持每天一次，运行时间需落在作业截止前 6 小时内，其他时间段的作业可能收不到提醒。维护期间跳过发送，失败时可检查任务日志后重新运行。参见 [PythonAnywhere 定时任务](https://help.pythonanywhere.com/pages/ScheduledTasks/) 和 [Web 应用后台任务限制](https://help.pythonanywhere.com/pages/AsyncInWebApps/)。
