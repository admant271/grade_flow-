"""Labels are curated here. Methods and paths always come from Flask."""
from flask import jsonify, render_template, request

GROUPS = {
    "学期与名单": {
        "index": "工作台概览",
        "terms_page": "学期管理 · 查看列表与切换学期",
        "terms_create": "创建学期 · name, term_start, source（来源学期或 empty）",
        "roster_page": "查看或编辑名单 · edit=学号",
        "roster_download": "下载学生名单 · template=1 下载空表",
        "roster_save": "保存学生 · student_no, name, class_name, email, group_name, edit",
        "roster_import": "批量新增 · file（XLSX 文件）",
        "roster_remove": "移除学生 · student_no，仅限创建作业前",
        "assignments": "作业管理 · edit=作业 ID",
        "assignment_new": "建立或修改作业 · seq_no, group_name, due_at，首次填 term_start，修改填 edit_id",
        "select_assignment": "切换当前作业 · assignment_id",
    },
    "收件与异常": {
        "collect_page": "收件和邮箱设置",
        "collect_imap_config": "保存邮箱配置 · imap_user, imap_password, imap_host, imap_port, action",
        "collect_imap": "收取邮件 · assignment_id, include_read, send_receipt",
        "collect_eml": "导入本地邮件 · assignment_id, eml（文件）, send_receipt",
        "pending_page": "待处理邮件",
        "pending_feedback_preview": "模板反馈预览 · template, note",
        "pending_feedback_send": "发送模板 · assignment_id, template, note, ignore_after",
        "pending_feedback_eml": "下载模板邮件 · template, note",
        "pending_resolve": "手动入库 · assignment_id, student_id",
        "pending_ignore": "忽略单封",
        "pending_ignore_all": "忽略全部待处理邮件",
    },
    "批改与导出": {
        "teacher": "教师批改台 · status, grade",
        "grade_page": "打开 PDF 批改页",
        "save_grade": "保存评分 · version, grade, comment, action=next",
        "ink_data": "读取笔迹 · document，pdf=1 返回底稿。写入 JSON · document, revision, pages",
        "ink_preview": "预览合成批注 PDF",
        "serve_pdf": "原稿 PDF",
        "final_pdf": "下载批改 PDF",
        "export_xlsx": "下载当前作业成绩 XLSX",
    },
    "提醒与反馈": {
        "remind_preview": "预览未交提醒 · assignment_id, student_ids",
        "remind_eml": "下载未交提醒压缩包 · assignment_id, student_ids",
        "remind_send": "发送未交提醒 · assignment_id, student_ids",
        "feedback_batch": "选择批量反馈对象",
        "feedback_batch_send": "创建发送任务 · assignment_id, student_ids",
        "feedback_job": "查看任务进度",
        "api_feedback_job": "任务进度 JSON，包含收件人信息",
        "feedback_job_cancel": "停止剩余发送",
        "feedback_job_retry": "重试失败项",
        "feedback_logs": "邮件发送日志",
        "email_preview": "单人反馈或提醒预览",
        "send_feedback": "发送单人反馈 · assignment_id",
        "download_eml": "下载单人邮件",
    },
    "系统": {
        "health": "本机服务状态 JSON",
        "interfaces": "功能与接口目录",
        "interface_json": "接口清单 JSON",
    },
}
LABELS = {key: (group, label) for group, items in GROUPS.items() for key, label in items.items()}


def catalog(app):
    rows = []
    for rule in app.url_map.iter_rules():
        if rule.endpoint == "static":
            continue
        group, label = LABELS.get(rule.endpoint, ("其他", rule.endpoint))
        for method in sorted(rule.methods - {"HEAD", "OPTIONS"}):
            rows.append(dict(group=group, label=label, method=method, path=request.script_root + rule.rule,
                             endpoint=rule.endpoint))
    return sorted(rows, key=lambda r: (r["group"], r["path"], r["method"]))


def register(app, get_teacher):
    @app.get("/interfaces")
    def interfaces():
        return render_template("interfaces.html", teacher=get_teacher(), routes=catalog(app), groups=GROUPS)

    @app.get("/api/interfaces")
    def interface_json():
        return jsonify(catalog(app))
