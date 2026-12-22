from collections import OrderedDict
from io import BytesIO
from itertools import zip_longest
from pathlib import Path
from threading import Lock
from uuid import uuid4

from flask import Flask, jsonify, render_template, request, send_file

from orders import (
    AMOUNT_NOTE, DETAILS, ISSUES, PLATFORMS, TIME_NOTE,
    export_book, format_amount, read_file, summarize,
)

PAGE_SIZE = 30


def detail_page(rows, page):
    start = (page - 1) * PAGE_SIZE
    return {
        "details": [{**row, "amount": format_amount(row["amount"])}
                    for row in rows[start:start + PAGE_SIZE]],
        "total": len(rows), "page": page, "page_size": PAGE_SIZE,
    }


def create_app():
    app = Flask(__name__)
    app.config["MAX_FORM_PARTS"] = None
    exports = OrderedDict()
    export_lock = Lock()

    @app.errorhandler(413)
    def oversized(_):
        return jsonify(error="上传请求中的表单数据过大。"), 413

    @app.get("/")
    def index():
        assets = Path(app.static_folder)
        return render_template("index.html", platforms=PLATFORMS, amount_note=AMOUNT_NOTE,
                               time_note=TIME_NOTE, browser_script=(assets / "app.js").read_text(encoding="utf-8"),
                               style_version=(assets / "style.css").stat().st_mtime_ns), {
                                   "Cache-Control": "no-store"
                               }

    @app.post("/api/import")
    def import_orders():
        uploads = request.files.getlist("files")
        selections = request.form.getlist("platform")
        if not uploads:
            return jsonify(error="请至少选择一个 .xlsx 文件。"), 400
        if selections and (
            len(selections) != len(uploads) or any(value and value not in PLATFORMS for value in selections)
        ):
            return jsonify(error="文件与手动选择的平台不匹配。"), 400

        files, details, issues = [], [], []
        # 用上传序号区分可能同名的两份文件。
        abnormal_rows = 0
        for index, upload in enumerate(uploads):
            info, rows, file_issues = read_file(upload, selections[index] if selections else "")
            files.append(info)
            details.extend(rows)
            issues.extend(file_issues)
            abnormal_rows += len({(item["sheet"], item["row"]) for item in file_issues
                                  if item["row"] is not None})
        summary = summarize(details)
        token = uuid4().hex
        content = export_book(summary, details, issues)
        grouped = {platform: [] for platform in PLATFORMS}
        for row in details:
            grouped[row["platform"]].append(row)
        mixed = [row for group in zip_longest(*grouped.values()) for row in group if row is not None]
        grouped[""] = mixed
        with export_lock:
            exports[token] = (content, grouped)
            while len(exports) > 3:
                exports.popitem(last=False)

        stats = [{**item, "amount": format_amount(item["amount"])} for item in summary]
        return jsonify(files=files, summary=stats, detail_page=detail_page(mixed, 1), issues=issues[:30],
                       detail_columns=DETAILS, detail_keys=list(DETAILS),
                       issue_columns=ISSUES, issue_keys=list(ISSUES),
                       abnormal_rows=abnormal_rows, issue_count=len(issues),
                       read_files=sum(item["status"] != "失败" for item in files),
                       download=f"/api/export/{token}", detail_url=f"/api/details/{token}")

    @app.get("/api/details/<token>")
    def browse_details(token):
        with export_lock:
            result = exports.get(token)
        if result is None:
            return jsonify(error="汇总结果已过期，请重新汇总。"), 404
        platform = request.args.get("platform", "")
        page = request.args.get("page", 1, type=int)
        rows = result[1].get(platform)
        if rows is None or not 1 <= page <= max(1, (len(rows) + PAGE_SIZE - 1) // PAGE_SIZE):
            return jsonify(error="所选平台或页码无效。"), 400
        return jsonify(detail_page(rows, page))

    @app.get("/api/export/<token>")
    def download(token):
        with export_lock:
            result = exports.get(token)
        if result is None:
            return "汇总结果已过期，请重新汇总后下载。", 404
        return send_file(BytesIO(result[0]), as_attachment=True, download_name="多平台订单汇总.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                         max_age=0)

    return app


if __name__ == "__main__":
    import logging
    import sys
    import webbrowser
    from threading import Thread

    from werkzeug.serving import make_server

    port = 5001
    address = f"http://127.0.0.1:{port}/"
    logging.basicConfig(filename=Path(__file__).with_name("startup.log"), encoding="utf-8",
                        level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    try:
        server = make_server("127.0.0.1", port, create_app(), threaded=True)
    except (OSError, SystemExit):
        logging.exception("无法监听 %s", address)
        print(f"启动失败。无法监听 {address}，请查看上方报错和 startup.log。", file=sys.stderr)
        raise SystemExit(1)
    with server:
        logging.info("本地服务启动成功，地址 %s", address)
        print(f"服务已就绪，请打开 {address}。保持命令提示符窗口开启，按 Ctrl+C 停止。", flush=True)
        if "--open-browser" in sys.argv:
            Thread(target=webbrowser.open, args=(address,), daemon=True).start()
        server.serve_forever()
    logging.info("本地服务已停止")
