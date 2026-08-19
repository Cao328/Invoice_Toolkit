# -*- coding: utf-8 -*-
"""
发票整理 Web 应用
- 上传 PDF 发票文件
- 自动提取发票代码、号码、开票日期、税率、价税合计、费用分类
- 在线预览提取结果
- 下载 Excel 统计表
启动：python app.py  然后浏览器访问 http://127.0.0.1:5010
"""
import os
import sys
import io
import tempfile
import logging
import threading
from logging.handlers import RotatingFileHandler

from flask import Flask, request, jsonify, send_file, render_template

# 将 scripts 目录加入 path 以导入 invoice_core
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from invoice_core import process_pdfs, generate_excel

SERVICE_NAME = "InvoiceWebApp"
SERVICE_DISPLAY_NAME = "发票整理 Web 应用"
SERVICE_HOST = "0.0.0.0"
SERVICE_PORT = 5010
_flask_server = None

base_dir = os.path.dirname(os.path.abspath(__file__)) if not getattr(sys, "frozen", False) else os.path.dirname(sys.executable)
# PyInstaller 一文件模式会将资源解压到 _MEIPASS，模板目录需要从这里读取。
template_dir = os.path.join(base_dir, "templates")
if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
    template_dir = os.path.join(sys._MEIPASS, "templates")

app = Flask(__name__, template_folder=template_dir)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024  # 100MB

# 日志配置：写入与可执行文件同目录下的 logs/invoice_app.log，按大小轮转
# 当以 PyInstaller 等打包为单文件可执行且被解包运行时，使用 sys.executable 的目录作为基准；
# 开发时使用源代码文件目录作为基准。
if getattr(sys, "frozen", False):
    base_dir = os.path.dirname(sys.executable)
else:
    base_dir = os.path.dirname(os.path.abspath(__file__))

log_dir = os.path.join(base_dir, "logs")
os.makedirs(log_dir, exist_ok=True)
log_path = os.path.join(log_dir, "invoice_app.log")
handler = RotatingFileHandler(log_path, maxBytes=5 * 1024 * 1024, backupCount=3, encoding="utf-8")
formatter = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
handler.setFormatter(formatter)
logger = logging.getLogger("invoice_app")
logger.setLevel(logging.INFO)
# 避免重复添加 handler
if not logger.handlers:
    logger.addHandler(handler)
# 也把 flask 的 app.logger 同步到同一处理器（可选）
app.logger.handlers = logger.handlers
app.logger.setLevel(logger.level)


def run_flask_server():
    global _flask_server
    from werkzeug.serving import make_server
    _flask_server = make_server(SERVICE_HOST, SERVICE_PORT, app)
    logger.info("Flask server starting on http://%s:%s", SERVICE_HOST, SERVICE_PORT)
    _flask_server.serve_forever()


def stop_flask_server():
    global _flask_server
    if _flask_server is not None:
        try:
            _flask_server.shutdown()
        except Exception:
            pass
        _flask_server = None


if os.name == "nt":
    try:
        import win32service
        import win32event
        import win32serviceutil

        class InvoiceWindowsService(win32serviceutil.ServiceFramework):
            _svc_name_ = SERVICE_NAME
            _svc_display_name_ = SERVICE_DISPLAY_NAME
            _svc_description_ = "发票整理 Web 应用服务"

            def __init__(self, args):
                super().__init__(args)
                self.stop_event = None
                self.server_thread = None

            def SvcStop(self):
                self.ReportServiceStatus(win32service.SERVICE_STOP_PENDING)
                stop_flask_server()
                if self.stop_event is not None:
                    win32event.SetEvent(self.stop_event)
                if self.server_thread is not None and self.server_thread.is_alive():
                    self.server_thread.join(timeout=5)

            def SvcDoRun(self):
                self.stop_event = win32event.CreateEvent(None, 0, 0, None)
                self.ReportServiceStatus(win32service.SERVICE_START_PENDING)
                self.server_thread = threading.Thread(target=run_flask_server, daemon=True)
                self.server_thread.start()
                self.ReportServiceStatus(win32service.SERVICE_RUNNING)
                win32event.WaitForSingleObject(self.stop_event, win32event.INFINITE)
                self.ReportServiceStatus(win32service.SERVICE_STOPPED)
    except ImportError:
        InvoiceWindowsService = None
else:
    InvoiceWindowsService = None


@app.route("/")
def index():
    # 记录访问者信息
    client = request.remote_addr or "unknown"
    forwarded = request.headers.get("X-Forwarded-For", "")
    ua = request.headers.get("User-Agent", "")
    logger.info("Index accessed by %s forwarded=%s ua=%s", client, forwarded, ua)
    return render_template("index.html")


@app.route("/api/process", methods=["POST"])
def api_process():
    """接收上传的 PDF 文件，返回提取结果 JSON"""
    files = request.files.getlist("files")
    if not files:
        return jsonify({"error": "请至少上传一个 PDF 文件"}), 400

    client = request.remote_addr or "unknown"
    forwarded = request.headers.get("X-Forwarded-For", "")
    ua = request.headers.get("User-Agent", "")
    filenames = [f.filename for f in files]
    logger.info("Upload request from %s forwarded=%s ua=%s filenames=%s", client, forwarded, ua, filenames)

    pdf_paths = []
    cleanup_paths = []
    tmp_dir = tempfile.mkdtemp(prefix="invoice_upload_")
    for f in files:
        if not f.filename or not f.filename.lower().endswith(".pdf"):
            continue
        # 用原始文件名保存到临时目录
        safe_name = os.path.basename(f.filename)
        tmp_path = os.path.join(tmp_dir, safe_name)
        try:
            f.save(tmp_path)
            pdf_paths.append(tmp_path)
            cleanup_paths.append(tmp_path)
        except Exception as e:
            logger.exception("Failed to save uploaded file %s from %s: %s", f.filename, client, e)

    if not pdf_paths:
        logger.info("No valid PDFs found in upload from %s. original filenames=%s", client, filenames)
        return jsonify({"error": "未找到有效的 PDF 文件"}), 400

    try:
        logger.info("Saved %d PDF(s) for processing from %s: %s", len(pdf_paths), client, pdf_paths)
        rows = process_pdfs(pdf_paths)
        logger.info("Processing succeeded for %s, extracted %d rows", client, len(rows) if hasattr(rows, '__len__') else 0)
        return jsonify({"rows": rows})
    except Exception as e:
        logger.exception("Processing failed for %s", client)
        return jsonify({"error": f"处理失败: {str(e)}"}), 500
    finally:
        for p in cleanup_paths:
            try:
                os.remove(p)
            except OSError:
                pass
        try:
            os.rmdir(tmp_dir)
        except OSError:
            pass


@app.route("/api/download", methods=["POST"])
def api_download():
    """接收 JSON 数据，生成 Excel 并返回文件下载"""
    import json
    data = request.get_json()
    if not data or "rows" not in data:
        return jsonify({"error": "缺少数据"}), 400

    rows = data["rows"]
    client = request.remote_addr or "unknown"
    forwarded = request.headers.get("X-Forwarded-For", "")
    ua = request.headers.get("User-Agent", "")
    logger.info("Download request from %s forwarded=%s ua=%s rows_count=%d", client, forwarded, ua, len(rows) if hasattr(rows, '__len__') else 0)
    try:
        output_path, total = generate_excel(rows)
        logger.info("Generated Excel %s for %s total=%s", output_path, client, total)
        return send_file(
            output_path,
            as_attachment=True,
            download_name="发票统计表.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        logger.exception("生成 Excel 失败 for %s", client)
        return jsonify({"error": f"生成 Excel 失败: {str(e)}"}), 500


if __name__ == "__main__":
    if os.name == "nt" and InvoiceWindowsService is not None and len(sys.argv) > 1:
        try:
            import win32serviceutil
            win32serviceutil.HandleCommandLine(InvoiceWindowsService)
        except Exception as exc:
            print(f"Windows Service 入口启动失败: {exc}")
        raise SystemExit(0)

    print("=" * 50)
    print("  发票整理 Web 应用已启动")
    print(f"  访问地址: http://127.0.0.1:{SERVICE_PORT}")
    print(f"  局域网访问地址: http://<本机IP>:{SERVICE_PORT}")
    print("  按 Ctrl+C 停止服务")
    print("=" * 50)
    run_flask_server()
