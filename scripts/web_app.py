# -*- coding: utf-8 -*-
"""
发票整理 Web 应用
- 上传 PDF 发票文件
- 自动提取发票代码、号码、开票日期、税率、价税合计、费用分类
- 在线预览提取结果
- 下载 Excel 统计表
启动：python app.py  然后浏览器访问 http://127.0.0.1:5000
"""
import os
import sys
import io
import tempfile

from flask import Flask, request, jsonify, send_file, render_template

# 将 scripts 目录加入 path 以导入 invoice_core
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from invoice_core import process_pdfs, generate_excel

app = Flask(__name__, template_folder=os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates"))
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024  # 100MB


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/process", methods=["POST"])
def api_process():
    """接收上传的 PDF 文件，返回提取结果 JSON"""
    files = request.files.getlist("files")
    if not files:
        return jsonify({"error": "请至少上传一个 PDF 文件"}), 400

    pdf_paths = []
    cleanup_paths = []
    tmp_dir = tempfile.mkdtemp(prefix="invoice_upload_")
    for f in files:
        if not f.filename or not f.filename.lower().endswith(".pdf"):
            continue
        # 用原始文件名保存到临时目录
        safe_name = os.path.basename(f.filename)
        tmp_path = os.path.join(tmp_dir, safe_name)
        f.save(tmp_path)
        pdf_paths.append(tmp_path)
        cleanup_paths.append(tmp_path)

    if not pdf_paths:
        return jsonify({"error": "未找到有效的 PDF 文件"}), 400

    try:
        rows = process_pdfs(pdf_paths)
        return jsonify({"rows": rows})
    except Exception as e:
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
    try:
        output_path, total = generate_excel(rows)
        return send_file(
            output_path,
            as_attachment=True,
            download_name="发票统计表.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        return jsonify({"error": f"生成 Excel 失败: {str(e)}"}), 500


if __name__ == "__main__":
    print("=" * 50)
    print("  发票整理 Web 应用已启动")
    print("  访问地址: http://127.0.0.1:5000")
    print("  按 Ctrl+C 停止服务")
    print("=" * 50)
    app.run(host="127.0.0.1", port=5000, debug=False)
