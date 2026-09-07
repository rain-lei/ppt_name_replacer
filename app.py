"""Local web interface for the shared certificate generator."""

from pathlib import Path
import re
import tempfile
import zipfile

from flask import Flask, jsonify, render_template, request, send_file

from src.optimized_ppt_certificates import (
    CertificateError, convert_ppt_to_pdf, get_names_from_excel, replace_names_in_ppt,
)

app = Flask(__name__)
app.config.update(MAX_CONTENT_LENGTH=16 * 1024 * 1024, MAX_CERTIFICATES=1000)


def allowed_file(filename, extensions):
    return bool(filename) and Path(filename).suffix.lower().lstrip(".") in extensions


def _archive_folder(value):
    value = value.strip()
    if (not value or len(value) > 80 or value in {".", ".."}
            or re.search(r'[<>:"/\\|?*\x00-\x1f]', value) or value.endswith(".")):
        raise CertificateError("输出目录名须为 1–80 个字符，不能包含路径或特殊字符。")
    reserved = {"CON", "PRN", "AUX", "NUL"}
    reserved.update(f"{prefix}{i}" for prefix in ("COM", "LPT") for i in range(1, 10))
    if value.split(".")[0].upper() in reserved:
        raise CertificateError("请使用普通文件夹名称，避免 Windows 保留名称。")
    return value


@app.errorhandler(413)
def too_large(_error):
    return jsonify(error="上传内容总大小不能超过 16 MB。"), 413


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/generate", methods=["POST"])
def generate_certificates():
    template = request.files.get("template")
    excel = request.files.get("excel")
    if template is None or excel is None:
        return jsonify(error="请上传 PPT 模板和 Excel 姓名表。"), 400
    if not allowed_file(template.filename, {"pptx"}):
        return jsonify(error="模板必须是 .pptx 文件。"), 400
    if not allowed_file(excel.filename, {"xlsx"}):
        return jsonify(error="姓名表必须是 .xlsx 文件；旧版 .xls 请先另存为 .xlsx。"), 400

    # The request's folder name is a ZIP label, never a disk path.
    archive = None
    try:
        folder = _archive_folder(request.form.get("output_dir", "批量生成的奖状"))
        try:
            column = int(request.form.get("column", "1"))
        except ValueError as exc:
            raise CertificateError("姓名列编号必须是整数。") from exc
        if not 1 <= column <= 16384:
            raise CertificateError("姓名列编号必须介于 1 和 16384 之间。")
        with tempfile.TemporaryDirectory(prefix="certificates-") as temp:
            root = Path(temp)
            template_path, excel_path = root / "template.pptx", root / "names.xlsx"
            template.save(template_path)
            excel.save(excel_path)
            names = get_names_from_excel(
                excel_path, column - 1, skip_header=request.form.get("no_header") != "true",
                max_names=app.config["MAX_CERTIFICATES"],
            )
            files = replace_names_in_ppt(template_path, names, output_dir=root / "pptx")
            pdf_files = []
            if request.form.get("convert_to_pdf") == "true":
                pdf_files = convert_ppt_to_pdf(files, root / "pdf")["files"]
            # Large downloads spill to disk rather than occupying unlimited RAM.
            archive = tempfile.SpooledTemporaryFile(max_size=8 * 1024 * 1024, mode="w+b")
            with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED) as bundle:
                for file in files:
                    bundle.write(file, f"{folder}/{Path(file).name}")
                for file in pdf_files:
                    bundle.write(file, f"{folder}PDF/{Path(file).name}")
        archive.seek(0)
        response = send_file(archive, mimetype="application/zip", as_attachment=True,
                             download_name="certificates.zip", max_age=0)
        response.headers["X-Certificate-Count"] = str(len(files))
        response.headers["Cache-Control"] = "no-store"
        response.call_on_close(archive.close)
        return response
    except CertificateError as exc:
        if archive is not None:
            archive.close()
        return jsonify(error=str(exc)), 400
    except Exception:
        if archive is not None:
            archive.close()
        app.logger.exception("Certificate generation failed")
        return jsonify(error="生成失败，请检查文件和磁盘空间后重试。"), 500


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000)
