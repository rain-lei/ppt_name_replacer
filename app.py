from flask import Flask, render_template, request, jsonify, send_file
import os
import tempfile
from pptx import Presentation
from openpyxl import load_workbook
import comtypes.client
from werkzeug.utils import secure_filename
import zipfile
import io

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size

ALLOWED_EXTENSIONS = {'pptx'}
ALLOWED_EXCEL_EXTENSIONS = {'xlsx', 'xls'}

def allowed_file(filename, extensions):
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in extensions

def get_names_from_excel(file_path, column_index=0):
    """从Excel中获取姓名列表"""
    try:
        wb = load_workbook(file_path, read_only=True)
        ws = wb.active

        names = []

        # 从第2行开始读取姓名（跳过标题行）
        for row in range(2, ws.max_row + 1):
            name_cell = ws.cell(row=row, column=column_index + 1).value
            if name_cell:
                name_str = str(name_cell)
                cleaned_name = name_str.strip()
                if cleaned_name and len(cleaned_name) <= 10:  # 姓名一般不超过10个字符
                    names.append(cleaned_name)

        return names
    except Exception as e:
        print(f"读取Excel文件时出错: {e}")
        return []

def replace_names_in_ppt(template_path, names_list, output_dir):
    """批量生成带不同姓名的PPT文件"""
    os.makedirs(output_dir, exist_ok=True)
    original_placeholder = "<<name>>"

    generated_files = []
    for name in names_list:
        new_prs = Presentation(template_path)

        # 遍历所有幻灯片和形状，替换占位符
        for slide in new_prs.slides:
            for shape in slide.shapes:
                if hasattr(shape, "text_frame") and shape.text_frame:
                    for paragraph in shape.text_frame.paragraphs:
                        for run in paragraph.runs:
                            if original_placeholder in run.text:
                                run.text = run.text.replace(original_placeholder, name)

        # 安全地生成文件名
        safe_name = "".join(c for c in name if c.isalnum() or c in (' ', '-', '_')).rstrip()
        output_filename = f"{safe_name}_奖状.pptx"
        output_path = os.path.join(output_dir, output_filename)

        # 如果文件已存在，添加数字后缀
        counter = 1
        original_output_path = output_path
        while os.path.exists(output_path):
            name_part = output_filename.rsplit('.pptx', 1)[0]
            output_filename = f"{name_part}_{counter}.pptx"
            output_path = os.path.join(output_dir, output_filename)
            counter += 1

        new_prs.save(output_path)
        generated_files.append(output_path)

    return generated_files

def convert_ppt_to_pdf(ppt_files, pdf_output_dir):
    """将PPT文件批量转换为PDF"""
    os.makedirs(pdf_output_dir, exist_ok=True)

    try:
        import comtypes.client
    except ImportError:
        return {"error": "未安装comtypes库，无法进行PPT到PDF转换"}

    try:
        powerpoint = comtypes.client.CreateObject("PowerPoint.Application")
        powerpoint.Visible = 1
    except Exception as e:
        return {"error": f"无法启动PowerPoint应用程序: {e}"}

    converted_count = 0
    for ppt_path in ppt_files:
        try:
            file_name = os.path.splitext(os.path.basename(ppt_path))[0]
            pdf_path = os.path.join(pdf_output_dir, f"{file_name}.pdf")

            presentation = powerpoint.Presentations.Open(ppt_path)
            presentation.SaveAs(pdf_path, 32)  # 32 表示 PDF 格式
            presentation.Close()

            converted_count += 1
        except Exception as e:
            print(f"转换 {ppt_path} 为PDF时出错: {e}")
            continue

    try:
        powerpoint.Quit()
    except:
        pass

    return {"converted_count": converted_count, "message": f"PDF转换完成! 共成功转换 {converted_count} 个文件"}

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/generate', methods=['POST'])
def generate_certificates():
    if 'template' not in request.files or 'excel' not in request.files:
        return jsonify({"error": "缺少必要文件"}), 400

    template_file = request.files['template']
    excel_file = request.files['excel']
    output_dir = request.form.get('output_dir', '批量生成的奖状')
    convert_to_pdf = request.form.get('convert_to_pdf', 'false') == 'true'

    if template_file.filename == '' or excel_file.filename == '':
        return jsonify({"error": "文件名不能为空"}), 400

    if not allowed_file(template_file.filename, ALLOWED_EXTENSIONS):
        return jsonify({"error": "不支持的PPT文件格式"}), 400

    if not allowed_file(excel_file.filename, ALLOWED_EXCEL_EXTENSIONS):
        return jsonify({"error": "不支持的Excel文件格式"}), 400

    # 使用临时目录存储上传的文件和生成的文件
    with tempfile.TemporaryDirectory() as temp_dir:
        template_path = os.path.join(temp_dir, secure_filename(template_file.filename))
        excel_path = os.path.join(temp_dir, secure_filename(excel_file.filename))

        template_file.save(template_path)
        excel_file.save(excel_path)

        # 从Excel获取姓名列表
        names = get_names_from_excel(excel_path)
        if not names:
            return jsonify({"error": "未在Excel中找到有效的姓名"}), 400

        # 生成PPT文件
        output_path = os.path.join(temp_dir, output_dir)
        generated_files = replace_names_in_ppt(template_path, names, output_path)

        # 如果需要，转换为PDF
        if convert_to_pdf:
            pdf_output_dir = os.path.join(temp_dir, output_dir + "PDF")
            pdf_result = convert_ppt_to_pdf(generated_files, pdf_output_dir)
            if "error" in pdf_result:
                return jsonify(pdf_result), 500

        # 创建ZIP文件以返回所有生成的文件
        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zipf:
            for root, dirs, files in os.walk(output_path):
                for file in files:
                    file_path = os.path.join(root, file)
                    zipf.write(file_path, os.path.relpath(file_path, temp_dir))

            if convert_to_pdf:
                pdf_output_dir = os.path.join(temp_dir, output_dir + "PDF")
                if os.path.exists(pdf_output_dir):
                    for root, dirs, files in os.walk(pdf_output_dir):
                        for file in files:
                            file_path = os.path.join(root, file)
                            zipf.write(file_path, os.path.relpath(file_path, temp_dir))

        zip_buffer.seek(0)

        return jsonify({
            "message": f"成功生成 {len(generated_files)} 个证书",
            "total_files": len(generated_files),
            "download_available": True
        })

if __name__ == '__main__':
    app.run(debug=True)