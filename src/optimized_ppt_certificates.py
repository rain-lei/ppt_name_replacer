import os
import sys
from pptx import Presentation
from openpyxl import load_workbook
import re
from pathlib import Path
import argparse


def get_names_from_excel(excel_path, column_index=0):
    """
    从Excel中获取姓名列表
    """
    try:
        wb = load_workbook(excel_path, read_only=True)
        ws = wb.active

        names = []

        # 从第2行开始读取姓名（跳过标题行）
        for row in range(2, ws.max_row + 1):
            name_cell = ws.cell(row=row, column=column_index + 1).value
            if name_cell:
                name_str = str(name_cell)
                # 移除潜在的空白字符
                cleaned_name = name_str.strip()
                if cleaned_name and len(cleaned_name) <= 10:  # 姓名一般不超过10个字符
                    names.append(cleaned_name)

        return names
    except Exception as e:
        print(f"读取Excel文件时出错: {e}")
        return []


def replace_names_in_ppt(template_path, names_list, original_placeholder, output_dir):
    """
    批量生成带不同姓名的PPT文件，保留原文本格式
    """
    # 创建输出目录
    os.makedirs(output_dir, exist_ok=True)

    print(f"将使用模板 '{template_path}' 批量生成奖状")
    print(f"将占位符 '{original_placeholder}' 替换为新姓名")
    print(f"共有 {len(names_list)} 个姓名待替换")

    # 为每个姓名生成一个PPT文件
    generated_files = []  # 记录生成的文件路径
    for i, name in enumerate(names_list):
        try:
            new_prs = Presentation(template_path)  # 重新加载原始模板

            # 遍历所有幻灯片和形状，替换占位符，同时保留格式
            for slide in new_prs.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text_frame") and shape.text_frame:
                        for paragraph in shape.text_frame.paragraphs:
                            for run in paragraph.runs:
                                if original_placeholder in run.text:
                                    # 仅替换占位符部分，保留原有格式
                                    run.text = run.text.replace(original_placeholder, name)

            # 安全地生成文件名，避免特殊字符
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
            generated_files.append(output_path)  # 记录生成的文件

            # 每处理一定数量的文件输出一次进度
            if (i + 1) % 5 == 0 or (i + 1) == len(names_list):
                print(f"已生成: {output_filename} ({i+1}/{len(names_list)})")

        except Exception as e:
            print(f"生成 {name} 的奖状时出错: {e}")
            continue

    print(f"\nPPT生成完成! 共成功生成 {len(generated_files)} 个奖状文件")
    print(f"文件保存在: {output_dir}")
    return generated_files


def convert_ppt_to_pdf(ppt_files, pdf_output_dir):
    """
    将PPT文件批量转换为PDF（如果可用）
    """
    try:
        import comtypes.client
    except ImportError:
        print("\n警告: 未安装comtypes库，无法进行PPT到PDF转换")
        print("请运行 'pip install pywin32' 来安装所需的库")
        return

    # 创建PDF输出目录
    os.makedirs(pdf_output_dir, exist_ok=True)

    print(f"\n开始将 {len(ppt_files)} 个PPT文件转换为PDF...")

    try:
        # 连接到PowerPoint应用程序
        powerpoint = comtypes.client.CreateObject("PowerPoint.Application")
        powerpoint.Visible = 1  # 使PowerPoint可见
    except Exception as e:
        print(f"\n错误: 无法启动PowerPoint应用程序: {e}")
        print("请确保已安装Microsoft PowerPoint")
        return

    converted_count = 0
    for i, ppt_path in enumerate(ppt_files):
        try:
            # 获取文件名（不含扩展名）
            file_name = os.path.splitext(os.path.basename(ppt_path))[0]
            pdf_path = os.path.join(pdf_output_dir, f"{file_name}.pdf")

            # 打开PPT文件
            presentation = powerpoint.Presentations.Open(ppt_path)

            # 另存为PDF (PP_SAVE_AS_PDF = 32)
            presentation.SaveAs(pdf_path, 32)  # 32 表示 PDF 格式

            # 关闭演示文稿
            presentation.Close()

            converted_count += 1

            # 输出进度
            if (i + 1) % 5 == 0 or (i + 1) == len(ppt_files):
                print(f"已转换: {os.path.basename(pdf_path)} ({i+1}/{len(ppt_files)})")

        except Exception as e:
            print(f"转换 {ppt_path} 为PDF时出错: {e}")
            continue

    # 退出PowerPoint应用程序
    try:
        powerpoint.Quit()
    except:
        pass

    print(f"\nPDF转换完成! 共成功转换 {converted_count} 个文件")
    print(f"PDF文件保存在: {pdf_output_dir}")


def main():
    parser = argparse.ArgumentParser(description="批量生成个性化PPT证书")
    parser.add_argument("--template", "-t", type=str, default=None, help="PPT模板文件路径")
    parser.add_argument("--excel", "-e", type=str, default=None, help="Excel数据文件路径")
    # 移除了placeholder参数，固定为<<name>>
    parser.add_argument("--output-dir", "-o", type=str, default="批量生成的奖状", help="输出目录")
    parser.add_argument("--pdf", action="store_true", help="是否转换为PDF")

    args = parser.parse_args()

    # 固定占位符为<<name>>
    placeholder = "<<name>>"

    # 如果没有提供参数，提示用户输入
    if not args.template:
        available_templates = [f for f in os.listdir('.') if f.endswith('.pptx')]
        if available_templates:
            print("可用的PPT模板:")
            for i, template in enumerate(available_templates):
                print(f"  {i+1}. {template}")

            choice = input("请选择模板编号或直接输入模板名称: ").strip()
            if choice.isdigit():
                idx = int(choice) - 1
                if 0 <= idx < len(available_templates):
                    args.template = available_templates[idx]
                else:
                    print("无效的选择，使用默认模板名")
                    args.template = available_templates[0]
            else:
                args.template = choice
        else:
            print("错误: 当前目录没有PPT模板文件")
            return

    if not args.excel:
        available_excels = [f for f in os.listdir('.') if f.endswith(('.xlsx', '.xls'))]
        if available_excels:
            print("可用的Excel文件:")
            for i, excel in enumerate(available_excels):
                print(f"  {i+1}. {excel}")

            choice = input("请选择Excel文件编号或直接输入文件名称: ").strip()
            if choice.isdigit():
                idx = int(choice) - 1
                if 0 <= idx < len(available_excels):
                    args.excel = available_excels[idx]
                else:
                    print("无效的选择，使用默认Excel名")
                    args.excel = available_excels[0]
            else:
                args.excel = choice
        else:
            print("错误: 当前目录没有Excel文件")
            return

    print(f"使用模板: {args.template}")
    print(f"使用Excel文件: {args.excel}")
    print(f"使用固定占位符: {placeholder}")

    # 从Excel获取姓名列表
    print("正在从Excel文件读取姓名...")
    names = get_names_from_excel(args.excel)

    if not names:
        print("未在Excel中找到有效的姓名，请检查文件内容")
        return

    print(f"共找到 {len(names)} 个人名")
    print("前10个姓名:", names[:10])

    # 批量生成PPT
    print(f"\n将使用 '{placeholder}' 作为占位符进行替换")
    print(f"开始批量生成 {len(names)} 个奖状...")

    # 在生成之前，先确认模板中是否有占位符
    prs = Presentation(args.template)
    placeholder_found = False

    for slide in prs.slides:
        for shape in slide.shapes:
            if hasattr(shape, "text_frame") and shape.text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if placeholder in run.text:
                            placeholder_found = True
                            print(f"在幻灯片中找到占位符: '{run.text}'")

    if not placeholder_found:
        print(f"警告: 在PPT模板中未找到占位符 '{placeholder}'")
        print("这可能是因为编码问题无法检测到。我们将尝试进行替换操作...")
    else:
        print(f"已在模板中确认找到占位符 '{placeholder}'")

    # 生成PPT文件并获得文件路径列表
    generated_files = replace_names_in_ppt(args.template, names, placeholder, args.output_dir)

    # 询问是否要将生成的PPT转换为PDF
    if args.pdf or input(f"\n是否将生成的 {len(generated_files)} 个PPT文件转换为PDF？(y/n): ").lower() in ['y', 'yes', '是']:
        print("开始转换PPT为PDF...")

        pdf_output_directory = args.output_dir + "PDF"  # 在输出目录名后加PDF
        convert_ppt_to_pdf(generated_files, pdf_output_directory)


if __name__ == "__main__":
    main()