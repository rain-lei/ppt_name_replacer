"""Shared certificate generation logic and command-line entry point."""

import argparse
from bisect import bisect_right
from pathlib import Path
import re
import sys
import threading

from openpyxl import load_workbook
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

PLACEHOLDER = "<<name>>"
_PDF_LOCK = threading.Lock()


class CertificateError(ValueError):
    """An actionable input or conversion error."""


def get_names_from_excel(excel_path, column_index=0, *, skip_header=True, max_names=None):
    """Read the active worksheet once, closing it even on invalid input."""
    if Path(excel_path).suffix.lower() != ".xlsx":
        raise CertificateError("仅支持 .xlsx 文件，请先将旧版 .xls 另存为 .xlsx。")
    if not 0 <= column_index < 16384:
        raise CertificateError("姓名列编号必须介于 1 和 16384 之间。")
    try:
        wb = load_workbook(excel_path, read_only=True, data_only=True)
        try:
            ws = wb.active
            if ws is None:
                raise CertificateError("Excel 中没有可读取的工作表。")
            names = []
            for (value,) in ws.iter_rows(
                min_row=2 if skip_header else 1,
                min_col=column_index + 1, max_col=column_index + 1, values_only=True,
            ):
                if value is None:
                    continue
                name = str(value).strip()
                if name:
                    names.append(name)
                    if max_names is not None and len(names) > max_names:
                        raise CertificateError(f"单次最多生成 {max_names} 份奖状，请拆分姓名表。")
            if not names:
                raise CertificateError("未找到有效姓名，请检查活动工作表、姓名列及标题行设置。")
            return names
        finally:
            wb.close()
    except CertificateError:
        raise
    except Exception as exc:
        raise CertificateError("无法读取 Excel，请检查文件是否损坏或加密。") from exc


def _paragraphs(shapes):
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _paragraphs(shape.shapes)
        if shape.has_text_frame:
            yield from shape.text_frame.paragraphs
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    if not cell.is_spanned:
                        yield from cell.text_frame.paragraphs


def _run_groups(paragraph):
    """Do not match across line breaks or fields between text runs."""
    group = []
    for run in paragraph.runs:
        if group and group[-1]._r.getnext() is not run._r:
            yield group
            group = []
        group.append(run)
    if group:
        yield group


def _replacement_plans(prs, placeholder):
    plans = []
    for slide in prs.slides:
        for paragraph in _paragraphs(slide.shapes):
            for runs in _run_groups(paragraph):
                texts = [run.text for run in runs]
                matches = list(re.finditer(re.escape(placeholder), "".join(texts)))
                if matches:
                    plans.append((runs, texts, matches))
    return plans


def _apply_plan(plan, name):
    runs, original, matches = plan
    texts = original.copy()
    ends = []
    for text in original:
        ends.append((ends[-1] if ends else 0) + len(text))
    # Reverse order keeps original offsets valid. A name inherits the first
    # character's formatting; surrounding text retains its own run styles.
    for match in reversed(matches):
        first = bisect_right(ends, match.start())
        last = bisect_right(ends, match.end() - 1)
        start = match.start() - (ends[first - 1] if first else 0)
        end = match.end() - (ends[last - 1] if last else 0)
        if first == last:
            texts[first] = texts[first][:start] + name + texts[first][end:]
        else:
            texts[first] = texts[first][:start] + name
            for index in range(first + 1, last):
                texts[index] = ""
            texts[last] = texts[last][end:]
    for run, text in zip(runs, texts):
        run.text = text


def replace_names_in_ppt(template_path, names_list, original_placeholder=PLACEHOLDER,
                         output_dir="批量生成的奖状"):
    """Parse the template once and reuse precomputed replacements for each name."""
    if not original_placeholder:
        raise CertificateError("占位符不能为空。")
    names = [str(name).strip() for name in names_list if name is not None and str(name).strip()]
    if not names:
        raise CertificateError("没有可生成的姓名。")
    try:
        prs = Presentation(template_path)
    except Exception as exc:
        raise CertificateError("无法读取 PPT 模板，请使用有效且未加密的 .pptx 文件。") from exc
    plans = _replacement_plans(prs, original_placeholder)
    if not plans:
        raise CertificateError(f"模板中未找到占位符 {original_placeholder}，请将它放入幻灯片文本框或表格。")
    output = Path(output_dir)
    output.mkdir(parents=True, exist_ok=True)
    generated = []
    for name in names:
        for plan in plans:
            _apply_plan(plan, name)
        safe_name = "".join(c for c in name if c.isalnum() or c in " -_").strip()[:80] or "未命名"
        stem = f"{safe_name}_奖状"
        counter = 0
        while True:
            path = output / f"{stem}{'_' + str(counter) if counter else ''}.pptx"
            try:
                stream = path.open("xb")
                break
            except FileExistsError:
                counter += 1
        try:
            with stream:
                prs.save(stream)
        except Exception:
            path.unlink(missing_ok=True)
            raise
        generated.append(str(path))
    return generated


def convert_ppt_to_pdf(ppt_files, pdf_output_dir):
    """Use a dedicated PowerPoint instance and release COM on every exit path."""
    if sys.platform != "win32":
        raise CertificateError("PDF 转换仅支持已安装 Microsoft PowerPoint 的 Windows 系统。")
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise CertificateError("PDF 转换需要 pywin32，请运行 python -m pip install pywin32。") from exc
    output = Path(pdf_output_dir).resolve()
    output.mkdir(parents=True, exist_ok=True)
    converted = []
    with _PDF_LOCK:
        pythoncom.CoInitialize()
        powerpoint = None
        try:
            powerpoint = win32com.client.DispatchEx("PowerPoint.Application")
            for ppt_file in ppt_files:
                presentation = None
                try:
                    presentation = powerpoint.Presentations.Open(
                        str(Path(ppt_file).resolve()), ReadOnly=True, WithWindow=False,
                    )
                    pdf = output / (Path(ppt_file).stem + ".pdf")
                    presentation.SaveAs(str(pdf), 32)
                    converted.append(str(pdf))
                finally:
                    if presentation is not None:
                        presentation.Close()
        except Exception as exc:
            raise CertificateError(
                f"PDF 转换失败（已完成 {len(converted)}/{len(ppt_files)} 份），"
                "请确认 Microsoft PowerPoint 可正常启动，或取消 PDF 选项后重试。"
            ) from exc
        finally:
            try:
                if powerpoint is not None:
                    try:
                        powerpoint.Quit()
                    except Exception as exc:
                        raise CertificateError("PowerPoint 未能正常退出，请检查应用状态后重试。") from exc
            finally:
                pythoncom.CoUninitialize()
    return {"converted_count": len(converted), "files": converted}


def _choose_file(suffix, label):
    files = sorted(path for path in Path.cwd().iterdir() if path.suffix.lower() == suffix)
    for index, path in enumerate(files, 1):
        print(f"{index}. {path.name}")
    choice = input(f"请选择{label}编号或输入文件路径: ").strip().strip('"')
    if choice.isdigit() and 1 <= int(choice) <= len(files):
        return str(files[int(choice) - 1])
    if not choice or (choice.isdigit() and files):
        raise CertificateError("无效的文件选择。")
    return choice


def main(argv=None):
    # Windows redirected streams may default to cp1252, which cannot encode
    # Chinese status messages. Configure only CLI-owned streams, not imports.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="backslashreplace")
    parser = argparse.ArgumentParser(description="批量生成个性化 PPT 奖状")
    parser.add_argument("--template", "-t", help="PPT 模板路径 (.pptx)")
    parser.add_argument("--excel", "-e", help="Excel 路径 (.xlsx)")
    parser.add_argument("--output-dir", "-o", default="批量生成的奖状", help="输出目录")
    parser.add_argument("--pdf", action="store_true", help="同时转换为 PDF")
    parser.add_argument("--column", type=int, default=1, help="姓名列编号，从 1 开始")
    parser.add_argument("--no-header", action="store_true", help="从第一行读取（没有标题行）")
    args = parser.parse_args(argv)
    try:
        template = args.template or _choose_file(".pptx", "模板")
        excel = args.excel or _choose_file(".xlsx", "姓名表")
        names = get_names_from_excel(excel, args.column - 1, skip_header=not args.no_header)
        files = replace_names_in_ppt(template, names, output_dir=args.output_dir)
        print(f"成功生成 {len(files)} 份 PPT，保存在 {Path(args.output_dir).resolve()}")
        if args.pdf:
            result = convert_ppt_to_pdf(files, str(args.output_dir) + "PDF")
            print(f"成功转换 {result['converted_count']} 份 PDF。")
        return 0
    except (CertificateError, OSError, EOFError) as exc:
        print(f"错误: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
