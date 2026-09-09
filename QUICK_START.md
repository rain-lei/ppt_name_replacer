# 快速开始

需要 Python 3.10+。

```bash
python -m pip install -r requirements.txt
python run.py
```

打开 <http://127.0.0.1:5000>。Windows 可直接双击 `start.bat`。

1. 上传包含 `<<name>>` 的 PPTX 模板。
2. 上传 XLSX 姓名表（默认活动工作表第一列、第二行起）。
3. 按需设置姓名列和“没有标题行”。
4. 点击“生成并下载奖状”，保存 ZIP；若下载未开始，点击再次下载链接。

旧版 XLS 请先另存为 XLSX。单次上传总大小最多 16 MB、最多 1,000 份奖状。
PDF 选项仅适用于已安装 Microsoft PowerPoint 的 Windows。

命令行：

```bash
python src/optimized_ppt_certificates.py -t 模板.pptx -e 姓名.xlsx -o 生成结果
```

更多参数和限制见 [README](README.md)。
