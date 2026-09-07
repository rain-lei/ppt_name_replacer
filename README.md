# PPT 奖状批量生成工具

从 Excel 姓名表批量生成个性化 PPT 奖状，可通过本地网页下载 ZIP，也可使用命令行。

## 功能

- 固定占位符 `<<name>>`，支持被拆成多个文本片段的占位符、组合形状及表格。
- 保留周围文本及模板格式；替换姓名继承占位符第一个字符的字体、字号与颜色。
- 每批只解析一次 PPT 模板；Excel 使用流式逐行读取。
- 支持选择姓名列、有标题／无标题表格，不再丢弃超过 10 个字符的姓名。
- 保留重复姓名，每份文件自动编号，不覆盖已有 PPT。
- 网页生成后自动下载 ZIP，支持再次下载和清晰的失败提示。
- 可选 PDF 转换，使用独立 PowerPoint 实例并释放 COM 资源。

## 安装和启动

需要 **Python 3.10+**。仅生成 PPT 时可在 Windows、macOS、Linux 使用。
PDF 转换需要 **Windows + Microsoft PowerPoint**；Windows 下依赖会同时安装 pywin32。

```bash
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS / Linux
# source .venv/bin/activate
python -m pip install -r requirements.txt
python run.py
```

打开 <http://127.0.0.1:5000>。Windows 也可双击 `start.bat`，自动建立虚拟环境并启动网页服务。

## 准备文件

1. PPT 模板必须为 `.pptx`。在幻灯片文本框、组合形状中的文本框或表格中放入 `<<name>>`。
2. 姓名表必须为 `.xlsx`。默认读取**活动工作表第一列，从第二行开始**，第一行视为标题。
3. 无标题时勾选“从第一行开始读取”；姓名在 B 列时将姓名列设为 2。
4. 网页上传总请求大小最多 16 MB，单次最多 1,000 个有效姓名。空白行会跳过。

不支持旧版 `.xls`，请先另存为 `.xlsx`。公式姓名读取 Excel 上次保存的计算结果；请先在 Excel 中计算并保存，或粘贴为值。

占位符必须处于同一段连续文本中，不跨段落或换行。图片、图表、SmartArt、母版和备注中的文字不在替换范围。较长姓名可能超出原文本框，请自行调整模板字号或宽度。

## 命令行

```bash
# 交互选择文件
python src/optimized_ppt_certificates.py

# 完整参数不会额外询问 PDF，适合脚本调用
python src/optimized_ppt_certificates.py -t 模板.pptx -e 姓名.xlsx -o 生成结果

# 姓名在第二列，无标题，并生成 PDF
python src/optimized_ppt_certificates.py -t 模板.pptx -e 姓名.xlsx --column 2 --no-header --pdf
```

| 参数 | 含义 |
| --- | --- |
| `-t / --template` | PPTX 模板路径 |
| `-e / --excel` | XLSX 姓名表路径 |
| `-o / --output-dir` | 输出目录，默认“批量生成的奖状” |
| `--column` | 姓名列，从 1 开始 |
| `--no-header` | 从第一行读取 |
| `--pdf` | 同时转换 PDF |

PDF 保存到与 PPT 目录同级的“输出目录名PDF”目录。遇到读取、生成或转换错误时，命令行返回非零退出码。生成过程中发生磁盘错误时，之前已完成的 PPT 会保留；PDF 转换失败时，命令行已生成的 PPT 也会保留。

## Web 接口

`POST /generate`，以 `multipart/form-data` 提交：

- `template`：PPTX 文件；`excel`：XLSX 文件。
- 可选 `output_dir`：ZIP 内文件夹名称，不能包含路径或特殊字符。
- 可选 `column`：姓名列，默认 `1`。
- 可选 `no_header=true`、`convert_to_pdf=true`。

成功返回 ZIP 二进制附件，并通过 `X-Certificate-Count` 响应头提供生成数量；**不再返回原来的成功 JSON**。
错误返回 JSON `{"error": "..."}` 和 400、413 或 500 状态码。PDF 请求失败时返回错误，不返回不完整压缩包；可取消 PDF 选项重新生成。

上传文件和中间文件在请求处理后清理，下载 ZIP 在响应关闭后释放。较大的 ZIP 会暂存磁盘，避免全部占用服务端内存。默认仅监听本机地址，关闭调试模式；这是本地工具，未实现公网服务所需的身份认证与后台任务队列。

## 测试

```bash
python -m unittest discover -s tests -v
```

覆盖实际 XLSX/PPTX 读写、跨文本片段替换及格式、组合形状和表格、重名、ZIP 下载、路径校验、错误响应、命令行，以及模拟 COM 的资源释放。CI 在 Windows 和 Linux 上执行测试。真实 PDF 转换还需在已安装 PowerPoint 的 Windows 上验证。

详见 [快速开始](QUICK_START.md) 和 [使用说明](docs/HOW_TO_USE.md)。
