# PPT奖状批量生成工具

此工具可以从Excel文件中读取姓名，并将它们批量填充到PPT模板中，生成个性化的奖状，还支持批量转换为PDF。

## 使用方法

### 基本用法
1. 准备好PPT模板文件，确保其中有一个明确的姓名占位符 `<<name>>`
2. 准备好Excel文件，包含需要生成奖状的人员姓名
3. 在命令行运行：
   ```
   python optimized_ppt_certificates.py
   ```

   脚本会提示您选择模板和Excel文件

### 高级用法
您也可以使用命令行参数指定文件和选项：
- 指定模板和Excel文件：
  ```
  python optimized_ppt_certificates.py --template my_template.pptx --excel my_data.xlsx
  ```

- 指定输出目录和启用PDF转换：
  ```
  python optimized_ppt_certificates.py --output-dir "我的证书" --pdf
  ```

## 参数说明
- `--template` 或 `-t`: 指定PPT模板文件路径
- `--excel` 或 `-e`: 指定Excel数据文件路径
- `--output-dir` 或 `-o`: 指定输出目录（默认为"批量生成的奖状"）
- `--pdf`: 启用PPT到PDF转换功能

**注意：脚本会自动使用 `<<name>>` 作为占位符，无需额外指定。**

## 功能特点

- 保留PPT中的原有格式（字体、颜色、大小等）
- 自动查找并替换 `<<name>>` 占位符
- 自动处理文件名冲突
- 生成的文件名基于每个人的姓名
- 可选的批量转换为PDF功能，便于分发和打印

## 注意事项

- 如需使用PDF转换功能，需确保系统已安装Microsoft PowerPoint
- 请在运行脚本前确保PPT模板文件和Excel文件位于当前目录
- Excel文件的第一列应包含姓名信息
- 生成的奖状会保存在指定的输出目录中
- 如启用PDF转换，PDF文件会保存在"输出目录名PDF"子目录中