# 如何运行PPT奖状批量生成工具

## 快速开始

### 1. 安装依赖
```bash
pip install -r requirements.txt
```

### 2. 启动Web服务器
```bash
python run.py
```

### 3. 访问应用
打开浏览器并访问：`http://127.0.0.1:5000`

## 使用步骤

1. 上传PPT模板文件（包含 `<<name>>` 占位符）
2. 上传Excel数据文件（包含姓名列表）
3. 选择是否同时转换为PDF
4. 点击"生成奖状"按钮

## 命令行使用

如果不使用Web界面，可以直接运行：
```bash
python src/optimized_ppt_certificates.py
```

## 系统要求

- Python 3.6+
- 如需PDF转换功能，需要安装Microsoft PowerPoint