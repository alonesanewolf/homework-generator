# 大学作业自动生成工具

使用 `python-docx` 批量生成格式统一的 Word 作业文档。

## 项目结构

```
homework-generator/
├── build_all.py         # 批量生成全部课程作业（9门课×2次=18个文档）
├── build_single.py      # 单次作业生成示例
├── tools/               # 调试与修复工具
│   ├── fix_parens.py    # 检测 add_code_box 缺失闭合括号
│   ├── fix_parens2.py   # 更精确的括号修复
│   ├── fix_parens3.py   # 清理误添加的独立括号
│   └── fix_final.py     # 终端修复脚本
├── requirements.txt
└── README.md
```

## 功能特性

- **批量生成**：一键生成全部课程作业 Word 文档
- **格式统一**：宋体小四正文、黑体标题、标准页边距
- **代码高亮**：使用表格模拟代码框（Consolas 9pt）
- **自动编号**：支持标题层级、段落缩进、行间距控制

## 快速开始

### 环境要求

- Python 3.7+
- pip

### 安装

```bash
pip install -r requirements.txt
```

### 使用

**批量生成全部作业**：

```bash
python build_all.py
```

文档将输出到 `./output/` 目录下各课程子文件夹中。

**生成单次作业**：

```bash
python build_single.py
```

## 自定义

修改 `build_all.py` 顶部的配置：

```python
BASE = r"./output"          # 输出目录
STUDENT = "X班-学号-姓名"    # 学生信息
```

## 文档格式规范

| 元素 | 字体 | 字号 | 说明 |
|------|------|------|------|
| 顶部学号姓名 | 黑体 | 16pt 加粗 | 居中 |
| 作业名称 | 宋体 | 12pt | 首行 |
| 作业内容 | 宋体 | 12pt 加粗 | 标题标签 |
| 一级标题 | 黑体 | 16pt 加粗 | |
| 二级标题 | 宋体 | 12pt 加粗 | |
| 正文 | 宋体 | 12pt | 1.5倍行距 |
| 代码框 | Consolas | 9pt | 表格样式 |

## License

MIT
