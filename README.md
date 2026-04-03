# wrod - 学术论文智能排版工具

> 面向本科生、硕士研究生毕业论文、期刊论文的全自动格式标准化、校验、修复与 PDF 导出工具

## 🎯 核心定位

- **非通用办公**：仅面向学术论文排版，不包含日常办公功能
- **标准遵循**：GB/T 7713.1—2025、GB/T 7714—2025、GB/T 3179—2009
- **双格式输出**：排版后 `.docx` + 合规 `PDF/A-1a`（字体全嵌入、无乱码）

## 📋 支持的论文类型

| 类型 | 适用场景 | 行距标准 |
|------|----------|----------|
| 本科论文 | 毕业论文 | 22pt 固定行距 |
| 硕士论文 | 学位论文 | 24pt 固定行距 |
| 期刊论文 | 核心/普通期刊 | 1.5 倍行距 |

## 🚀 快速开始

### 🖥️ 图形界面（推荐新手）

**Windows 用户**：
1. 双击 `启动 wrod 图形界面.bat`
2. 选择 Word 文档
3. 点击"开始排版"

**macOS/Linux 用户**：
```bash
chmod +x start_gui.sh
./start_gui.sh
```

> 💡 提示：首次启动会自动安装依赖，等待即可

---

### 💻 命令行模式（批量处理）

```bash
# 安装依赖
pip install -r requirements.txt

# 排版本科论文
python main.py --template undergraduate input.docx

# 排版硕士论文 + 导出 PDF
python main.py --template master input.docx --export-pdf

# 批量处理
for file in *.docx; do python main.py --template undergraduate "$file"; done
```

## 📁 项目结构

```
wrod/
├── main.py              # 主程序入口（命令行）
├── gui.py               # 图形界面（Tkinter）
├── config.py            # 排版规则配置
├── formatter.py         # 核心排版逻辑
├── references.py        # 参考文献处理 (GB/T 7714)
├── pdf_export.py        # PDF 导出
├── requirements.txt     # 依赖列表
├── README.md            # 项目说明
└── docs/
    ├── 使用手册.md
    └── 快速开始.md
```

## ⚙️ 核心功能

- ✅ 结构校验与修复（检测模块完整性、顺序）
- ✅ 样式批量替换（一键应用模板）
- ✅ 参考文献智能格式化（GB/T 7714-2025）
- ✅ 目录自动生成与刷新
- ✅ PDF/A-1a 导出（字体全嵌入）
- ✅ 格式错误检测报告

## 📄 许可证

MIT License

---

**作者**：蓝天苍猫 🐱  
**适用**：Windows 10/11, Python 3.8+
