# Dedup MVP - DOCX 查重工具

快速比较两个 Word 文档的重复内容（文本 + 图片），支持将重复章节**标红高亮导出为 Word**。

## 快速开始

```bash
# 创建虚拟环境
python -m venv .venv
.venv\Scripts\activate   # Windows
# source .venv/bin/activate  # Mac/Linux

# 安装依赖
pip install -r requirements.txt

# CLI 比对（默认输出 HTML 报告 + 标红 Word）
python -m src.cli fileA.docx fileB.docx

# 仅标红文档 A
python -m src.cli fileA.docx fileB.docx --word-output a

# 启动 GUI
python -m src.gui.main_window
```

## CLI 用法

```bash
# 基本用法
python -m src.cli docA.docx docB.docx

# 自定义输出
python -m src.cli docA.docx docB.docx -o report.md

# JSON 输出
python -m src.cli docA.docx docB.docx --json

# 自定义参数
python -m src.cli docA.docx docB.docx --min-len 10 --similarity-threshold 20

# Word 标红输出选项
python -m src.cli docA.docx docB.docx --word-output both   # A 和 B 都标红（默认）
python -m src.cli docA.docx docB.docx --word-output a      # 仅标红文档 A
python -m src.cli docA.docx docB.docx --word-output b      # 仅标红文档 B
```

## 参数说明

- `--min-len`: 最小重复片段长度（默认 8）
- `--similarity-threshold`: 段落相似度阈值（默认 15%）
- `--json`: 输出 JSON 格式
- `-o`: 指定输出文件路径
- `--word-output {a,b,both}`: 标红 Word 输出目标，默认 `both`（A 和 B 均输出）

| 查看打包大小 | `dir dist\` | |


## GUI 用法

```bash
python -m src.gui.main_window
```

GUI 界面提供完整操作：
- **文档选择**：浏览并选择文档 A 和文档 B
- **输出配置**：选择「仅标红 A」「仅标红 B」或「A 和 B 都标红」
- **查重执行**：点击「开始查重」实时显示进度
- **报告查看**：完成后自动打开 HTML 报告，同时生成标红 Word 文件

## 标红效果

导出文档中，重复文本会被保留原有格式**并以红色字体标出**，便于审阅与修订。

| 原文档 | 标红文档 |
|--------|----------|
| 黑色字体段落 | 重复部分显示为红色字体，非重复部分保持原色 |

## 打包发布

### 前置条件

```bash
pip install pyinstaller
```

### 一键打包

```bash
python build_exe.py
```

生成两个独立可执行文件：

| 文件 | 大小 | 用途 |
|------|------|------|
| `dist/dedup.exe` | ~30 MB | 命令行查重（含 `--html` 参数） |
| `dist/dedup-gui.exe` | ~60 MB | 图形界面查重（含 HTML 报告按钮） |

### 手动打包

```bash
# 生成 spec
pyinstaller --onefile --console --name dedup --paths . cli_bootstrap.py
pyinstaller --onefile --windowed --name dedup-gui --paths . gui_bootstrap.py
```

### 发布内容

`dist/` 目录可直接压缩分发，无需 Python 环境。

## 运行测试

```bash
pytest tests/ -v
```

## 项目结构

```
├── src/
│   ├── core/
│   │   ├── dedup.py        # 核心比对逻辑
│   │   ├── loader.py       # 文档加载
│   │   ├── report_html.py  # HTML 报告生成
│   │   └── report_docx.py  # Word 标红导出
│   ├── gui/
│   │   └── main_window.py  # PyQt GUI
│   └── cli.py              # CLI 入口
├── tests/
│   ├── test_dedup_basic.py
│   └── test_dedup_core.py
├── requirements.txt
└── README.md
```
