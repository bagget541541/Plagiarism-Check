# Changelog

## [1.2.0] - 2026-06-06

### 新增

- **Word 标红导出**：重复章节以红色字体标记后导出为 .docx 文件，保留原格式
- **CLI `--word-output` 参数**：支持 `a`（仅标红 A）/ `b`（仅标红 B）/ `both`（默认，两者均输出）
- **GUI 输出配置**：新增单选按钮组，查重前可选择标红目标文档
- **`src/core/report_docx.py`**：Run 级别拆分标记引擎，精确标注重复文本区间

### 变更

- `CompareResult` 新增 `docx_path_a` / `docx_path_b` 字段供 Word 导出定位源文件

## [1.1.0] - 2026-05-17

### 改进

- 优化构建流程：修复 --add-data 重复问题
- 嵌入图标到 GUI exe
- CLI exe 排除 PyQt5 减小体积（~41MB → ~8MB）
- 添加 --noconfirm 避免构建卡住
- 添加 exe 版本信息（文件属性可见）

### 新增

- 创建 CHANGELOG.md 版本追踪

### 修复

- 无代码变更，仅构建流程优化

## [1.0.0] - 2026-04-XX

### 初始版本

- CLI 查重功能（文本 + 图片）
- PyQt5 图形界面
- Markdown / JSON / HTML 报告输出
- 一键打包脚本
