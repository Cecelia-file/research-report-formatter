# Research Report Formatter

一键将桌面上的 `gtm初稿.docx` 按研报规则排版，并在桌面生成 `格式化_gtm初稿.docx`。

## 功能

- 原文件不做修改
- 正文统一为微软雅黑四号
- 标题按层级加粗排版
- 图片段落自动居中
- 正文中冒号前的逻辑标签自动加粗

## 使用方法

1. 将待排版文件放到桌面，并命名为 `gtm初稿.docx`
2. 运行：

```bash
python3 format_research_report.py
```

3. 桌面会生成 `格式化_gtm初稿.docx`

## 依赖

```bash
pip3 install python-docx
```
