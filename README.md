# Replace Quotes

将文档中的英文直引号 `""` 批量替换为中文弯引号 `""`。

## 快速开始

```bash
# 安装依赖
pip install -r requirements.txt

# 处理单个文件
python scripts/replace_quotes.py input.md
python scripts/replace_quotes.py input.docx output.docx
```

## 支持格式

| 格式 | 扩展名 | 说明 |
|------|--------|------|
| Markdown | `.md` | 完全支持 |
| 纯文本 | `.txt`, `.csv`, `.json`, `.html`, `.yaml` | 完全支持 |
| Word (现代) | `.docx` | 需要 `python-docx` |
| Word (旧版) | `.doc` | Windows 专用，需要 `pywin32` |
| PDF | `.pdf` | 仅统计，不支持直接编辑 |

## 工作原理

采用奇偶替换策略：第1个 `"` 替换为左引号 `"`，第2个替换为右引号 `"`，以此类推。

## 依赖安装

```bash
# 基础依赖（所有平台）
pip install python-docx pypdf reportlab

# Windows 专用（处理 .doc 文件）
pip install pywin32
```

## 作为 Claude Skill 使用

此工具设计为 Claude Code 的 Skill 使用。当用户需要将文档中的英文引号转换为中文引号时，Claude 会自动调用此 Skill。

详见 [SKILL.md](SKILL.md)。

## License

MIT
