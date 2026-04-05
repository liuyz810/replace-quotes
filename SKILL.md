---
name: replace-quotes
description: 当用户需要将文档中的英文直引号 "" 替换为中文弯引号 "" 时调用
---

# Replace Quotes

## Overview

Replace straight English quotation marks with proper paired Chinese quotation marks following the pattern: odd occurrences become left quote "", even occurrences become right quote "".

Supports multiple formats: Markdown, plain text, Word (.docx, .doc), and PDF.

## Parameters

| Parameter | Type | Required | Description |
|-----------|------|----------|-------------|
| `input_file` | string | Yes | Path to the input document |
| `output_file` | string | No | Path for the output document (default: overwrite input) |

## When to Use

- Converting markdown documents from English quotes to Chinese quotes
- Formatting academic papers, articles, or documentation in Chinese
- Documents showing "" instead of proper ""
- Batch processing multiple document formats

## Supported Formats

| Format | Extension | Notes |
|--------|-----------|-------|
| Markdown | `.md` | Full support |
| Plain text | `.txt`, `.csv`, `.json`, `.html`, `.yaml` | Full support |
| Word (modern) | `.docx` | Requires `python-docx` |
| Word (legacy) | `.doc` | Windows only, requires `pywin32` |
| PDF | `.pdf` | Limited support, see notes below |

## Implementation

### Quick Start: Use the Script

```bash
# Process any supported format
python scripts/replace_quotes.py input.docx
python scripts/replace_quotes.py input.pdf output.pdf
```

### Manual Implementation by Format

#### Text Files (.md, .txt, etc.)

```python
LEFT_QUOTE = '\u201c'   # "
RIGHT_QUOTE = '\u201d'  # "

# Read file
with open('document.md', 'r', encoding='utf-8') as f:
    content = f.read()

# Replace by odd/even pattern
result = []
count = 0
for char in content:
    if char == '"':
        count += 1
        result.append(LEFT_QUOTE if count % 2 == 1 else RIGHT_QUOTE)
    else:
        result.append(char)

# Write back
with open('document.md', 'w', encoding='utf-8') as f:
    f.write(''.join(result))
```

#### Word Documents (.docx)

```python
from docx import Document

LEFT_QUOTE = '\u201c'
RIGHT_QUOTE = '\u201d'

def replace_in_text(text):
    result = []
    count = 0
    for char in text:
        if char == '"':
            count += 1
            result.append(LEFT_QUOTE if count % 2 == 1 else RIGHT_QUOTE)
        else:
            result.append(char)
    return ''.join(result)

doc = Document('input.docx')

# Process paragraphs
for para in doc.paragraphs:
    if '"' in para.text:
        para.text = replace_in_text(para.text)

# Process tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            if '"' in cell.text:
                cell.text = replace_in_text(cell.text)

doc.save('output.docx')
```

#### Word Documents (.doc) - Windows Only

Requires Microsoft Word installed. Converts to .docx, processes, then converts back.

```python
# See scripts/replace_quotes.py for full implementation
# Uses win32com.client to interact with Word COM interface
```

#### PDF Files - 仅统计，不支持直接编辑

**警告：** 当前 PDF 支持仅限于统计引号数量。PDF 是展示格式，直接编辑会丢失格式，建议采用以下流程：

**推荐流程：** Convert PDF → DOCX → Process → Export PDF

```bash
# 1. 转换 PDF 为 DOCX
libreoffice --headless --convert-to docx input.pdf

# 2. 处理 DOCX
python scripts/replace_quotes.py input.docx

# 3. 导出回 PDF
libreoffice --headless --convert-to pdf output.docx
```

### Verification

```python
# Confirm replacement
print(f"Left quotes (8220): {content.count(LEFT_QUOTE)}")
print(f"Right quotes (8221): {content.count(RIGHT_QUOTE)}")
print(f"Remaining English quotes: {content.count(chr(34))}")
```

## Common Mistakes

| Mistake | Fix |
|---------|-----|
| Using literal characters instead of Unicode escapes | Always use `\u201c` and `\u201d` to avoid encoding issues |
| Not preserving original encoding | Always specify `encoding='utf-8'` when reading/writing |
| Assuming even number of quotes | Verify count is even before running; odd count indicates malformed input |
| In-place replacement without backup | Consider saving backup or verifying result before overwriting |

## Edge Cases

- **Nested quotes**: Chinese quotes don't nest; inner quotes may need different handling
- **Code blocks**: Preserve English quotes in code blocks unless formatting text content
- **Mixed documents**: Consider processing Chinese text sections separately

## Format-Specific Notes

### .docx Format
- Processes paragraphs, tables, headers, footers
- Preserves formatting and styles
- May not process embedded objects or complex layouts

### .doc Format (Windows Only)
- Requires Microsoft Word installed
- Temporarily converts to .docx for processing
- Slower due to COM automation overhead

### PDF Format
**Strong recommendation:** Convert PDF → DOCX first, process, then export to PDF.

Direct PDF editing limitations:
- PDF is a presentation format, not designed for editing
- Text extraction may lose formatting
- Layout analysis is complex
- Embedded fonts may cause issues

For production-quality results, use:
```bash
# 1. Convert PDF to DOCX
libreoffice --headless --convert-to docx input.pdf

# 2. Process DOCX
python scripts/replace_quotes.py input.docx

# 3. Export back to PDF
libreoffice --headless --convert-to pdf output.docx
```
