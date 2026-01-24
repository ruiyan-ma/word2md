# Word to Markdown Converter

A Python script that converts Microsoft Word (.docx) files to Markdown format.

## Features

- **Text Formatting**: Bold, italic, strikethrough
- **Multi-level Lists**: Preserves list structures with proper indentation (unordered)
- **Code Blocks**: Automatically detects code sections and wraps them in code blocks
- **Images**: Skips images (PNG, JPEG, EMF, Visio) and leave placeholders
- **Simple Tables**: GFM (GitHub Flavored Markdown) format
- **Complex Tables**: HTML format, for table with merged cells, nested tables, and images
- **Special Symbols**: Wingdings arrows, Greek letters (α β γ ... ), math operators (± × ÷ √ ∑ ∫ ...)

## Installation

Create a virtual environment:
```bash
python3 -m venv .venv
source .venv/bin/activate  # Linux/macOS
# .venv\Scripts\activate     # Windows
```

Install dependencies: 

```bash
pip install -r requirements.txt
```

## Usage

```bash
python word2md.py <input.docx> [output.md]
```

- `<input.docx>` - Required. Path to the Word document to convert.
- `[output.md]` - Optional. Output path. Defaults to `<input>.md` in the same directory.

**Examples:**

```bash
# Convert with default output name
python word2md.py document.docx

# Specify output file
python word2md.py document.docx output/result.md
```

## Output Format

### Text Formatting

| Word Format | Markdown Output |
|-------------|-----------------|
| **Bold** | `**text**` |
| *Italic* | `*text*` |
| ~~Strikethrough~~ | `~~text~~` |
| Soft line break (Shift+Enter) | `<br>` |

### Lists

Multi-level lists are converted to unordered lists with 4-space indentation per level:

```markdown
- Level 0 item
    - Level 1 item
        - Level 2 item
```

### Code Blocks

Paragraphs using Courier New font are wrapped in fenced code blocks:

~~~markdown
```
code here
```
~~~

### Images

Images in paragraphs are represented as:

```markdown
![IMAGE](PLACEHOLDER)
```

Images in HTML table cells are represented as:

```html
<img src="PLACEHOLDER" alt="IMAGE">
```

Search for `PLACEHOLDER` in the output to locate and replace with actual image paths.

#### Figure Captions

Text like "Figure 1 Block diagram" is converted to:

```markdown
![Figure 1 Block diagram](images/Block_diagram.png)
```

### Tables

**Simple tables** use GFM format:

```markdown
| Header 1 | Header 2 |
| --- | --- |
| Data 1 | Data 2 |
```

**Complex tables** (merged cells, nested tables, or images) use HTML:

```html
<table><tr><th rowspan="2">Merged</th><th>Header</th></tr><tr><td>Data</td></tr></table>
```

## Limitations

The following features are **not supported**:

- **Ordered lists**: Converted to unordered lists (`-`)
- **Hyperlinks**: URL is lost, only text is preserved
- **Underline, superscript, subscript**: No native Markdown support
- **Math formulas (OMML)**: Not converted
- **Footnotes, endnotes, TOC**: Not converted
- **Comments, track changes**: Not converted
- **SmartArt, charts, shapes**: Not converted

## License

MIT
