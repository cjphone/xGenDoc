# xGenDoc

**A lightweight, open-source editor for Microsoft Word (`.docx`) documents — no Microsoft Word required.**

xGenDoc lets you open, edit and save `.docx` files with a simple, familiar interface. It focuses on the everyday essentials and is careful to **keep everything it can't edit exactly as it was**, so pictures, equations, headers and footers survive a round-trip untouched.

> Status: early development. Feedback, bug reports and pull requests are very welcome!

---

## Features

**Text formatting**
- Bold, italic, underline
- Font size, font color and highlight color
- Paragraph styles: Normal, Title, Subtitle, Heading 1–3, Quote
- Alignment: left, center, right, justify
- Bulleted and numbered lists with indent / outdent
- Manual line breaks (`Shift+Enter`, shown as `↵`)

**Tables**
- Insert tables and edit cell text
- Insert / delete rows and columns, delete tables (right-click a cell)
- Select cells: `Shift`+click selects a block, `Ctrl`+click adds/removes a cell, or right-click → *Select row / column / table* (`Esc` clears)
- Cell background color: right-click → *Cell shading...* colors the selected cells (or just the clicked one)

**Editing**
- Undo / redo, cut / copy / paste, select all, find
- Copy & paste inside xGenDoc keeps the exact formatting
- Paste formatted content (HTML) and images from other applications
- Print

**Safe round-trip** — content that can't be edited safely is preserved unchanged when saving:
pictures, charts, equations, fields (e.g. table of contents), footnotes, text boxes, headers and footers.

## Requirements

- Python **3.9+** with Tkinter (included in the standard Windows/macOS Python installers)
- [python-docx](https://pypi.org/project/python-docx/)
- [Pillow](https://pypi.org/project/pillow/) (for pictures)

## Installation

```bash
git clone https://github.com/cjphone/xGenDoc.git
cd xGenDoc
pip install -r requirements.txt
```

> On Linux you may need to install Tkinter separately, e.g. `sudo apt install python3-tk`.

## Usage

```bash
python xgendoc.py                 # start with an empty document
python xgendoc.py report.docx     # open an existing document
```

**Windows:** double-click `xGenDoc.bat`, or drag a `.docx` file onto it.

### Keyboard shortcuts

| Action | Shortcut |
|---|---|
| New / Open / Save | `Ctrl+N` / `Ctrl+O` / `Ctrl+S` |
| Save As | `Ctrl+Shift+S` |
| Print | `Ctrl+P` |
| Undo / Redo | `Ctrl+Z` / `Ctrl+Y` |
| Cut / Copy / Paste | `Ctrl+X` / `Ctrl+C` / `Ctrl+V` |
| Select all | `Ctrl+A` |
| Find | `Ctrl+F` |
| Bold / Italic / Underline | `Ctrl+B` / `Ctrl+I` / `Ctrl+U` |
| Bulleted list | `Ctrl+Shift+L` |
| Numbered list | `Ctrl+Shift+N` |
| Increase indent | `Ctrl+M` (or `Tab` in a list) |
| Decrease indent | `Ctrl+Shift+M` (or `Shift+Tab`) |
| Line break | `Shift+Enter` |

## Limitations

xGenDoc is intentionally minimal. It is **not** a full replacement for Microsoft Word:

- Headers, footers, pictures, charts, equations and fields are preserved but cannot be edited.
- No track changes, comments, page layout view or spell checking (yet).
- Very complex documents may display simplified formatting.

Always keep a backup of important documents.

## Contributing

Contributions are welcome!

1. Fork the repository and create a branch: `git checkout -b my-feature`
2. Make your changes and test them with a few real `.docx` files
3. Commit and open a pull request describing what you changed and why

Found a bug or have an idea? Please [open an issue](../../issues) — attaching a sample `.docx` (without private content) helps a lot.

## License

xGenDoc is released under the [MIT License](LICENSE).

xGenDoc is an independent project and is not affiliated with or endorsed by Microsoft. "Microsoft Word" is a trademark of Microsoft Corporation.
