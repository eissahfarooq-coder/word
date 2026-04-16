# word

A lightweight Python utility for reading and editing Microsoft Word (`.docx`) files using the [`python-docx`](https://python-docx.readthedocs.io/) library.

---

## Requirements

- Python 3.8+
- `python-docx` (install via the steps below)

---

## Installation

```bash
pip install -r requirements.txt
```

---

## Quick start

```python
from word_editor import open_document, save_document, get_text, replace_text, add_paragraph

# 1. Open an existing document
doc = open_document("my_document.docx")

# 2. Print all text
print(get_text(doc))

# 3. Replace text throughout the document
replace_text(doc, "old phrase", "new phrase")

# 4. Append a new paragraph (optional formatting)
add_paragraph(doc, "This line was added by Python.", bold=True, font_size=12)

# 5. Save (overwrite or write to a new file)
save_document(doc, "my_document_edited.docx")
```

Run the built-in demo with:

```bash
python word_editor.py
```

---

## API reference

### `open_document(path) → Document`
Open a `.docx` file and return a `Document` object.

### `save_document(doc, path)`
Save the `Document` object to the given path.

### `get_text(doc) → str`
Return all paragraph text joined by newlines.

### `list_paragraphs(doc) → list[str]`
Return a list of paragraph strings (including empty ones).

### `replace_text(doc, old, new, *, regex=False) → int`
Replace every occurrence of `old` with `new` across all paragraphs.  
Set `regex=True` to treat `old` as a regular-expression pattern.  
Returns the number of replacements made.

### `add_paragraph(doc, text, *, style=None, bold=False, italic=False, font_size=None, font_color=None)`
Append a new paragraph to the document with optional formatting.  
`font_color` is an `(R, G, B)` tuple, e.g. `(255, 0, 0)` for red.

### `set_paragraph_text_at(doc, index, text)`
Overwrite the text of the paragraph at position `index` (0-based).

### `delete_paragraph_at(doc, index)`
Remove the paragraph at position `index` from the document.

---

## Example: targeted paragraph editing

```python
from word_editor import open_document, save_document, list_paragraphs, set_paragraph_text_at, delete_paragraph_at

doc = open_document("report.docx")

# See all paragraphs with their indices
for i, text in enumerate(list_paragraphs(doc)):
    print(i, repr(text))

# Edit paragraph 2
set_paragraph_text_at(doc, 2, "Revised paragraph text.")

# Delete paragraph 5
delete_paragraph_at(doc, 5)

save_document(doc, "report_revised.docx")
```