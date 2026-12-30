# Rich Text Parsing Enhancement

**Date:** 2026-02-15
**Status:** Approved
**Scope:** `converter/utils.py`, `converter/engine.py`

## Problem

The `HtmlTextParser` uses regex-based tag splitting with no format stack. This causes:

- Nested styles to bleed (closing `</font>` does not restore previous state).
- Lists (`<ul>`, `<ol>`, `<li>`) to be stripped entirely.
- Block elements (`<div>`, `<p>`) to lose their style attributes.
- All text to land in a single PowerPoint paragraph regardless of HTML structure.
- HTML entities (`&amp;`, `&nbsp;`) to pass through unprocessed.

## Solution

Replace the regex splitter with a `html.parser.HTMLParser` subclass. This provides proper open/close callbacks, entity decoding, and a natural place to maintain a format stack.

### Return structure

The parser returns a list of paragraphs, each containing runs:

```python
[
    {
        "runs": [
            {"text": "Hello ", "bold": True, "italic": False,
             "underline": False, "color": "#000000", "size": None}
        ],
        "indent_level": 0,
        "bullet": None  # or "bullet" or "number"
    }
]
```

### Format stack

Each opening tag (`<b>`, `<font>`, `<span>`, etc.) pushes the current format state onto a stack. The corresponding closing tag pops the stack. This correctly handles arbitrary nesting depth.

### Block elements

`<div>`, `<p>`, `<br>`, `<h1>`-`<h6>` start a new paragraph. Their inline style attributes (colour, size, alignment) apply to subsequent runs until the block closes.

### Lists

- `<ul>` enters an unordered list context; each `<li>` starts a paragraph prefixed with `\u2022 `.
- `<ol>` enters an ordered list context; each `<li>` starts a paragraph prefixed with `1. `, `2. `, etc.
- Nested lists increment `indent_level`.

### Engine changes

`_apply_text()` iterates the paragraph list, calling `tf.add_paragraph()` for each entry beyond the first (the first paragraph already exists from `tf.paragraphs[0]`). List items receive left-alignment and `pPr` level for indentation.

## Out of scope

- Font family mapping.
- Table rendering.
- Image embedding in labels.
- CSS class-based styling.

## Files changed

| File | Change |
|------|--------|
| `converter/utils.py` | Replace `HtmlTextParser` with stack-based parser |
| `converter/engine.py` | Update `_apply_text()` for multi-paragraph + list indentation |
