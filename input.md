# Comprehensive Markdown Test Document

This document serves as a test case for all currently supported Markdown features in the `md_to_doc` converter.

## Headings

# This is an H1 Heading
## This is an H2 Heading
### This is an H3 Heading

## Paragraphs and Line Breaks

This is a regular paragraph. It spans multiple lines
and demonstrates how normal text flows.

This paragraph has a soft line break.  
The text after the two spaces should appear on a new line within the same paragraph.

## Text Formatting

This text is **bold** using asterisks.
This text is __bold__ using underscores.

This text is *italic* using asterisks.
This text is _italic_ using underscores.

This text is ***bold and italic***.

This text is ~~strikethrough~~.

This is an inline `code snippet`.

## Code Blocks

```python
def greet(name):
    print(f"Hello, {name}!")

greet("World")
```

## Blockquotes

> This is a blockquote.
> It can span multiple lines.
> > This is a nested blockquote.

## Lists

### Unordered List

- Item one
  - Nested item one
    - Double nested item
- Item two
  - Another nested item

### Ordered List

1. First item
   1. Nested first item
      1. Double nested first item
2. Second item
   1. Another nested second item

## Links and Images

Here is an [inline link to Google](https://www.google.com).

Here is an image:
![Python Logo](https://www.python.org/static/community_logos/python-logo-master-v3-TM.png)

Here is an image with specified dimensions (2x1.5 inches):
![Another Python Logo](https://www.python.org/static/community_logos/python-logo-master-v3-TM.png =2x1.5)

## Horizontal Rule

---

## Reference-style Link (Not yet implemented)

This is a [reference-style link][md-guide].

[md-guide]: https://www.markdownguide.org/basic-syntax/ "Markdown Guide"
