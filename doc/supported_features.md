# Supported Markdown Features

This document outlines the Markdown syntax currently supported by the `md_to_doc` converter.

## Block-level Elements

*   **Headings**:
    *   H1 (`# Heading 1`)
    *   H2 (`## Heading 2`)
    *   H3 (`### Heading 3`)
*   **Paragraphs**: Text separated by one or more blank lines.
*   **Line Breaks**: Two or more spaces at the end of a line (`  `).
*   **Blockquotes**: Lines starting with `> `. Multi-line blockquotes are supported.
*   **Lists**:
    *   **Unordered Lists**: Items starting with `- `. Basic nesting based on indentation is supported.
    *   **Ordered Lists**: Items starting with `1. `. Basic nesting based on indentation is supported.
*   **Fenced Code Blocks**: Code blocks enclosed by triple backticks (```` ``` ````). The content inside will be rendered in a monospaced font.
*   **Horizontal Rules**: Three or more dashes (`---`) on a new line.

## Span-level Elements

*   **Bold Text**:
    *   `**bold text**`
    *   `__bold text__`
*   **Italic Text**:
    *   `*italic text*`
    *   `_italic text_`
*   **Bold and Italic Text**:
    *   `***bold and italic text***`
*   **Strikethrough Text**: `~~strikethrough text~~`
*   **Code Snippets**: Inline code enclosed by backticks (`` `code` ``).
*   **Links**: Inline links using `[link text](URL)`.
*   **Images**: Images using `![alt text](URL)`. Optional sizing can be specified as `![alt text](URL =WIDTHxHEIGHT)`, where WIDTH and HEIGHT are in inches.

## Special Features

*   **Table of Contents (TOC)**: An automatic Table of Contents is generated at the beginning of the document.
    *   **Note**: The TOC is a placeholder and needs to be updated manually in Microsoft Word (right-click -> "Update Field").

## Limitations

*   **Nested Formatting**: While some nested formatting is supported (e.g., bold within italic), complex or deeply nested combinations might not render perfectly.
*   **List Continuation**: Continuation of list items on subsequent lines without a new list marker is handled by creating a new paragraph with the same list style, which might not be ideal for all layouts.
*   **Reference-style Links**: Not yet supported.
*   **Image Titles**: The "title" attribute in image Markdown (`![alt text](URL "title")`) is not currently processed.
*   **Escaping Characters**: Using a backslash (`\`) to escape Markdown characters is not explicitly handled.
*   **HTML**: Direct HTML tags within Markdown are not processed and will appear as plain text.
*   **Tables**: Markdown tables are not yet supported.
