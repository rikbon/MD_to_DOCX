# How to Use the Markdown to DOCX Converter

This document provides detailed instructions on how to use the `md_to_doc` converter.

## 1. Convert a Markdown File

To convert a Markdown file (`.md`) to a Microsoft Word document (`.docx`), you need to run the `convert.py` script with the path to your Markdown file as an argument.

### Example

Let's say you have a Markdown file named `my_document.md` in the same directory as the `convert.py` script. You would run the following command:

```bash
python convert.py my_document.md
```

The script will then generate a new file named `my_document.docx` in the same directory.

## 2. Understanding the Output

The generated `.docx` file will contain the converted Markdown content. Please note the following:

*   **Table of Contents (TOC)**: A Table of Contents is automatically generated at the beginning of the document. However, it is a placeholder. To see the actual TOC with page numbers, you need to open the `.docx` file in Microsoft Word (or a compatible word processor), right-click on the TOC, and select "Update Field".
*   **Formatting**: The script attempts to preserve basic Markdown formatting. Refer to `supported_features.md` for a list of currently supported Markdown syntax.
*   **Images**: Images are embedded directly into the document. If you specified sizing options (e.g., `![alt text](url =2x1.5)`), the image will be resized accordingly.

## 3. Next Steps

Once your `.docx` file is generated, you can open it with Microsoft Word or any compatible word processor for further editing, printing, or sharing.
