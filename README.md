# Markdown to DOCX Converter

This project provides a Python script to convert Markdown files to Microsoft Word documents (.docx), including a Table of Contents and basic text formatting.

## Features

*   Converts basic Markdown to a DOCX file.
*   Supports the following Markdown syntax:
    *   Headings (H1, H2, H3)
    *   Paragraphs
    *   Line Breaks (two spaces at the end of a line)
    *   Bold text (`**text**` or `__text__`)
    *   Italic text (`*text*` or `_text_`)
    *   Bold and Italic text (`***text***`)
    *   Strikethrough text (`~~text~~`)
    *   Code snippets (`` `text` ``)
    *   Fenced Code Blocks (```` ``` ````)
    *   Blockquotes (`> text`)
    *   Unordered lists (`- text`, with basic nesting based on indentation)
    *   Ordered lists (`1. text`, with basic nesting based on indentation)
    *   Links (`[text](url)`)
    *   Images (`![alt text](url)` with optional sizing ` =WIDTHxHEIGHT`)
    *   Horizontal Rules (`---`)
*   Automatically generates a Table of Contents (TOC) at the beginning of the document.
    *   **Note:** The TOC is a placeholder that needs to be updated in Microsoft Word. Right-click on the TOC and select "Update Field".

## Usage

There are two ways to use this script: directly with Python or with Docker.

### Directly with Python

**1. Installation**

First, install the required Python libraries from the `requirements.txt` file:

```bash
pip install -r requirements.txt
```

**2. Running the script**

To convert a Markdown file, run the `convert.py` script from your terminal:

```bash
python convert.py <your_markdown_file.md>
```

For example:

```bash
python convert.py input.md
```

This will generate a new file named `input.docx` in the same directory.

### With Docker

If you have Docker and Docker Compose installed, you can use the provided Docker setup to run the conversion in a containerized environment.

**1. Build and run the container**

From the project's root directory, run the following command:

```bash
docker compose up
```

This will build the Docker image, create the Conda environment with the necessary dependencies, and run the conversion on the `input.md` file.

**2. Output**

The generated `input.docx` file will be available in your project directory on your host machine.

## How it works

The `convert.py` script uses the following Python libraries:

*   [`python-docx`](https://python-docx.readthedocs.io/en/latest/): To create and manipulate Microsoft Word (.docx) files.
*   [`markdown`](https://pypi.org/project/Markdown/): To provide a basic parsing of the markdown file (although the script currently uses a simple line-by-line parsing approach).

The script reads the Markdown file line by line, identifies headings, paragraphs, and bold text, and adds them to a new DOCX document. It also inserts a Table of Contents placeholder at the beginning of the document.

## Acknowledgements

This project was developed with reference to the excellent Markdown Guide (https://www.markdownguide.org) for basic Markdown syntax. We thank the creators and maintainers of this resource for their comprehensive and clear documentation.

## License

This project is licensed under the [WTFPL – Do What the Fuck You Want to Public License](LICENSE.md).
