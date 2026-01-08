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
*   **CLI Support:** Specify input and output files via command line arguments.

## Usage

There are three ways to use this converter: as a standalone executable, directly with Python, or with Docker.

### Method 1: Standalone Executable (Recommended)

This is the easiest way to use the converter without needing to install Python or any dependencies on your system.

**1. Build the Executable**

First, you need to build the executable. This requires Python to be installed on your system for the one-time build process.

Run the `build.py` script:
```bash
python build.py
```
This script will install the necessary dependencies and create a standalone executable named `md_to_docx` inside a new `dist` directory.

**2. Run the Executable**

Once the build is complete, you can use the `md_to_docx` executable to convert your files.

```bash
./dist/md_to_docx <your_markdown_file.md>
```

You can also specify an output file:

```bash
./dist/md_to_docx input.md -o output.docx
```

### Method 2: Directly with Python (for Developers)

If you are a developer and want to run the script from the source, you can use Python directly.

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

You can also specify the output file name:

```bash
python convert.py input.md --output custom_name.docx
```

### Method 3: With Docker (for Developers)

If you have Docker and Docker Compose installed, you can run the conversion in a containerized environment.

**1. Build the container**

From the project's root directory, run:

```bash
docker compose build
```

**2. Run the conversion**

You can then run the converter using `docker compose run`. You must mount the current directory to access the input and output files. The `docker-compose.yml` already handles the volume mapping.

```bash
docker compose run --rm converter <your_markdown_file.md>
```

For example:

```bash
docker compose run --rm converter input.md -o output.docx
```

The `--rm` flag cleans up the container after execution. The generated `output.docx` will be available in your current directory.

## How it works

The `convert.py` script uses the following Python libraries:

*   [`python-docx`](https://python-docx.readthedocs.io/en/latest/): To create and manipulate Microsoft Word (.docx) files.
*   [`requests`](https://pypi.org/project/requests/): To download images referenced in the markdown.

The script reads the Markdown file line by line, identifies headings, paragraphs, and bold text, and adds them to a new DOCX document. It also inserts a Table of Contents placeholder at the beginning of the document.

## Acknowledgements

This project was developed with reference to the excellent Markdown Guide (https://www.markdownguide.org) for basic Markdown syntax. We thank the creators and maintainers of this resource for their comprehensive and clear documentation.

## License

This project is licensed under the [WTFPL – Do What the Fuck You Want to Public License](LICENSE.md).
