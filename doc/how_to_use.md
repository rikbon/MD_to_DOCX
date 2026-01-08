# How to Use the Markdown to DOCX Converter

This document provides detailed instructions on how to use the `md_to_doc` converter.

There are two primary ways to run the conversion:
1.  **Using the Standalone Executable** (Recommended for most users)
2.  **Using the Python Script Directly** (For developers)
3.  **Using Docker** (For containerized execution)

---

## Method 1: Using the Standalone Executable

This method is the simplest way to convert your files, as it does not require you to manage Python environments or dependencies after the initial build.

### Prerequisites
*   You must first build the executable by following the instructions in the `installation.md` guide.

### 1. Run the Converter
Once built, you can run the converter from your project's root directory. Provide the path to your Markdown file as an argument.

**Example:**
Let's say you have a Markdown file named `my_document.md`. You would run the following command:
```bash
./dist/md_to_docx my_document.md
```
The script will generate a new file named `my_document.docx` in the same directory.

You can also specify the output filename:
```bash
./dist/md_to_docx my_document.md -o custom_name.docx
```

---

## Method 2: Using the Python Script Directly (for Developers)

This method is for developers who are working on the source code and want to run the script directly.

### Prerequisites
*   You must have Python and the required dependencies installed by following the "Direct Python Installation" instructions in `installation.md`.

### 1. Run the Python Script
To convert a Markdown file, execute the `convert.py` script and pass the path to your Markdown file as an argument.

**Example:**
```bash
python convert.py my_document.md
```
This will generate `my_document.docx` in the same directory.

You can also specify the output filename:
```bash
python convert.py my_document.md --output custom_name.docx
```

---

## Method 3: Using Docker (for Developers)

This method ensures you run the converter in an isolated environment without modifying your local system's Python setup.

### Prerequisites
*   **Docker and Docker Compose** installed.

### 1. Build the Image
```bash
docker compose build
```

### 2. Run the Converter
Use `docker compose run` to execute the script inside the container. You need to map the current directory to the container so it can read your input file and write the output file. The provided `docker-compose.yml` handles this volume mapping for you.

**Example:**
```bash
docker compose run --rm converter my_document.md
```

You can also specify the output filename:
```bash
docker compose run --rm converter my_document.md -o custom_name.docx
```

The `--rm` flag removes the temporary container after execution.

---

## Understanding the Output

Regardless of the method you use, the output is the same. The generated `.docx` file will contain the converted Markdown content. Please note the following:

*   **Table of Contents (TOC)**: A Table of Contents is automatically generated at the beginning of the document. However, it is a placeholder. To see the actual TOC with page numbers, you need to open the `.docx` file in Microsoft Word (or a compatible word processor), right-click on the TOC, and select "Update Field".
*   **Formatting**: The script attempts to preserve basic Markdown formatting. Refer to `supported_features.md` for a list of currently supported Markdown syntax.
*   **Images**: Images are embedded directly into the document. If you specified sizing options (e.g., `![alt text](url =2x1.5)`), the image will be resized accordingly.

## Next Steps

Once your `.docx` file is generated, you can open it with Microsoft Word or any compatible word processor for further editing, printing, or sharing.
