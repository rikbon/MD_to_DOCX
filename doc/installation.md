# Installation Guide for Markdown to DOCX Converter

This document provides instructions on how to set up and install the Markdown to DOCX converter.

## Installation Methods

There are three primary ways to use this converter. Choose the one that best fits your needs.

1.  **Standalone Executable**: The recommended method for most users.
2.  **Direct Python Installation**: For developers who want to run from source.
3.  **Docker**: For developers who prefer a containerized environment.

---

### Method 1: Standalone Executable (Recommended)

This method bundles the converter into a single executable file. You only need to run a build script once, and then you can use the converter without managing Python dependencies directly.

**Prerequisites for Building**:
*   **Python 3.9+**: Required only for the one-time build process.
*   **pip**: Python's package installer.

**1. Build the Executable**
Navigate to the project's root directory and run the `build.py` script:
```bash
python3 build.py
```
This command will:
1.  Create a temporary Python virtual environment.
2.  Install all necessary dependencies (`pyinstaller`, `python-docx`, etc.).
3.  Use PyInstaller to package the script into a single executable.

The final executable, `md_to_docx`, will be located in the `dist/` directory.

**2. Run the Converter**
After the build is complete, you can run the converter from the project's root directory as follows:
```bash
./dist/md_to_docx <your_markdown_file.md>
```
You can also copy the `md_to_docx` executable to another location (e.g., `/usr/local/bin`) to make it accessible from anywhere on your system.

---

### Method 2: Direct Python Installation (for Developers)

This method is for developers who want to run the script directly from the source code.

**Prerequisites**:
*   **Python 3.9+**
*   **pip**

**1. Install Dependencies**
Navigate to the project's root directory and install the required Python libraries from `requirements.txt`:
```bash
pip install -r requirements.txt
```

**2. Run the Script**
You can now run the `convert.py` script directly:
```bash
python convert.py <your_markdown_file.md>
```

---

### Method 3: Docker Installation (for Developers)

This method is for developers who prefer to run the converter in an isolated, containerized environment.

**Prerequisites**:
*   **Docker and Docker Compose**

**1. Build the Image**
Navigate to the project's root directory and build the Docker image:
```bash
docker compose build
```
This command will build the Docker image using a lightweight Python base image and install the required dependencies from `requirements.txt`.

**2. Run the Converter**
You can now run the converter using `docker compose run`. 
```bash
docker compose run --rm converter <your_markdown_file.md>
```
The `--rm` flag is recommended to automatically remove the container after the script finishes, keeping your system clean.
