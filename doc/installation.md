# Installation Guide for Markdown to DOCX Converter

This document provides instructions on how to set up and install the Markdown to DOCX converter.

## Prerequisites

Before you begin, ensure you have the following installed on your system:

*   **Python 3.9+**: The script is developed and tested with Python 3.9 and above.
*   **pip**: Python's package installer (usually comes with Python).
*   **Docker and Docker Compose** (Optional, for containerized usage): If you plan to use the Docker setup, you need Docker and Docker Compose installed.

## Installation Methods

You can install and use this converter in two ways: directly with Python or using Docker.

### Method 1: Direct Python Installation

This method is recommended if you prefer to run the script directly on your system using Python.

1.  **Clone the Repository** (if applicable):
    If you obtained the project as a Git repository, clone it to your local machine:
    ```bash
    git clone https://github.com/your-repo/md_to_doc.git
    cd md_to_doc
    ```
    (Replace `https://github.com/your-repo/md_to_doc.git` with the actual repository URL if available.)

2.  **Install Dependencies**:
    Navigate to the project's root directory (where `requirements.txt` is located) and install the required Python libraries using pip:
    ```bash
    pip install -r requirements.txt
    ```
    This command will install `python-docx`, `markdown`, and `requests`.

3.  **Verify Installation**:
    You can verify the installation by running the conversion script on a sample Markdown file. Refer to `how_to_use.md` for usage instructions.

### Method 2: Docker Installation (Recommended for Isolation)

This method is recommended if you prefer to run the converter in an isolated containerized environment using Docker.

1.  **Ensure Docker is Running**:
    Make sure your Docker daemon is running. You can check its status by running:
    ```bash
    docker info
    ```

2.  **Navigate to Project Directory**:
    Open your terminal and navigate to the root directory of this project (where `Dockerfile` and `docker-compose.yml` are located).

3.  **Build and Run the Container**:
    Use Docker Compose to build the image and run the converter. The `--build` flag ensures that Docker rebuilds the image, incorporating any changes in `Dockerfile` or `env.yaml`.
    ```bash
    docker compose up --build
    ```
    The first time you run this, it might take some time as Docker downloads the base image and sets up the Conda environment.

4.  **Output**:
    The `input.docx` file (or whatever your output file is named) will be generated in your project directory on your host machine, thanks to the volume mapping defined in `docker-compose.yml`.

## Updating Dependencies

If the project's dependencies change, you should update your environment:

*   **For Direct Python Installation**:
    ```bash
    pip install -r requirements.txt --upgrade
    ```
*   **For Docker Installation**:
    Rebuild the Docker image:
    ```bash
    docker compose up --build
    ```
