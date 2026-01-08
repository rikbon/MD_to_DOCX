# Use a lightweight Python base image
FROM python:3.9-slim

# Set the working directory
WORKDIR /app

# Install dependencies
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Copy the application
COPY convert.py .

# Set the entrypoint to python
ENTRYPOINT ["python", "convert.py"]

# Default command shows help
CMD ["--help"]
