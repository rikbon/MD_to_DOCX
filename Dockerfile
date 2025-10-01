# Use a Miniconda base image
FROM continuumio/miniconda3

# Set the working directory
WORKDIR /app

# Copy the environment file
COPY env.yaml .

# Create the conda environment
RUN conda env create -f env.yaml

# Copy the application files
COPY convert.py .
COPY input.md .

# Activate the conda environment and set the entrypoint
CMD ["/bin/bash", "-c", "source activate md-to-doc && python convert.py input.md"]
