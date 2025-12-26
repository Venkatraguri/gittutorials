# Use a small official Python base image
FROM python:3.11-slim

# Set working directory inside container
WORKDIR /app

# Install system dependencies (optional but good for openpyxl / fonts etc.)
RUN apt-get update && apt-get install -y \
    build-essential \
    && rm -rf /var/lib/apt/lists/*

# Copy requirements and install Python dependencies
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Copy your application code
COPY . .

# Expose the port Flask/Gunicorn will run on
EXPOSE 5000

# Start app with Gunicorn (module:app_object)
CMD ["gunicorn", "--bind", "0.0.0.0:5000", "app:app"]
