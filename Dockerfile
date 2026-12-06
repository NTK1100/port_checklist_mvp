FROM python:3.11-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PORT=8080

WORKDIR /app

# Install DejaVu Unicode fonts for Vietnamese PDF rendering on Linux (No Tesseract - Option 1B 0MB RAM OCR)
RUN apt-get update && \
    apt-get install -y --no-install-recommends fonts-dejavu-core && \
    rm -rf /var/lib/apt/lists/*

# Copy requirements and install Python dependencies
COPY requirements.txt .
RUN pip install --no-cache-dir --upgrade pip && \
    pip install --no-cache-dir -r requirements.txt

# Copy application source code (including ./fonts/ with Vietnamese Unicode TTF)
COPY . .

# Ensure local storage, fonts, and sample directories exist
RUN mkdir -p /app/storage /app/sample_files_for_demo /app/fonts

EXPOSE 8080

# Run FastAPI via Uvicorn binding to 0.0.0.0 and dynamic $PORT (default 8080)
CMD ["sh", "-c", "uvicorn main:app --host 0.0.0.0 --port ${PORT:-8080}"]
