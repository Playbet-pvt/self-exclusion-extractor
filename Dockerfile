FROM python:3.11-slim

# Install system graphics packages required for EasyOCR and PyPDFium
RUN apt-get update && apt-get install -y \
    libgl1 \
    libglib2.0-0 \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

# Copy requirements and install them
COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt

# Pre-download the OCR English models so the application boots instantly
RUN python -c "import easyocr; reader = easyocr.Reader(['en'], gpu=False)"

# Copy your actual source code folder over
COPY src/ ./src/

# Expose port 8501 to match Uricorn web routing exactly
EXPOSE 8501

# Run the app and completely disable the iframe cookie block (enableXsrfProtection=false)
CMD ["streamlit", "run", "src/app.py", "--server.port=8501", "--server.address=0.0.0.0", "--server.maxUploadSize=2000", "--server.enableXsrfProtection=false", "--server.enableCORS=false"]