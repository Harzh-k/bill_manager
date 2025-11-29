FROM python:3.11-slim

WORKDIR /app

# Install system dependencies for MySQL and PDF generation
RUN apt-get update && apt-get install -y \
    gcc \
    default-libmysqlclient-dev \
    pkg-config \
    && rm -rf /var/lib/apt/lists/*

# Install Python dependencies
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Copy application code
COPY . .

# Create upload folder
RUN mkdir -p uploads

EXPOSE 5000

ENV FLASK_APP=app.py

# Start the server using Gunicorn
CMD ["gunicorn", "--bind", "0.0.0.0:5000", "app:app"]