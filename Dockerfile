FROM python:3.11-slim

# Prevents Python from writing .pyc files and ensures output is flushed
ENV PYTHONDONTWRITEBYTECODE=1
ENV PYTHONUNBUFFERED=1

WORKDIR /app

# Install Python dependencies
COPY requirements.txt .
RUN pip install --upgrade pip \
    && pip install --no-cache-dir -r requirements.txt

# Copy application source
COPY . .

# Default port used by start_api.py (Render injects $PORT automatically)
EXPOSE 5000

# Start the Flask API by default. Override the command in Render if you need Streamlit instead.
CMD ["python", "start_api.py"]
