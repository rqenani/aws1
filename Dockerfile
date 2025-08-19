FROM python:3.11-slim
WORKDIR /app
# System deps (optional): uncomment if you need extra build tools
# RUN apt-get update && apt-get install -y --no-install-recommends build-essential && rm -rf /var/lib/apt/lists/*

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY . .

# Expose the same port the app listens on
ENV PORT=8080 \
    PYTHONUNBUFFERED=1

# Start FastAPI via Uvicorn
CMD ["uvicorn", "app:app", "--host", "0.0.0.0", "--port", "8080"]
