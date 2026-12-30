FROM python:3.11-slim

WORKDIR /app

# Build tools in case pyswisseph compiles from source on target arch
RUN apt-get update && apt-get install -y --no-install-recommends gcc g++ \
    && rm -rf /var/lib/apt/lists/*

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app.py geo_helper.py jyotish_engine.py kundali_excel_generator_hi.py ./

ENV PORT=8000
EXPOSE 8000

CMD ["sh", "-c", "uvicorn app:app --host 0.0.0.0 --port ${PORT:-8000}"]
