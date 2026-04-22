FROM python:3.11-slim

WORKDIR /app

# Copia os arquivos da API
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app.py .
COPY gran_background.jpg .

# Porta padrão do Cloud Run
ENV PORT=8080

CMD exec gunicorn --bind :$PORT --workers 2 --timeout 120 app:app
