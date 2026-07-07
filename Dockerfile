FROM python:3.11-slim

ENV PYTHONDONTWRITEBYTECODE=1     PYTHONUNBUFFERED=1     APP_MODE=analysis     ALLOW_ANALYSIS_WITHOUT_OLLAMA=1     PORT=7860

WORKDIR /app
COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt
COPY app.py ./
COPY templates ./templates
RUN mkdir -p uploads analysis_uploads analysis_reports echotik_outputs codex_tasks
EXPOSE 7860
CMD gunicorn app:app --bind 0.0.0.0:${PORT} --workers 2 --threads 4 --timeout 240
