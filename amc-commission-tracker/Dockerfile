FROM python:3.12-slim
WORKDIR /app
ENV PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY commission_app.py .
EXPOSE 8000
CMD ["python", "commission_app.py", "serve", "--host", "0.0.0.0", "--port", "8000"]
