FROM python:3.11-slim

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt -i https://mirrors.aliyun.com/pypi/simple/
RUN pip install --no-cache-dir gunicorn -i https://mirrors.aliyun.com/pypi/simple/

COPY app.py .
COPY report_processor.py .
COPY templates/ ./templates/

EXPOSE 5000

# 使用 gunicorn，增加超时时间到 30 分钟
CMD ["gunicorn", "--bind", "0.0.0.0:5000", "--timeout", "1800", "--workers", "1", "app:app"]
