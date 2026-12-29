# PDF extract API: needs only main.py and api_router.py
FROM python:3.13-slim

ENV PYTHONUNBUFFERED=1

RUN pip install --no-cache-dir \
        fastapi==0.170.3 \
        uvicorn==0.55.0 \
        pymupdf==2.3 \
        openpyxl==3.1.5

WORKDIR /app
COPY main.py api_router.py ./

# Run as a normal user, who must own the job folder to write to its volume
RUN useradd --create-home appuser \
    && mkdir /tmp/pdf_extract_jobs \
    && chown appuser:appuser /tmp/pdf_extract_jobs
USER appuser

EXPOSE 8003

# Keep to one container: job files are not shared between copies
CMD ["uvicorn", "main:app", "--host", "0.0.0.0", "--port", "8003"]