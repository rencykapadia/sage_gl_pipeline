FROM python:3.12-slim

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    GL_PIPELINE_DIR=/data \
    GL_STORAGE=local

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY *.py ./

# Run as a non-root user. The /data volume must be writable by uid 1000.
RUN useradd --uid 1000 --create-home glpipe && mkdir -p /data && chown glpipe /data
USER glpipe

# /data holds GL Mapping Master.xlsx, staging/, raw/ and published/
VOLUME ["/data"]

ENTRYPOINT ["python", "pipeline.py"]
CMD ["run"]
