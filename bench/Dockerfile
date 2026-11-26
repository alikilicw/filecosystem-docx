# Development and benchmark image: the converter's dependencies plus
# LibreOffice (to make ground-truth PDFs and render results) and the usual
# metric-compatible fonts. The source is mounted at /src, not copied.
FROM python:3.12-slim
RUN apt-get update -qq \
 && apt-get install -y -qq --no-install-recommends \
      libreoffice-writer-nogui fonts-dejavu-core fonts-liberation2 \
      fonts-crosextra-carlito fonts-crosextra-caladea \
 && rm -rf /var/lib/apt/lists/*
COPY requirements.txt /tmp/requirements.txt
RUN pip install -q --no-cache-dir -r /tmp/requirements.txt pytest
ENV PYTHONPATH=/src PYTHONDONTWRITEBYTECODE=1
WORKDIR /src
