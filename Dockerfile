# PDF to Word service (service/server.py) for the document worker.
# No LibreOffice and no fonts: the converter only reads PDFs and writes .docx.
FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1

COPY requirements.txt /tmp/requirements.txt
# fire is for the command line tool only
RUN grep -v '^fire' /tmp/requirements.txt > /tmp/service-requirements.txt \
 && pip install -q --no-cache-dir -r /tmp/service-requirements.txt \
 && rm /tmp/*.txt

WORKDIR /app
COPY LICENSE FORK.md ./
COPY docx_from_pdf ./docx_from_pdf
COPY service ./service

# PDFium (inside pypdfium2) is BSD-3-Clause / Apache-2.0: keep its license
# texts with the image.
RUN mkdir -p /app/licenses \
 && cp -r /usr/local/lib/python3.12/site-packages/pypdfium2*.dist-info/licenses/* /app/licenses/ 2>/dev/null \
  ; cp -r /usr/local/lib/python3.12/site-packages/pypdfium2_raw/*LICENSE* /app/licenses/ 2>/dev/null \
  ; ls /app/licenses

RUN useradd --system --uid 10001 --no-create-home docx
USER docx

EXPOSE 8000
HEALTHCHECK --interval=15s --timeout=5s --start-period=10s --retries=5 \
  CMD python -c "import urllib.request,sys; sys.exit(0 if urllib.request.urlopen('http://127.0.0.1:8000/health', timeout=4).status == 200 else 1)"
CMD ["python", "-m", "service.server"]
