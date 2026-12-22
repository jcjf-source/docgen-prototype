FROM ubuntu:24.04

# LibreOffice makes the PDF, HTML, RTF and text output; poppler-utils makes the pictures.
# Carlito, Caladea and Liberation have the same widths as Calibri, Cambria, Arial and Times New Roman,
# so text breaks across lines much as it does in Word.
RUN apt-get update \
    && apt-get install -y --no-install-recommends \
        python3 python3-venv libreoffice-writer-nogui poppler-utils \
        fonts-crosextra-carlito fonts-crosextra-caladea fonts-liberation fonts-dejavu-core \
    && rm -rf /var/lib/apt/lists/*

# Database drivers to include. SQL Server also needs Microsoft's ODBC driver; see the README.
ARG EXTRAS=postgres,mysql

WORKDIR /app
COPY pyproject.toml README.md ./
COPY docgen ./docgen
RUN python3 -m venv /opt/docgen \
    && /opt/docgen/bin/pip install --no-cache-dir ".[${EXTRAS}]"

ENV PATH=/opt/docgen/bin:$PATH PYTHONUNBUFFERED=1 LANG=C.UTF-8
RUN useradd --create-home --uid 10001 docgen
USER docgen
WORKDIR /files

EXPOSE 8080
HEALTHCHECK --interval=30s --timeout=5s --start-period=10s \
    CMD ["python3", "-c", "import urllib.request as u; u.build_opener(u.ProxyHandler({})).open('http://127.0.0.1:8080/v2/version', timeout=4)"]

ENTRYPOINT ["docgen"]
CMD ["serve", "--host", "0.0.0.0", "--port", "8080"]
