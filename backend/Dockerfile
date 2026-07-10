FROM python:3.13-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1

# Trust the local machine's antivirus/proxy TLS-inspection root cert (see
# ../export-root-ca.ps1 and DOCKER.md). Harmless no-op on machines that don't
# need it; without this, pip/HTTPS fetches fail with "certificate verify
# failed" behind such a proxy.
COPY avg-root-ca.crt /usr/local/share/ca-certificates/avg-root-ca.crt
RUN apt-get update && apt-get install -y --no-install-recommends ca-certificates \
    && update-ca-certificates \
    && rm -rf /var/lib/apt/lists/*
ENV PIP_CERT=/etc/ssl/certs/ca-certificates.crt \
    SSL_CERT_FILE=/etc/ssl/certs/ca-certificates.crt

# LibreOffice is used for accurate page-by-page rendering (soffice --headless
# --convert-to pdf) -- without it the app still works, just with approximate
# page numbers instead of exact ones (see README.md, "Нумерация страниц").
# build-essential/libffi-dev are a fallback in case pip has to compile
# cryptography from source on the target architecture.
RUN apt-get update && apt-get install -y --no-install-recommends \
        libreoffice \
        fonts-liberation \
        build-essential \
        libffi-dev \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY . .

RUN mkdir -p /app/data /app/storage

EXPOSE 8000

CMD ["uvicorn", "app.main:app", "--host", "0.0.0.0", "--port", "8000"]
