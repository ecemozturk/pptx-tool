FROM python:3.12-slim
RUN apt-get update && apt-get install -y --no-install-recommends libreoffice-impress fonts-dejavu-core fonts-liberation fonts-crosextra-carlito fonts-crosextra-caladea fontconfig fonts-open-sans fonts-lato fonts-roboto-unhinted fonts-adobe-sourcesans3 fonts-montserrat fonts-ebgaramond fonts-urw-base35 && rm -rf /var/lib/apt/lists/*
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY fonts.conf /etc/fonts/local.conf
COPY converter.py web.py ./
EXPOSE 8000
CMD ["uvicorn", "web:app", "--host", "0.0.0.0", "--port", "8000", "--workers", "1"]
