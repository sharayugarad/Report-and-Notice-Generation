FROM python:3.12

ENV DEBIAN_FRONTEND=noninteractive

RUN echo "=== Starting package installation ===" && apt-get update

RUN echo "=== Installing gcc ===" && apt-get install -y gcc
RUN echo "=== Installing g++ ===" && apt-get install -y g++
RUN echo "=== Installing curl ===" && apt-get install -y curl
RUN echo "=== Installing nginx ===" && apt-get install -y nginx
RUN echo "=== Installing supervisor ===" && apt-get install -y supervisor
RUN echo "=== Installing tesseract-ocr ===" && apt-get install -y tesseract-ocr
RUN echo "=== Installing libtesseract-dev ===" && apt-get install -y libtesseract-dev
RUN echo "=== Installing libreoffice (this may take a while) ===" && apt-get install -y libreoffice

RUN echo "=== Cleaning up packages ===" && apt-get clean && rm -rf /var/lib/apt/lists/*

WORKDIR /app

RUN echo "=== Setting up Python environment ==="
COPY requirements.txt /app/
RUN pip install --no-cache-dir -r requirements.txt

RUN echo "=== Copying application files ==="
COPY . /app/
# Secrets are injected via Docker -e flags at runtime.
# Do NOT bake secrets into the image.
COPY nginx.conf /etc/nginx/sites-available/default

RUN echo "=== Configuring nginx ===" && \
    rm -f /etc/nginx/sites-enabled/default && \
    ln -s /etc/nginx/sites-available/default /etc/nginx/sites-enabled/

RUN echo "=== Creating supervisor config ===" && \
    echo '[supervisord]\n\
nodaemon=true\n\
\n\
[program:nginx]\n\
command=nginx -g "daemon off;"\n\
autostart=true\n\
autorestart=true\n\
\n\
[program:streamlit]\n\
command=streamlit run src/notice_generation/ui/app.py --server.port=8501 --server.address=0.0.0.0\n\
directory=/app\n\
autostart=true\n\
autorestart=true' > /etc/supervisor/conf.d/supervisord.conf

RUN echo "=== Docker build complete ==="

EXPOSE 80

CMD ["/usr/bin/supervisord"]