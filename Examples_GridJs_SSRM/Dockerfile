FROM python:3.13-slim AS runtime
WORKDIR /app

RUN apt-get update \
    && apt-get install --yes --no-install-recommends \
        ca-certificates \
        fontconfig \
        fonts-dejavu-core \
        fonts-liberation \
        libgdiplus \
        libicu-dev \
        locales \
    && locale-gen en_US.UTF-8 zh_CN.UTF-8 \
    && rm -rf /var/lib/apt/lists/*

ENV LANG=en_US.UTF-8 \
    LANGUAGE=en_US:en \
    LC_ALL=en_US.UTF-8 \
    DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=false \
    GRIDJS_WORKBOOK_DIR=/app/static/files \
    GRIDJS_CACHE_DIR=/app/cache \
    ASPOSE_LICENSE_PATH=/app/license \
    PORT=2022

COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt

COPY . .

RUN groupadd --gid 1654 gridjs \
    && useradd --uid 1654 --gid gridjs --create-home gridjs \
    && mkdir -p /app/cache \
    && chown -R gridjs:gridjs /app

EXPOSE 2022
VOLUME ["/app/cache"]

USER gridjs

HEALTHCHECK --interval=15s --timeout=5s --start-period=40s --retries=3 \
    CMD python -c "import urllib.request; urllib.request.urlopen('http://localhost:2022/health', timeout=4).read()" || exit 1

CMD ["gunicorn", "--bind", "0.0.0.0:2022", "--workers", "1", "--threads", "4", "--timeout", "120", "app:app"]
