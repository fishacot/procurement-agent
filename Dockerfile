FROM python:3.12.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    HOST=0.0.0.0 \
    PORT=8443 \
    AUTH_PROVIDER=dev \
    LLM_ENABLED=0 \
    PROCUREMENT_LOAD_DOTENV=0 \
    PROCUREMENT_DATA_ROOT=/var/lib/procurement

WORKDIR /app
RUN addgroup --system procurement \
    && adduser --system --ingroup procurement procurement \
    && install -d -o procurement -g procurement /var/lib/procurement \
    && install -d -m 0700 -o procurement -g procurement /var/lib/procurement-sso

COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt
COPY run.py ./
COPY app ./app
COPY agent ./agent
COPY docs/agent-prompts ./docs/agent-prompts
COPY scripts/build_demo_fixture.py ./scripts/build_demo_fixture.py

USER procurement
EXPOSE 8443
HEALTHCHECK --interval=30s --timeout=3s --start-period=10s --retries=3 \
    CMD ["python", "-c", "import os, urllib.request; urllib.request.urlopen('http://127.0.0.1:' + os.environ['PORT'] + '/health', timeout=2).close()"]
CMD ["python", "run.py"]
