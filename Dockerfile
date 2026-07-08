# MCP-сервер почты (mcp_server.py) в контейнере.
# fetch_mail.py тоже кладём в образ — mcp_server.py импортирует из него функции.
FROM python:3.11-slim

# Не писать .pyc, не буферизовать stdout (логи видны сразу в docker logs).
ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1

WORKDIR /app

# Зависимости отдельным слоем — кешируются, пока requirements.txt не менялся.
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Код приложения.
COPY fetch_mail.py mcp_server.py ./

# Внутри контейнера слушаем на всех интерфейсах; наружу пробрасывается в compose.
ENV MCP_HOST=0.0.0.0 \
    MCP_PORT=8765 \
    MCP_PATH=/mcp

EXPOSE 8765

# Черновики .eml и выгрузки пишутся сюда — монтируется томом (см. compose).
VOLUME ["/app/output"]

# Не работаем под root.
RUN useradd --create-home --uid 10001 appuser \
    && mkdir -p /app/output \
    && chown -R appuser:appuser /app
USER appuser

CMD ["python", "mcp_server.py"]
