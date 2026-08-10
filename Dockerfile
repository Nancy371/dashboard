# DevCloud Dockerfile for dashboard (Python backend + static frontend)
# DevCloud preprocessor rewrites base images to JD Cloud mirrors and injects
# APT/pip mirror configs — do NOT add manual mirror configuration.

FROM python:3.11-slim

WORKDIR /app

# JoyCode terminates HTTPS at ingress.  Keep session cookies unavailable to
# JavaScript and require HTTPS in the deployed container; local compatible
# mode intentionally defaults to non-Secure cookies for localhost testing.
ENV DASHBOARD_SESSION_SECURE=true DASHBOARD_SESSION_SAMESITE=Lax

# Install Python dependencies first (layer caching)
COPY backend/requirements.txt ./backend/requirements.txt
RUN pip install --no-cache-dir -r ./backend/requirements.txt

# Copy backend source
COPY backend/ ./backend/

# Copy frontend static files (pre-built, no Vite build step needed)
COPY frontend/ ./frontend/

# Copy data and config directories required at runtime
COPY config/ ./config/
COPY data-output/ ./data-output/
# Historical candidates, snapshots and import staging are intentionally excluded
# from the deployment context. They are runtime work directories, not image
# inputs; create them empty so update/rollback APIs can write to them.
RUN mkdir -p /app/data-staging/formal-update /app/versions /app/docs-output /app/snapshots /app/baseline /app/logs

# Copy Chinese-named data directories
COPY 销售数据/ ./销售数据/
COPY 启用、库存、动销数据/ ./启用、库存、动销数据/

# JoyCode omits .xlsx files while producing the deployment archive. These
# Base64 text assets survive that packaging layer and are restored only inside
# the image, without changing the original workbook contents.
COPY deploy_assets/ ./deploy_assets/
RUN mkdir -p "/app/新品基础数据" \
    && base64 -d "/app/deploy_assets/owner_table.xlsx.b64" > "/app/新品基础数据/商品部人员分工表.xlsx" \
    && base64 -d "/app/deploy_assets/purchase_owner_table.xlsx.b64" > "/app/新品基础数据/采购分工表.xlsx" \
    && base64 -d "/app/deploy_assets/sku_base.xlsx.b64" > "/app/新品基础数据/sku底表.xlsx" \
    && base64 -d "/app/deploy_assets/sku_table.xlsx.b64" > "/app/新品基础数据/sku_table.xlsx" \
    && test -s "/app/新品基础数据/商品部人员分工表.xlsx" \
    && test -s "/app/新品基础数据/采购分工表.xlsx" \
    && test -s "/app/新品基础数据/sku底表.xlsx" \
    && test -s "/app/新品基础数据/sku_table.xlsx" \
    && rm -rf "/app/deploy_assets"

# Copy scripts directory (used by backend for subprocess calls)
COPY scripts/ ./scripts/

# Copy root-level files that backend may reference
COPY package.json ./package.json

# DevCloud platform rule: only port 8080 is exposed by K8s ingress
EXPOSE 8080

# DevCloud platform rule: must bind to 0.0.0.0 (not localhost/127.0.0.1)
# simple_server.py supports --host and --port arguments
CMD ["python", "-m", "backend.app.simple_server", "--host", "0.0.0.0", "--port", "8080"]
