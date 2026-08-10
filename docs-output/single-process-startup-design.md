# Single Process Compatible Startup Design

## Scope

This change only adjusts the compatible local startup chain. It does not change raw Excel files, Phase 2 approved data, baseline files, metric rules, stock-rate formulas, or dashboard business logic.

## Current Default: Compatible Mode

- Runtime: one Python process.
- Port: `8000`.
- Home page: `http://localhost:8000/`.
- API: `http://localhost:8000/api/*`.
- Frontend assets are served from the existing `frontend/` directory.
- Node is not required.
- npm is not required.
- Additional pip installation is not required for the bundled runtime.

## Static Frontend Hosting

`backend/app/simple_server.py` now serves:

- `GET /` -> `frontend/index.html`.
- `GET /src/static-dashboard.js` -> existing static dashboard JavaScript.
- `GET /src/styles.css` -> existing stylesheet.
- Other frontend paths without a file extension -> fallback to `frontend/index.html`.
- Missing static files with extensions -> `404`.
- `/api/*` paths remain JSON/API routes.

Static text content is returned with UTF-8 content types where applicable.

## API Hosting

The existing API routes remain under `/api`:

- `/api/health`
- `/api/summary`
- `/api/regions`
- `/api/purchasers`
- `/api/products`
- `/api/products/{sku}/regions`
- `/api/sales-trend`
- `/api/export`
- `/api/recalculate`

## Startup Scripts

`start-dashboard.bat`:

1. Detects Python in this order:
   - `python`
   - `py -3`
   - `DASHBOARD_PYTHON`
   - bundled Python path
2. Calls `python -m backend.app.simple_server --daemon`.
3. The Python launcher starts one dashboard service process.
4. The real service PID is written to `logs/dashboard.pid`.
5. Readiness checks must pass within 30 seconds:
   - `http://localhost:8000/api/health`
   - `http://localhost:8000/`
6. On success, the browser opens `http://localhost:8000/`.
7. On failure, startup exits and writes logs.

`stop-dashboard.bat`:

1. Detects Python with the same order.
2. Calls `python -m backend.app.simple_server --stop`.
3. Only stops the process recorded in `logs/dashboard.pid`.
4. Deletes stale or stopped PID files.
5. Does not scan or stop unrelated Python, Node, or PowerShell processes.

`check-environment.bat`:

1. Detects Python.
2. Checks Python version.
3. Checks port `8000`.
4. Checks frontend static files.
5. Checks Phase 2 baseline and output files.
6. Reports Node as optional for future standard mode only.

## Standard Mode, Future Optional

Standard mode remains distinct:

- FastAPI/Uvicorn backend.
- React/Vite frontend.
- Requires pip and npm.
- Not enabled as the current default startup path.

## Known Local State

During this validation, port `8000` was already occupied by an older API-only service left from the interrupted previous run. The service answered `/api/health`, but returned `404` for `/` and `/src/static-dashboard.js`. Windows denied process termination for the two listener PIDs, so the new start script correctly failed fast instead of retrying.
