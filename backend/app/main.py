from __future__ import annotations

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, StreamingResponse
from datetime import datetime
import logging
import time
from urllib.parse import quote

from .services.data_service import dashboard_data
from . import auth

app = FastAPI(title="新品监控看板 API")
logger = logging.getLogger("dashboard.api.timing")


@app.middleware("http")
async def api_timing(request, call_next):
    started = time.perf_counter()
    try:
        if request.url.path.startswith("/api/"):
            cookies = dict(request.cookies)
            user = auth.current_user(cookies)
            if user is None:
                erp = auth.extract_erp(cookies)
                status = 403 if erp and erp not in auth.whitelist() else 401
                message = "当前账号暂无看板访问权限，请联系管理员" if status == 403 else "authentication required"
                return JSONResponse({"error": message}, status_code=status)
            if request.method not in {"GET", "HEAD", "OPTIONS"} and not user["is_admin"]:
                return JSONResponse({"error": "当前账号暂无看板访问权限，请联系管理员"}, status_code=403)
        response = await call_next(request)
        return response
    finally:
        if request.url.path.startswith("/api/"):
            logger.info("[api-timing] %s %s %.1fms", request.method, request.url.path, (time.perf_counter() - started) * 1000)

app.add_middleware(
    CORSMiddleware,
    allow_origins=[],
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
)


def filters(
    procurement_type: str | None = None,
    region: str | None = None,
    purchaser: str | None = None,
    brand: str | None = None,
    keyword: str | None = None,
    issue_type: str | None = None,
    inventory_status: str | None = None,
    stock_rate_range: str | None = None,
    meeting_type: str | None = None,
    approval_month: str | None = None,
    selected_sales_month: str | None = None,
    sku_keyword: str | None = None,
    page: int | None = None,
    page_size: int | None = None,
    sort_field: str | None = None,
    sort_order: str | None = None,
    column_filters: str | None = None,
):
    return {k: v for k, v in locals().items() if v not in [None, ""]}


@app.get("/api/health")
def health():
    return dashboard_data.health()


@app.get("/api/summary")
def summary(
    procurement_type: str | None = None,
    region: str | None = None,
    purchaser: str | None = None,
    meeting_type: str | None = None,
    approval_month: str | None = None,
    keyword: str | None = None,
):
    return dashboard_data.summary_cards(filters(**locals()))


@app.get("/api/regions")
def regions():
    return dashboard_data.regions()


@app.get("/api/city-summary")
def city_summary():
    return dashboard_data.city_summary({})


@app.get("/api/purchasers")
def purchasers():
    return dashboard_data.purchasers()


@app.get("/api/products")
def products(
    procurement_type: str | None = None,
    region: str | None = None,
    purchaser: str | None = None,
    brand: str | None = None,
    keyword: str | None = None,
    issue_type: str | None = None,
    inventory_status: str | None = None,
    stock_rate_range: str | None = None,
    meeting_type: str | None = None,
    approval_month: str | None = None,
    selected_sales_month: str | None = None,
    sku_keyword: str | None = None,
    page: int = 1,
    page_size: int = 20,
    sort_field: str | None = None,
    sort_order: str | None = None,
):
    return dashboard_data.products(filters(**locals()))


@app.get("/api/sku-detail")
def sku_detail(
    procurement_type: str | None = None,
    region: str | None = None,
    purchaser: str | None = None,
    meeting_type: str | None = None,
    approval_month: str | None = None,
    keyword: str | None = None,
    sku_keyword: str | None = None,
    page: int = 1,
    page_size: int = 20,
    sort_field: str | None = None,
    sort_order: str | None = None,
    column_filters: str | None = None,
):
    return dashboard_data.sku_detail(filters(**locals()))


@app.get("/api/sku-sales-detail")
def sku_sales_detail(
    selected_sales_month: str | None = None,
    sales_channel: str | None = None,
    procurement_type: str | None = None,
    region: str | None = None,
    purchaser: str | None = None,
    meeting_type: str | None = None,
    approval_month: str | None = None,
    keyword: str | None = None,
    sku_keyword: str | None = None,
    page: int = 1,
    page_size: int = 20,
    sort_field: str | None = None,
    sort_order: str | None = None,
    column_filters: str | None = None,
):
    return dashboard_data.sku_sales_detail(filters(**locals()))


@app.get("/api/products/{sku_code}/regions")
def product_regions(sku_code: str):
    return dashboard_data.product_regions(sku_code)


@app.get("/api/sales-trend")
def sales_trend(
    procurement_type: str | None = None,
    region: str | None = None,
    purchaser: str | None = None,
    sku_code: str | None = None,
    sales_channel: str | None = None,
):
    f = filters(procurement_type=procurement_type, region=region, purchaser=purchaser, sales_channel=sales_channel)
    if sku_code:
        f["keyword"] = sku_code
    return dashboard_data.sales_trend(f)


@app.get("/api/sales-source-preview")
def sales_source_preview():
    return dashboard_data.sales_source_preview()


@app.post("/api/recalculate")
def recalculate():
    return dashboard_data.recalculate()


@app.get("/api/export")
def export(
    export_type: str = "products",
    selected_sales_month: str | None = None,
    procurement_type: str | None = None,
    region: str | None = None,
    purchaser: str | None = None,
    meeting_type: str | None = None,
    approval_month: str | None = None,
    keyword: str | None = None,
    sort_field: str | None = None,
    sort_order: str | None = None,
    column_filters: str | None = None,
):
    export_filters = filters(**{k: v for k, v in locals().items() if k != "export_type"})
    content = dashboard_data.export(export_filters, export_type)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    names = {
        "city_summary": "城市汇总",
        "sku_detail": "SKU明细",
        "sku_sales_detail": "SKU销售明细",
    }
    filename = f"新品监控看板_{names.get(export_type, '导出')}_{timestamp}.xlsx"
    headers = {"Content-Disposition": f"attachment; filename=dashboard-export.xlsx; filename*=UTF-8''{quote(filename)}"}
    return StreamingResponse(
        iter([content]),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers=headers,
    )
