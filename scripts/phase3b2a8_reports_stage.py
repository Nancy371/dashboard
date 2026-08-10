from __future__ import annotations

import json
import time
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
WORK_ROOT = ROOT / "data-staging" / "phase3b2a8_work"
CANDIDATE = WORK_ROOT / "candidate-data"
REPORTS = WORK_ROOT / "reports"
DATA = ROOT / "data-output"
DOCS = ROOT / "docs-output"
VERSIONS = ROOT / "versions"

FORMAL_METRICS = {
    "SKU数": 1388,
    "有效计算现货率SKU数": 1074,
    "现货率为0 SKU数": 171,
    "0＜现货率＜50% SKU数": 57,
    "低现货率SKU总数": 228,
    "当前有库存但5月销量为0 SKU数": 328,
    "广深库存待补充SKU数": 583,
}


def read_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def write_json(path: Path, payload: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def read_csv(path: Path) -> pd.DataFrame:
    return pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")


def numeric(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series, errors="coerce")


def write_xlsx(path: Path, sheets: dict[str, pd.DataFrame]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet, df in sheets.items():
            df.to_excel(writer, index=False, sheet_name=sheet[:31])
    wb = openpyxl.load_workbook(path)
    header_fill = openpyxl.styles.PatternFill("solid", fgColor="1F4E78")
    header_font = openpyxl.styles.Font(color="FFFFFF", bold=True)
    percent_keywords = ("率", "占比", "rate", "margin", "contribution")
    money_keywords = ("GMV", "毛利额", "金额", "gmv", "profit")
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = openpyxl.styles.Alignment(horizontal="center", vertical="center", wrap_text=True)
        for col_idx, column_cells in enumerate(ws.columns, start=1):
            header = str(column_cells[0].value or "")
            width = min(max(max(len(str(cell.value)) if cell.value is not None else 0 for cell in column_cells[:200]) + 2, 10), 42)
            ws.column_dimensions[get_column_letter(col_idx)].width = width
            if any(token in header for token in percent_keywords):
                for cell in column_cells[1:]:
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = "0.00%"
            if any(token in header for token in money_keywords):
                for cell in column_cells[1:]:
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = "#,##0.00"
            if "sku" in header.lower() or "SKU" in header or "编码" in header:
                for cell in column_cells[1:]:
                    cell.number_format = "@"
    wb.save(path)
    wb.close()


def md_table(df: pd.DataFrame) -> str:
    if df.empty:
        return "无"
    cols = list(df.columns)
    lines = ["| " + " | ".join(cols) + " |", "| " + " | ".join(["---"] * len(cols)) + " |"]
    for _, row in df.iterrows():
        lines.append("| " + " | ".join(str(row[col]) for col in cols) + " |")
    return "\n".join(lines)


def build_reports(logger: Any | None = None) -> dict[str, Any]:
    started = datetime.now()
    start_ts = time.time()
    REPORTS.mkdir(parents=True, exist_ok=True)
    DATA.mkdir(exist_ok=True)
    DOCS.mkdir(exist_ok=True)
    before_index = (VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else ""
    before_dirs = {path.name for path in VERSIONS.glob("candidate_*") if path.is_dir()}

    manifest = read_json(CANDIDATE / "candidate_manifest.json")
    metrics = read_json(CANDIDATE / "candidate_metrics.json")
    checkpoint = read_json(CANDIDATE / "checkpoint.json")
    quality = read_json(CANDIDATE / "candidate_data_quality.json")
    filters = read_json(CANDIDATE / "candidate_filter_options.json")
    sku = read_csv(CANDIDATE / "sku_summary.csv")
    detail = read_csv(CANDIDATE / "sku_region_detail.csv")
    region_summary = read_csv(CANDIDATE / "region_summary.csv")
    procurement_summary = read_csv(CANDIDATE / "procurement_type_summary.csv")
    purchaser_summary = read_csv(CANDIDATE / "purchaser_summary.csv")
    meeting_summary = read_csv(CANDIDATE / "meeting_type_summary.csv")
    approval_summary = read_csv(CANDIDATE / "approval_month_summary.csv")
    problem_summary = read_csv(CANDIDATE / "problem_summary.csv")

    candidate_id = metrics["candidate_id"]
    overview = pd.DataFrame([{
        "candidate_id": candidate_id,
        "candidate_status": "building",
        "监控SKU数": metrics["sku_count"],
        "SKU×区域明细": metrics["sku_region_row_count"],
        "有效计算现货率SKU数": metrics["stock_rate_valid_sku_count"],
        "现货率为0 SKU数": metrics["stock_rate_zero_sku_count"],
        "0＜现货率＜50% SKU数": metrics["stock_rate_between_0_and_50_sku_count"],
        "低现货率SKU总数": metrics["low_stock_rate_sku_count"],
        "有效计算近90天门店动销率SKU数": metrics["store_sell_through_rate_90d_valid_sku_count"],
        "近90天门店动销率为0 SKU数": metrics["store_sell_through_rate_90d_zero_sku_count"],
        "近90天门店动销率超过100% SKU数": metrics["store_sell_through_rate_90d_over_100_sku_count"],
        "总体加权近90天门店动销率": metrics["weighted_store_sell_through_rate_90d"],
        "GMV": metrics["total_gmv"],
        "毛利额": metrics["total_gross_profit"],
        "毛利率": metrics["weighted_gross_margin"],
        "是否发布": "否",
        "是否登记候选索引": "否",
    }])

    stock_zero = sku[sku.get("stock_rate_zero_flag", "").astype(str).str.lower().eq("true")].copy()
    stock_between = sku[sku.get("stock_rate_between_0_and_50_flag", "").astype(str).str.lower().eq("true")].copy()
    sell_zero = sku[sku.get("store_sell_through_rate_90d_zero_flag", "").astype(str).str.lower().eq("true")].copy()
    sell_over = sku[sku.get("store_sell_through_rate_90d_over_100_flag", "").astype(str).str.lower().eq("true")].copy()
    has_stock_no_may = sku[sku.get("in_stock_but_may_sales_zero_flag", "").astype(str).str.lower().eq("true")].copy()
    no_sales = sku[sku.get("no_sales_flag", "").astype(str).str.lower().eq("true")].copy()
    weekly_all_missing = sku[sku.get("weekly_match_status", "").eq("周五数据未匹配")].copy()
    weekly_partial_missing = sku[sku.get("weekly_match_status", "").eq("部分目标区域周五数据未匹配")].copy()
    trend_cols = ["sku_code", "product_name"] + [col for col in sku.columns if col.startswith("2026-") and any(token in col for token in ["sales_qty", "gmv", "gross_profit"])]
    monthly_trend = sku[[col for col in trend_cols if col in sku.columns]].copy()
    gmv_profit = pd.DataFrame([{
        "累计销量（含一盘货）": metrics["total_sales_qty_including_yipan"],
        "累计销量（剔除一盘货）": metrics["total_sales_qty_excluding_yipan"],
        "GMV": metrics["total_gmv"],
        "毛利额": metrics["total_gross_profit"],
        "毛利率": metrics["weighted_gross_margin"],
    }])
    field_definitions = pd.DataFrame([
        {"字段": "stock_rate", "中文名称": "现货率", "口径": "有库存门店数 ÷ 启用门店数"},
        {"字段": "sku_stock_rate", "中文名称": "SKU现货率", "口径": "SUM(目标区域有库存门店数) ÷ SUM(目标区域启用门店数)"},
        {"字段": "store_sell_through_rate_90d", "中文名称": "近90天门店动销率", "口径": "剔除一盘货动销门店数_近90天 ÷ 有库存门店数"},
        {"字段": "sku_store_sell_through_rate_90d", "中文名称": "SKU近90天门店动销率", "口径": "SUM(目标区域剔除一盘货动销门店数_近90天) ÷ SUM(目标区域有库存门店数)"},
        {"字段": "sales_store_count_including_yipan", "中文名称": "近90天动销门店数（含一盘货）", "口径": "仅保留展示，不参与默认近90天门店动销率"},
        {"字段": "gmv_total", "中文名称": "GMV", "口径": "SUM(总销售额)，剔除一盘货口径"},
        {"字段": "gross_margin", "中文名称": "毛利率", "口径": "SUM(总毛利额) ÷ SUM(总销售额)"},
    ])
    acceptance = pd.DataFrame([
        {"验收项": "SKU总数为1735", "状态": "待人工确认"},
        {"验收项": "SKU×区域明细为5666且无湖南", "状态": "待人工确认"},
        {"验收项": "现货率口径为G÷F", "状态": "待人工确认"},
        {"验收项": "近90天门店动销率口径为I÷G", "状态": "待人工确认"},
        {"验收项": "J列仅作为含一盘货动销门店数保留", "状态": "待人工确认"},
        {"验收项": "未匹配周五数据保持空值", "状态": "待人工确认"},
        {"验收项": "候选版本未发布且正式看板未修改", "状态": "待人工确认"},
    ])
    special_scope = detail[detail.get("scope_parse_status", "").eq("已业务确认")].copy()
    unmatched_campaign_path = WORK_ROOT / "unmatched_campaign_products.csv"
    unmatched_campaign = read_csv(unmatched_campaign_path) if unmatched_campaign_path.exists() else pd.DataFrame()
    data_quality = pd.DataFrame([quality])

    audit_pack = DATA / "B2A8候选版本最终人工验收包.xlsx"
    write_xlsx(audit_pack, {
        "候选版本总览": overview,
        "SKU主表": sku,
        "SKU×区域明细": detail,
        "过会类型汇总": meeting_summary,
        "采购类型汇总": procurement_summary,
        "采购负责人汇总": purchaser_summary,
        "经营区域汇总": region_summary,
        "过会月份汇总": approval_summary,
        "问题标签汇总": problem_summary,
        "现货率为0": stock_zero,
        "0＜现货率＜50%": stock_between,
        "近90天门店动销率为0": sell_zero,
        "近90天动销率超过100": sell_over,
        "有库存但5月销量为0": has_stock_no_may,
        "无销售SKU": no_sales,
        "周五全部未匹配SKU": weekly_all_missing,
        "周五部分未匹配SKU": weekly_partial_missing,
        "月度销量趋势": monthly_trend,
        "GMV与毛利汇总": gmv_profit,
        "特殊铺货范围映射": special_scope,
        "运动补品空编码未匹配": unmatched_campaign,
        "数据质量提示": data_quality,
        "指标口径说明": field_definitions,
        "发布前验收清单": acceptance,
    })

    diff_rows = []
    candidate_diff_values = {
        "SKU数": metrics["sku_count"],
        "有效计算现货率SKU数": metrics["stock_rate_valid_sku_count"],
        "现货率为0 SKU数": metrics["stock_rate_zero_sku_count"],
        "0＜现货率＜50% SKU数": metrics["stock_rate_between_0_and_50_sku_count"],
        "低现货率SKU总数": metrics["low_stock_rate_sku_count"],
        "当前有库存但5月销量为0 SKU数": metrics["in_stock_but_may_sales_zero_sku_count"],
        "广深库存待补充SKU数": "新候选不再使用该旧口径",
    }
    reasons = {
        "SKU数": "新增运动式补品，SKU范围由旧新品会扩展为新品会+运动式补品。",
        "有效计算现货率SKU数": "库存数据源切换为周五启用、库存、动销数据，并严格区分未匹配与0值。",
        "现货率为0 SKU数": "新周五数据下目标区域内没有SUM(G)=0且SUM(F)>0的SKU。",
        "0＜现货率＜50% SKU数": "周五数据源和铺货范围重新确认后低现货率分布变化。",
        "低现货率SKU总数": "低现货率=现货率为0+0＜现货率＜50%，不是计算错误。",
        "当前有库存但5月销量为0 SKU数": "SKU范围扩大且5月销量按候选目标铺货范围匹配。",
        "广深库存待补充SKU数": "广州、深圳不再统一使用旧库存暂缺口径，改为周五数据匹配状态。",
    }
    for metric_name, formal_value in FORMAL_METRICS.items():
        diff_rows.append({
            "指标": metric_name,
            "正式看板旧指标": formal_value,
            "新候选指标": candidate_diff_values[metric_name],
            "差异说明": reasons[metric_name],
        })
    diff_book = DATA / "B2A8新候选与正式看板指标差异.xlsx"
    write_xlsx(diff_book, {
        "指标差异": pd.DataFrame(diff_rows),
        "差异来源说明": pd.DataFrame([
            {"序号": 1, "差异来源": "新增运动式补品"},
            {"序号": 2, "差异来源": "SKU范围变化"},
            {"序号": 3, "差异来源": "库存数据源由旧库存分析表切换为周五数据"},
            {"序号": 4, "差异来源": "铺货范围重新确认"},
            {"序号": 5, "差异来源": "广州、深圳不再统一标记库存数据暂缺"},
            {"序号": 6, "差异来源": "周五数据未匹配与数值0严格区分"},
            {"序号": 7, "差异来源": "现货率为0采用新周五数据真实计算"},
            {"序号": 8, "差异来源": "目标经营区域发生变化"},
        ]),
    })

    docs = {}
    docs["overview"] = DOCS / "phase3b2a8-candidate-overview-report.md"
    docs["metric"] = DOCS / "phase3b2a8-metric-definition-report.md"
    docs["field"] = DOCS / "phase3b2a8-page-field-and-filter-spec.md"
    docs["contract"] = DOCS / "phase3b2a8-candidate-preview-data-contract.md"
    docs["checklist"] = DOCS / "phase3b2a8-user-acceptance-checklist.md"
    docs["stage"] = DOCS / "phase3b2a8-reports-stage-report.md"

    docs["overview"].write_text(f"""# B2A.8 候选版本总览报告

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 候选基本信息

- candidate_id：{candidate_id}
- candidate_status：building
- 创建时间：{manifest.get('created_at', '')}
- 数据批次：{manifest.get('source_batch', '')}
- 统计月份：2026-01 至 2026-06
- 6月统计截止日期：2026-06-17
- 是否使用旧库存数据源：否
- 是否已发布：否
- 是否已登记索引：否

## SKU构成

- 新品会：1318
- 运动式补品：339
- 新品会与运动式补品：78
- 合计：1735
- 运动式补品空编码未匹配记录：1
- 重复SKU属性：以新品基础数据为准

## 采购类型

- 集采：560
- 地采：1175
- 标准采购类型仅允许集采、地采；非标准采购类型按地采处理。

## 铺货范围

1735个SKU均已有明确铺货范围，SKU×区域明细5666条，SKU×区域无重复，不包含湖南，不由库存、销量或GMV反推铺货范围。

## 周五数据匹配

- 周五数据匹配区域行数：4400
- 周五数据未匹配区域行数：1266
- 未匹配字段保持空值，未匹配不等于0，不判定为现货率为0或近90天门店动销率为0。

## 月度销售

- 有销售SKU：1259
- 无销售SKU：476
- 累计销量（含一盘货）：488217
- 累计销量（剔除一盘货）：400105
- GMV：14887822.22
- 毛利额：2682741.90
- 加权毛利率：18.0197%
- 6月为截至17日的不完整月。
""", encoding="utf-8")

    docs["metric"].write_text("""# B2A.8 指标口径说明

## 现货率

区域级现货率 = 有库存门店数 ÷ 启用门店数。

SKU现货率 = SUM(目标区域有库存门店数) ÷ SUM(目标区域启用门店数)。

总体加权现货率 = SUM(有效区域有库存门店数) ÷ SUM(有效区域启用门店数)。

分类：现货率为0、0＜现货率＜50%、低现货率。低现货率为前两类之和。

## 近90天门店动销率

区域级近90天门店动销率 = 剔除一盘货动销门店数_近90天 ÷ 有库存门店数。

SKU近90天门店动销率 = SUM(目标区域剔除一盘货动销门店数_近90天) ÷ SUM(目标区域有库存门店数)。

总体加权近90天门店动销率 = SUM(有效区域剔除一盘货动销门店数_近90天) ÷ SUM(有效区域有库存门店数)。

默认分子使用I列；J列为近90天动销门店数（含一盘货），仅保留在明细。近90天门店动销率允许超过100%，不截断；当前不设置低近90天门店动销率阈值。

## GMV和毛利率

GMV = SUM(总销售额)。总销售额为剔除一盘货口径，候选数据未生成其他GMV字段。

毛利率 = SUM(总毛利额) ÷ SUM(总销售额)，采用加权计算，不平均SKU、城市或月份毛利率。

## 当前有库存但5月销量为0

当前有库存门店数 > 0 且 2026年5月剔除一盘货销量 = 0。该标签与近90天门店动销率为0不同。
""", encoding="utf-8")

    docs["field"].write_text("""# B2A.8 页面字段和筛选器说明

## 页面筛选器

- 过会类型
- 采购类型
- 经营区域
- 采购负责人多选
- 过会月份
- 过会开始时间
- SKU/商品名称搜索
- 周五匹配状态
- 销售匹配状态
- 问题标签

不得存在过会结束时间、拼接采购类型、多人姓名拼成的单一采购负责人选项。

## 页面指标名称

监控SKU数、启用门店数、有库存门店数、库存数量、现货率、近90天门店动销率、累计销量（含一盘货）、累计销量（剔除一盘货）、GMV、GMV贡献占比、毛利额、毛利率、毛利贡献占比。

## 页面明细字段

SKU编码、商品名称、过会类型、规格、生产厂家、品牌、采购负责人、采购类型、原始铺货范围、标准化铺货范围、过会时间、过会月份、启用门店数、有库存门店数、库存数量、近90天动销门店数（剔除一盘货）、近90天动销门店数（含一盘货）、现货率、近90天门店动销率、两套累计销量、GMV、毛利额、毛利率、问题标签。
""", encoding="utf-8")

    docs["contract"].write_text(f"""# B2A.8 候选页面预览数据契约

前端候选预览应读取：

- candidate_manifest.json
- candidate_metrics.json
- sku_summary.csv
- sku_region_detail.csv
- region_summary.csv
- procurement_type_summary.csv
- purchaser_summary.csv
- meeting_type_summary.csv
- approval_month_summary.csv
- problem_summary.csv
- candidate_filter_options.json

当前候选状态为 building，不能作为正式看板。页面必须展示“候选版本，尚未发布”。页面不得读取旧正式指标替代候选指标。

筛选后指标、明细和导出必须联动。采购负责人多选采用OR。SKU总数按唯一SKU去重，区域明细按SKU×区域展示。
""", encoding="utf-8")

    docs["checklist"].write_text("""# B2A.8 发布前人工验收清单

## 数据范围

- 1735个SKU
- 三种过会类型数量正确
- 集采560，地采1175
- 5666条SKU×区域
- 无湖南
- 特殊铺货范围正确

## 指标

- 现货率G÷F
- SKU现货率SUM(G)÷SUM(F)
- 近90天门店动销率I÷G
- SKU近90天门店动销率SUM(I)÷SUM(G)
- GMV、毛利率、两套销量、5月零销量标签

## 筛选

过会类型、采购类型、经营区域、采购负责人多选、过会月份、搜索、问题标签。

## 明细

规格、生产厂家、两类动销门店数、现货率、近90天门店动销率、两套销量、GMV、毛利。

## 数据状态

未匹配保持空值；真实0值正常显示；近90天门店动销率超过100%不截断；无销售SKU保留；原始Excel未修改；正式看板未修改。
""", encoding="utf-8")

    consistency_checks = {
        "SKU总数1735": int(metrics["sku_count"]) == 1735,
        "SKU区域5666": int(metrics["sku_region_row_count"]) == 5666,
        "过会类型数量一致": metrics["meeting_type_counts"] == {"新品会": 1318, "运动式补品": 339, "新品会与运动式补品": 78},
        "采购类型数量一致": metrics["procurement_type_counts"] == {"地采": 1175, "集采": 560},
        "现货率指标一致": (metrics["stock_rate_valid_sku_count"], metrics["stock_rate_zero_sku_count"], metrics["stock_rate_between_0_and_50_sku_count"], metrics["low_stock_rate_sku_count"]) == (1330, 0, 71, 71),
        "近90天门店动销率指标一致": (metrics["store_sell_through_rate_90d_valid_sku_count"], metrics["store_sell_through_rate_90d_zero_sku_count"], metrics["store_sell_through_rate_90d_over_100_sku_count"]) == (1281, 11, 92),
        "销量一致": (float(metrics["total_sales_qty_including_yipan"]), float(metrics["total_sales_qty_excluding_yipan"])) == (488217.0, 400105.0),
        "GMV一致": abs(float(metrics["total_gmv"]) - 14887822.22) < 1e-6,
        "毛利额一致": abs(float(metrics["total_gross_profit"]) - 2682741.90) < 1e-6,
        "毛利率一致": abs(float(metrics["weighted_gross_margin"]) - 0.18019706713021186) < 1e-12,
        "5月零销量标签356": int(metrics["in_stock_but_may_sales_zero_sku_count"]) == 356,
        "无销售SKU476": int(metrics["no_sales_sku_count"]) == 476,
        "中文名称统一": "近90天门店动销率" in docs["metric"].read_text(encoding="utf-8"),
        "不使用J除G": "J÷G" not in docs["metric"].read_text(encoding="utf-8"),
        "不存在含一盘货GMV": "含一盘货GMV" not in docs["metric"].read_text(encoding="utf-8"),
        "正式看板未修改": checkpoint.get("formal_dashboard_unchanged") is True,
        "候选索引未登记": ((VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else "") == before_index,
        "未创建有效候选目录": {path.name for path in VERSIONS.glob("candidate_*") if path.is_dir()} == before_dirs,
    }
    failed = [name for name, ok in consistency_checks.items() if not ok]
    status = "blocked" if failed else "passed"
    report_stage = {
        "stage": "reports",
        "status": status,
        "candidate_id": candidate_id,
        "candidate_status": "building",
        "reports_generated": [str(path) for path in docs.values()],
        "excel_workbooks_generated": [str(audit_pack), str(diff_book)],
        "consistency_checks_total": len(consistency_checks),
        "consistency_checks_passed": sum(1 for ok in consistency_checks.values() if ok),
        "consistency_checks_failed": len(failed),
        "blocking_issue_count": len(failed),
        "duration_seconds": time.time() - start_ts,
        "output_files": {
            "candidate_overview_report": str(docs["overview"]),
            "metric_definition_report": str(docs["metric"]),
            "page_field_and_filter_spec": str(docs["field"]),
            "candidate_preview_data_contract": str(docs["contract"]),
            "user_acceptance_checklist": str(docs["checklist"]),
            "reports_stage_report": str(docs["stage"]),
            "audit_pack": str(audit_pack),
            "formal_diff_workbook": str(diff_book),
        },
        "failed_checks": failed,
    }
    docs["stage"].write_text(f"""# B2A.8 reports 阶段报告

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 结果

- 状态：{status}
- candidate_id：{candidate_id}
- candidate_status：building
- Markdown报告数：{len(docs)}
- Excel审核包数：2
- 一致性校验总数：{len(consistency_checks)}
- 通过：{report_stage['consistency_checks_passed']}
- 失败：{len(failed)}
- 阻断项：{'; '.join(failed) if failed else '无'}

## 保护

- 未执行tests
- 未发布候选版本
- 未登记候选索引
- 未切换正式版本
- 未覆盖正式看板
- 未修改frontend页面代码
- 未修改原始Excel
""", encoding="utf-8")
    write_json(REPORTS / "checkpoint.json", report_stage)
    return report_stage
