export type Summary = {
  sku_count: number;
  central_procurement_sku_count: number;
  local_procurement_sku_count: number;
  valid_stock_rate_sku_count: number;
  weighted_stock_rate: number | null;
  zero_stock_rate_sku_count: number;
  positive_low_stock_rate_sku_count: number;
  low_stock_rate_total_sku_count: number;
  low_rate_ratio_denominator: number;
  has_stock_no_recent_sales_sku_count: number;
  gz_sz_inventory_pending_sku_count: number;
  inventory_coverage_rate: number | null;
};

export type Filters = {
  procurement_type?: string;
  region?: string;
  purchaser?: string;
  keyword?: string;
  issue_type?: string;
  inventory_status?: string;
};
