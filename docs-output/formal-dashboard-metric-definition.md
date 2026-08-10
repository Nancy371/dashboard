# 正式数据更新中心 — 指标口径定义文档

> 版本：2026-06-26 P1热修复更新  
> 适用范围：正式数据更新中心页面（formal-dashboard）  
> 数据源：formal-products.csv / B2A.8 输出

---

## 一、率板块指标（6卡片）

### 1.1 新品SKU数

- **口径**：去重SKU编码计数
- **数据源**：`sku_code` 列去重
- **当前值**：1735

### 1.2 有效计算双值卡（现货率SKU / 剔除一盘货动销率SKU）

- **有效计算现货率SKU**：`store_in_stock_rate` 非NaN的SKU数（即 `in_stock_store_count` > 0 的SKU数）
- **有效计算剔除一盘货门店动销率SKU**：`sell_through_rate_valid_flag` = True 的SKU数（动销率分母必须有库存门店数，剔除一盘货）
- **当前值**：现货率SKU=1330，动销率SKU=1281

### 1.3 现货率低于50%总数

- **口径**：SKU加权现货率 < 50% 的SKU数
- **分桶**：
  - 现货率为0（`stock_rate_bucket` = "现货率为0"）
  - 0 < 现货率 < 50%（`stock_rate_bucket` = "0<现货率<50%"）
- **总数** = 现货率为0 + 0 < 现货率 < 50%
- **当前值**：0 + 71 = 71

### 1.4 近90天剔除一盘货门店动销率低于50%总数

- **口径**：SKU加权近90天剔除一盘货门店动销率 < 50% 的SKU数
- **分桶**：
  - 动销率为0（`sell_through_rate_bucket` = "近90天剔除一盘货门店动销率为0"）
  - 0 < 动销率 < 50%（`sell_through_rate_bucket` = "0<近90天剔除一盘货门店动销率<50%"）
- **总数** = 动销率为0 + 0 < 动销率 < 50%
- **当前值**：747
- **注意**：动销率允许超过100%，不截断

### 1.5 集采成功率

- **口径**：集采SKU中成功数 ÷ 集采SKU总数
- **成功判定**：`weekly_match_status` ≠ "周五数据未匹配" 且 `enabled_store_count` > 0
- **失败判定**：`weekly_match_status` = "周五数据未匹配" 或 `enabled_store_count` = 0
- **失败原因**：
  - `submission_failure_reasons` = "周五数据未匹配"（当 weekly_match_status 为"周五数据未匹配"）
  - `submission_failure_reasons` = "启用门店数为0"（当 enabled_store_count = 0 且非未匹配）
- **API字段**：`central_procurement_success.rate` / `.success_sku_count` / `.total_sku_count`
- **当前值**：88.21%（494/560）
- **边界**：分母为0时显示"--"，不显示0%

### 1.6 地采成功率

- **口径**：地采SKU中成功数 ÷ 地采SKU总数
- **判定逻辑**：同1.5
- **API字段**：`local_procurement_success.rate` / `.success_sku_count` / `.total_sku_count`
- **当前值**：83.83%（985/1175）
- **边界**：分母为0时显示"--"，不显示0%

---

## 二、区域双指标图

### 2.1 区域现货率

- **口径**：区域级 `store_in_stock_rate` = `in_stock_store_count` / `enabled_store_count`；原始现货率超过 100% 时，页面、筛选、排序和导出统一按 100% 使用和展示，原始分子、分母不变。
- **图表**：蓝色条形（#1677ff）
- **有效标志**：`stock_rate_valid` = true 表示该区域有有效数据（enabled_store_count > 0）

### 2.2 区域近90天剔除一盘货门店动销率

- **口径**：区域级 `store_sell_through_rate_90d` = `sales_store_count_excluding_yipan` / `in_stock_store_count`
- **图表**：绿色条形（#22c55e），与现货率并列展示
- **有效标志**：`sell_through_rate_valid` = true 表示该区域有有效数据（in_stock_store_count > 0）
- **注意**：动销率允许超过100%

---

## 三、提报新品成功状态

### 3.1 submission_success_status

- **值域**："成功" / "失败"
- **判定**：
  - 成功：`weekly_match_status` ≠ "周五数据未匹配" 且 `enabled_store_count` > 0
  - 失败：`weekly_match_status` = "周五数据未匹配" 或 `enabled_store_count` = 0

### 3.2 submission_failure_reasons

- **值域**："周五数据未匹配" / "启用门店数为0" / NaN
- **仅失败SKU有值**，成功SKU为NaN
- **导出排除**：`submission_failure_reasons` 列不包含在导出Excel中

---

## 四、SKU明细新增字段

### 4.1 approval_month（过会月份）

- **口径**：从 `approval_date` 提取YYYY-MM格式
- **显示**：纯运动式补品（无过会日期）显示"--"
- **筛选**：支持过会月份下拉筛选
- **API**：`/api/approval-months` 返回所有可用月份列表
- **当前值**：2025-10 ~ 2026-06（9个月份），339个"不适用"

---

## 五、原有指标口径（不变）

### 5.1 GMV

- **口径**：SUM(总销售额)，剔除一盘货
- **当前值**：14,887,822.22

### 5.2 毛利率

- **口径**：SUM(总毛利额) / SUM(总销售额)，加权计算
- **当前值**：18.0197%

### 5.3 现货率（原有）

- **SKU加权现货率**：SUM(有库存门店数) / SUM(启用门店数)
- **有效计算现货率SKU**：in_stock_store_count > 0 的SKU数 = 1330

### 5.4 库存覆盖率

- **口径**：SUM(inventory_matched_region_count) / SUM(target_region_count)

---

## 六、筛选条件下成功率计算

- 区域筛选时：成功率按该区域单独判断（不使用全局值）
- 采购类型筛选时：成功率按该类型单独计算
- 组合筛选时：交集后计算

---

## 七、数据保护条件

- 不修改正式CSV/JSON/Excel/formal-version.json
- 不重跑B2A.8
- 不覆盖正式数据
- 新增指标计算失败时页面继续可用（优雅降级）
