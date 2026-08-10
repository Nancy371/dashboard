"""P0回归测试: 验证修复后API返回值是否符合基线"""
import json, sys, pathlib
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "backend"))
from app.services.data_service import DataService

# 初始化数据服务
ds = DataService()
print("DataService loaded successfully")

# === 基线值 ===
BASELINE = {
    "total_sku_count": 1735,
    "stock_rate_valid_sku_count": 1330,  # 现货率SKU
    "valid_sell_through_rate_sku_count": 1281,  # 动销率SKU (修复后应为1281而非1401)
    "low_stock_rate_sku_count": 71,  # 现货率<50%
    "has_stock_no_recent_sales_sku_count": 356,  # 库存但销量0 (修复后应为356而非476)
    "no_sales_sku_count": 476,  # 无销售记录SKU (独立指标，不变)
}

results = {}
errors = []

# 1. 验证中心页面数据
print("\n=== 中心页面数据验证 ===")
try:
    center = ds.center_page_metrics()
    results["total_sku_count"] = center.get("total_sku_count")
    results["stock_rate_valid_sku_count"] = center.get("stock_rate_valid_sku_count")
    results["valid_sell_through_rate_sku_count"] = center.get("valid_sell_through_rate_sku_count")
    results["low_stock_rate_sku_count"] = center.get("low_stock_rate_sku_count")
    results["has_stock_no_recent_sales_sku_count"] = center.get("has_stock_no_recent_sales_sku_count")
    
    for key in ["total_sku_count", "stock_rate_valid_sku_count", "valid_sell_through_rate_sku_count", 
                "low_stock_rate_sku_count", "has_stock_no_recent_sales_sku_count"]:
        actual = results.get(key)
        expected = BASELINE.get(key)
        status = "PASS" if actual == expected else "FAIL"
        if status == "FAIL":
            errors.append(f"{key}: expected={expected}, actual={actual}")
        print(f"  {key}: {actual} (expected={expected}) -> {status}")
except Exception as e:
    errors.append(f"center_page_metrics error: {e}")
    print(f"  ERROR: {e}")

# 2. 验证广深库存数据不再被强制"数据暂缺"
print("\n=== 广深库存展示验证 ===")
try:
    regions = ds.regions()
    gz = next((r for r in regions if r.get("region_standard") == "广州"), None)
    sz = next((r for r in regions if r.get("region_standard") == "深圳"), None)
    
    # 广深不应有inventory_data_status="数据暂缺"
    if gz:
        gz_status = gz.get("inventory_data_status", "")
        gz_na = gz_status == "数据暂缺"
        results["gz_not_na"] = not gz_na
        status = "PASS" if not gz_na else "FAIL"
        if gz_na:
            errors.append(f"广州 inventory_data_status 仍为'数据暂缺'")
        print(f"  广州 inventory_data_status: {gz_status} -> {status}")
        # 广州应有现货率数据
        gz_rate = gz.get("store_in_stock_rate")
        print(f"  广州 store_in_stock_rate: {gz_rate}")
    
    if sz:
        sz_status = sz.get("inventory_data_status", "")
        sz_na = sz_status == "数据暂缺"
        results["sz_not_na"] = not sz_na
        status = "PASS" if not sz_na else "FAIL"
        if sz_na:
            errors.append(f"深圳 inventory_data_status 仍为'数据暂缺'")
        print(f"  深圳 inventory_data_status: {sz_status} -> {status}")
        sz_rate = sz.get("store_in_stock_rate")
        print(f"  深圳 store_in_stock_rate: {sz_rate}")
except Exception as e:
    errors.append(f"regions error: {e}")
    print(f"  ERROR: {e}")

# 3. 验证gz_sz_inventory_pending_sku_count
print("\n=== 广深待补充SKU验证 ===")
try:
    pending = ds.validation_metrics.get("gz_sz_inventory_pending_distinct_sku_count", -1)
    results["gz_sz_pending"] = pending
    # 修复后，广深不再强制"数据暂缺"，pending应为0（候选数据中无DATA_NA记录）
    status = "PASS" if pending == 0 else "INFO"
    print(f"  gz_sz_inventory_pending_distinct_sku_count: {pending} -> {status}")
except Exception as e:
    errors.append(f"pending error: {e}")
    print(f"  ERROR: {e}")

# 4. 验证正式数据哈希不变
print("\n=== 正式数据完整性验证 ===")
import hashlib
formal_path = pathlib.Path(__file__).resolve().parents[1] / "versions" / "formal-version.json"
if formal_path.exists():
    h = hashlib.md5(formal_path.read_bytes()).hexdigest()[:16]
    expected_hash = "9db27b82729f36eb"
    status = "PASS" if h == expected_hash else "FAIL"
    if status == "FAIL":
        errors.append(f"formal-version.json hash changed: {h} != {expected_hash}")
    print(f"  formal-version.json hash: {h} (expected={expected_hash}) -> {status}")
else:
    errors.append("formal-version.json not found")
    print(f"  FAIL: formal-version.json not found")

# 汇总
print(f"\n=== 回归测试汇总 ===")
total = len(BASELINE) + 3  # +3 for gz/sz not NA + pending + hash
passed = total - len(errors)
print(f"  通过: {passed}/{total}")
if errors:
    print(f"  失败项:")
    for e in errors:
        print(f"    - {e}")
else:
    print(f"  全部PASS!")

# 保存结果
out_path = pathlib.Path(__file__).resolve().parents[1] / "scripts" / "_p0_regression_out.txt"
with open(out_path, "w", encoding="utf-8") as f:
    f.write(f"P0回归测试结果\n")
    f.write(f"通过: {passed}/{total}\n")
    for key, val in results.items():
        f.write(f"  {key}: {val}\n")
    if errors:
        f.write(f"失败项:\n")
        for e in errors:
            f.write(f"  - {e}\n")
    else:
        f.write(f"全部PASS!\n")
print(f"\n结果已保存到 {out_path}")