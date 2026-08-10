#!/usr/bin/env python3
"""Post-publish smoke test for formal dashboard."""
import urllib.request
import json

API = "http://localhost:8000/api"

def api(path):
    return json.loads(urllib.request.urlopen(f"{API}{path}").read())

passed = 0
failed = 0

def check(name, condition, detail=""):
    global passed, failed
    if condition:
        passed += 1
        print(f"[PASS] {name}" + (f": {detail}" if detail else ""))
    else:
        failed += 1
        print(f"[FAIL] {name}" + (f": {detail}" if detail else ""))

# 1. Health check
h = api("/health")
check("health data_version", h["data_version"] == "formal:candidate_20260624_152752", h["data_version"])
check("health formal_version present", "formal_version" in h)

# 2. Summary
s = api("/summary")
check("summary sku_count=1735", s["sku_count"] == 1735, str(s["sku_count"]))
check("summary weighted_stock_rate", abs(s["weighted_stock_rate"] - 0.957) < 0.01, str(s["weighted_stock_rate"]))
check("summary valid_stock_rate_sku_count=1330", s["valid_stock_rate_sku_count"] == 1330, str(s["valid_stock_rate_sku_count"]))

# 3. Summary with procurement_type filter
s_jc = api("/summary?procurement_type=%E9%9B%86%E9%87%87")
check("summary JC filter sku_count=560", s_jc["sku_count"] == 560, str(s_jc["sku_count"]))

# 4. Products pagination
p1 = api("/products?page=1&page_size=10")
check("products page 1", p1["page"] == 1 and len(p1["items"]) == 10, f"total={p1['total']}")
p2 = api("/products?page=2&page_size=10")
check("products page 2", p2["page"] == 2 and len(p2["items"]) == 10)

# 5. Products sort
ps = api("/products?page=1&page_size=5&sort_field=store_in_stock_rate&sort_order=ascend")
check("products sort by store_in_stock_rate", len(ps["items"]) == 5)

# 6. Regions
r = api("/regions")
check("regions count=11", len(r) == 11, str(len(r)))

# 7. Purchasers
pu = api("/purchasers")
check("purchasers count>0", len(pu) > 0, str(len(pu)))

# 8. Sales trend
st = api("/sales-trend")
check("sales-trend 6 months", len(st.get("values", [])) == 6, str(len(st.get("values", []))))

# 9. Product regions
if p1["items"]:
    sku_code = p1["items"][0]["sku_code"]
    pr = api(f"/products/{sku_code}/regions")
    check("product regions", len(pr) > 0, f"sku={sku_code}, regions={len(pr)}")

# 10. Summary with region filter
sr = api("/summary?region=%E5%B9%BF%E5%B7%9E")
check("summary region filter", sr["sku_count"] > 0, f"sku_count={sr['sku_count']}")

# 11. Candidate API still works
ch = api("/candidate/health")
check("candidate health", ch["status"] == "ok", ch.get("candidate_id", ""))

print()
print(f"Results: {passed} passed, {failed} failed")
if failed > 0:
    print("SMOKE TESTS FAILED")
    exit(1)
else:
    print("ALL SMOKE TESTS PASSED")