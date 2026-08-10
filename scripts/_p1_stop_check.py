"""P1停止条件核查 - 12项基线保护"""
import hashlib, json, os, urllib.request

def check():
    results = []
    
    # 1. 正式数据哈希未变化
    manifest = json.load(open('hotfix-backups/dashboard_metric_success_approval_month_20260626_125725/backup_manifest.json', encoding='utf-8'))
    data_hashes = manifest['data_hashes_before']
    hash_ok = True
    for f, expected in data_hashes.items():
        actual = hashlib.sha256(open(f,'rb').read()).hexdigest()[:16]
        if actual != expected:
            hash_ok = False
            print(f"  HASH MISMATCH: {f} expected={expected} actual={actual}")
    results.append(("1.正式数据哈希未变化", hash_ok))
    
    # 2. formal-version.json未变化
    fv_hash = hashlib.sha256(open('versions/formal-version.json','rb').read()).hexdigest()[:16]
    results.append(("2.formal-version.json", fv_hash == "9db27b82729f36eb"))
    
    # 3. 无新candidate（P1期间未生成）
    candidates = sorted([d for d in os.listdir('versions') if d.startswith('candidate_') and not d.startswith('.')])
    # 检查是否有2026-06-26之后创建的candidate
    new_candidates = [c for c in candidates if c > 'candidate_20260626']
    results.append(("3.无新candidate(P1期间)", len(new_candidates) == 0))
    
    # 4. SKU数
    summary = json.loads(urllib.request.urlopen('http://localhost:8000/api/summary').read())
    results.append(("4.sku_count=1735", summary["sku_count"] == 1735))
    
    # 5. SKU区域数
    status = json.loads(urllib.request.urlopen('http://localhost:8000/api/formal-update/status').read())
    results.append(("5.sku_region_count=5666", status["formal_metrics"]["sku_region_count"] == 5666))
    
    # 6. 基线指标
    results.append(("6.valid_sell_through=1281", summary["valid_sell_through_rate_sku_count"] == 1281))
    results.append(("  low_stock=71", summary["low_stock_rate_total_sku_count"] == 71))
    results.append(("  has_stock_no_sales=356", summary["has_stock_no_recent_sales_sku_count"] == 356))
    
    # 7. 成功率筛选一致性
    gz = json.loads(urllib.request.urlopen('http://localhost:8000/api/summary?region=%E5%B9%BF%E5%B7%9E').read())
    jc_r = gz['central_procurement_success']['success_sku_count'] / gz['central_procurement_success']['total_sku_count']
    dc_r = gz['local_procurement_success']['success_sku_count'] / gz['local_procurement_success']['total_sku_count']
    jc_match = abs(jc_r - gz['central_procurement_success']['rate']) < 0.0001
    dc_match = abs(dc_r - gz['local_procurement_success']['rate']) < 0.0001
    results.append(("7.成功率筛选一致", jc_match and dc_match))
    
    # 8. U2未启动
    results.append(("8.U2未启动", status["update_center_stage"] == "U1"))
    
    # 9. 更新中心按钮
    results.append(("9.按钮未启用", not status["formal_update_enabled"]))
    
    # 10. GMV
    results.append(("10.GMV=14887822.22", status["formal_metrics"]["gmv"] == 14887822.22))
    
    # 11. 毛利率
    results.append(("11.毛利率~18.02%", abs(status["formal_metrics"]["gross_margin_rate"] - 0.180197) < 0.001))
    
    # 12. 集采/地采成功率
    jc = summary['central_procurement_success']
    dc = summary['local_procurement_success']
    results.append(("12.集采88.21%", abs(jc['rate'] - 0.8821) < 0.001))
    results.append(("  地采83.83%", abs(dc['rate'] - 0.8383) < 0.001))
    
    print("\n=== P1停止条件核查结果 ===")
    all_pass = True
    for name, ok in results:
        print(f"  {name}: {'PASS' if ok else 'FAIL'}")
        if not ok:
            all_pass = False
    print(f"\n总计: {sum(1 for _,ok in results if ok)}/{len(results)} PASS")
    print(f"结论: {'全部通过 - 无停止条件触发' if all_pass else '存在FAIL - 需要排查'}")

if __name__ == "__main__":
    check()