"""
热修复基线验证脚本 - 在修改前运行，确认正式指标基线值
"""
import sys, os, json, math
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..'))

from backend.app.services.data_service import dashboard_data, _num, _sum, _rate, JC, DC, RATE_ZERO, POS_LOW

def main():
    results = {}
    errors = []

    # 1. 基线指标验证
    s = dashboard_data.summary_cards()
    results['sku_count'] = s.get('sku_count')
    results['valid_stock_rate_sku_count'] = s.get('valid_stock_rate_sku_count')
    results['weighted_stock_rate'] = s.get('weighted_stock_rate')
    results['zero_stock_rate_sku_count'] = s.get('zero_stock_rate_sku_count')
    results['positive_low_stock_rate_sku_count'] = s.get('positive_low_stock_rate_sku_count')
    results['low_stock_rate_total_sku_count'] = s.get('low_stock_rate_total_sku_count')
    results['has_stock_no_recent_sales_sku_count'] = s.get('has_stock_no_recent_sales_sku_count')
    results['gz_sz_inventory_pending_sku_count'] = s.get('gz_sz_inventory_pending_sku_count')

    # 2. 正式版本指标
    fus = dashboard_data.formal_update_status()
    fm = fus.get('formal_metrics', {})
    results['formal_sku_count'] = fm.get('sku_count')
    results['formal_sku_region_count'] = fm.get('sku_region_count')
    results['formal_gmv'] = fm.get('gmv')
    results['formal_gross_margin_rate'] = fm.get('gross_margin_rate')

    # 3. 基线断言
    baseline = {
        'sku_count': 1735,
        'sku_region_count': 5666,
        'valid_stock_rate_sku_count': 1330,
        'zero_stock_rate_sku_count': 0,
        'low_stock_rate_total_sku_count': 71,
        'gmv': 14887822.22,
        'gross_margin_rate_pct': 18.0197,
    }

    checks = []
    checks.append(('SKU数', results['sku_count'], baseline['sku_count'], results['sku_count'] == baseline['sku_count']))
    checks.append(('SKU×区域', results['formal_sku_region_count'], baseline['sku_region_count'], results['formal_sku_region_count'] == baseline['sku_region_count']))
    checks.append(('有效计算现货率SKU', results['valid_stock_rate_sku_count'], baseline['valid_stock_rate_sku_count'], results['valid_stock_rate_sku_count'] == baseline['valid_stock_rate_sku_count']))
    checks.append(('现货率为0', results['zero_stock_rate_sku_count'], baseline['zero_stock_rate_sku_count'], results['zero_stock_rate_sku_count'] == baseline['zero_stock_rate_sku_count']))
    checks.append(('现货率低于50%总数', results['low_stock_rate_total_sku_count'], baseline['low_stock_rate_total_sku_count'], results['low_stock_rate_total_sku_count'] == baseline['low_stock_rate_total_sku_count']))
    checks.append(('GMV', results['formal_gmv'], baseline['gmv'], abs(float(results['formal_gmv'] or 0) - baseline['gmv']) < 0.01))
    gmr = results['formal_gross_margin_rate']
    gmr_pct = float(gmr or 0) * 100
    checks.append(('毛利率%', f'{gmr_pct:.4f}%', f'{baseline["gross_margin_rate_pct"]:.4f}%', abs(gmr_pct - baseline['gross_margin_rate_pct']) < 0.001))

    # 4. 数据结构验证
    detail = dashboard_data.detail
    summary = dashboard_data.summary
    detail_cols = list(detail.columns)
    summary_cols = list(summary.columns)
    results['detail_has_approval_month'] = 'approval_month' in detail_cols
    results['detail_has_weekly_match_status'] = 'weekly_match_status' in detail_cols
    results['detail_has_sales_store_count_excluding_yipan'] = 'sales_store_count_excluding_yipan' in detail_cols
    results['detail_has_store_sell_through_rate_90d'] = 'store_sell_through_rate_90d' in detail_cols
    results['summary_has_approval_month'] = 'approval_month' in summary_cols
    results['summary_has_weekly_match_status'] = 'weekly_match_status' in summary_cols

    # 5. 输出结果
    out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '_hotfix_baseline_result.txt')
    with open(out_path, 'w', encoding='utf-8') as f:
        f.write("=== 热修复基线验证 ===\n\n")
        f.write("--- 基线断言 ---\n")
        all_pass = True
        for name, actual, expected, passed in checks:
            status = "PASS" if passed else "FAIL"
            if not passed:
                all_pass = False
            f.write(f"  [{status}] {name}: 实际={actual}, 期望={expected}\n")
        f.write(f"\n总结果: {'ALL PASS' if all_pass else 'HAS FAILURES'}\n")

        f.write("\n--- 全部指标值 ---\n")
        for k, v in results.items():
            f.write(f"  {k}: {v}\n")

        f.write("\n--- 数据列可用性 ---\n")
        for k, v in results.items():
            if k.startswith('detail_has_') or k.startswith('summary_has_'):
                f.write(f"  {k}: {v}\n")

    print(f"Baseline verification {'PASSED' if all_pass else 'FAILED'}")
    print(f"Results written to {out_path}")
    return all_pass

if __name__ == '__main__':
    main()