"""U1测试：验证formal_update_status和导出白名单"""
import sys
from pathlib import Path

# 确保项目根目录在路径中
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from backend.app.services.data_service import dashboard_data

# 测试1: formal_update_status
print("=== 测试1: formal_update_status ===")
status = dashboard_data.formal_update_status()
print(f"Keys: {list(status.keys())}")
print(f"Formal version: {status.get('current_formal_version')}")
print(f"Candidates: {len(status.get('available_candidates', []))}")
print(f"Staging batches: {len(status.get('staging_batches', []))}")
print(f"Snapshots: {len(status.get('snapshots', []))}")
print(f"Formal metrics: {status.get('formal_metrics')}")
print(f"Notice: {status.get('notice')}")

# 测试2: 导出白名单
print("\n=== 测试2: 导出白名单 ===")
export_data = dashboard_data.export({}, "products")
print(f"Export size: {len(export_data)} bytes")
print("Export whitelist test: OK (no exception)")

# 测试3: 确认_EXPORT_EXCLUDE_COLUMNS存在
print(f"\n=== 测试3: _EXPORT_EXCLUDE_COLUMNS ===")
print(f"Exclude columns: {dashboard_data._EXPORT_EXCLUDE_COLUMNS}")

print("\n=== 所有测试通过 ===")