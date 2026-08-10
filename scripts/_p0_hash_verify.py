"""同算法同命令哈希完整性核查 - SHA-256[:16]"""
import hashlib, json, os
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
backup_manifest = ROOT / "hotfix-backups" / "p0_gz_sz_fix_20260626" / "backup_manifest.json"

def file_hash(path):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(8192), b''):
            h.update(chunk)
    return h.hexdigest()[:16]

# Load backup manifest
with open(backup_manifest, 'r', encoding='utf-8') as f:
    manifest = json.load(f)

print("=" * 60)
print("同算法同命令哈希完整性核查 (SHA-256[:16])")
print("=" * 60)

# Verify data files
all_pass = True
print("\n--- 数据文件哈希核查 ---")
for rel, expected_hash in manifest.get("data_hashes_before", {}).items():
    src = ROOT / rel
    if src.exists():
        current_hash = file_hash(src)
        match = current_hash == expected_hash
        status = "✓ PASS" if match else "✗ FAIL"
        if not match:
            all_pass = False
        print(f"  {status} {rel}")
        print(f"    备份哈希: {expected_hash}")
        print(f"    当前哈希: {current_hash}")
    else:
        print(f"  ✗ MISSING {rel}")
        all_pass = False

# Verify code files (should be DIFFERENT since we applied P0 fixes)
print("\n--- 代码文件哈希核查 (修复后应与备份不同) ---")
for rel, info in manifest.get("code_files", {}).items():
    src = ROOT / rel
    if src.exists():
        current_hash = file_hash(src)
        backup_hash = info["hash"]
        changed = current_hash != backup_hash
        status = "✓ CHANGED" if changed else "✗ UNCHANGED"
        print(f"  {status} {rel}")
        print(f"    备份哈希: {backup_hash}")
        print(f"    当前哈希: {current_hash}")
    else:
        print(f"  ✗ MISSING {rel}")

# Also hash formal-version.json with MD5 for cross-reference
formal_version_path = ROOT / "versions" / "formal-version.json"
if formal_version_path.exists():
    md5_hash = hashlib.md5(formal_version_path.read_bytes()).hexdigest().upper()
    print(f"\n--- formal-version.json MD5交叉参考 ---")
    print(f"  MD5 (大写): {md5_hash}")
    print(f"  SHA-256[:16]: {file_hash(formal_version_path)}")

print(f"\n{'=' * 60}")
print(f"数据文件完整性: {'全部通过 ✓' if all_pass else '存在不一致 ✗'}")
print(f"{'=' * 60}")