"""验证正式数据文件哈希未变"""
import json, hashlib, os

hashes = json.load(open('scripts/_u2u3_baseline_hashes.json', 'r', encoding='utf-8'))
changed = []
same = []
missing = []

for f, expected in hashes.items():
    if not os.path.exists(f):
        missing.append(f)
        continue
    actual = hashlib.sha256(open(f, 'rb').read()).hexdigest()
    if actual == expected:
        same.append(f)
    else:
        changed.append(f)

print(f'Same: {len(same)}, Changed: {len(changed)}, Missing: {len(missing)}')
for f in changed:
    print(f'  CHANGED: {f}')
for f in missing:
    print(f'  MISSING: {f}')

if not changed and not missing:
    print('\n✓ All formal data files unchanged - protection boundary OK')
elif not changed:
    print(f'\n⚠ {len(missing)} files missing (may have been moved)')
else:
    print(f'\n✗ {len(changed)} files changed - protection boundary VIOLATED')