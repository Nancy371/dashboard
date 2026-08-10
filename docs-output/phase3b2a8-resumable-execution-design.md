# B2A.8 可恢复执行设计

生成时间：2026-06-24 09:28:40

## 阶段命令

脚本已支持以下阶段入口：

```text
python scripts/phase3b2a8_rebuild_candidate.py --stage precheck
python scripts/phase3b2a8_rebuild_candidate.py --stage merge-products
python scripts/phase3b2a8_rebuild_candidate.py --stage weekly-data
python scripts/phase3b2a8_rebuild_candidate.py --stage scope-expand
python scripts/phase3b2a8_rebuild_candidate.py --stage monthly-sales
python scripts/phase3b2a8_rebuild_candidate.py --stage candidate-data
python scripts/phase3b2a8_rebuild_candidate.py --stage reports
python scripts/phase3b2a8_rebuild_candidate.py --stage tests
```

支持参数：

```text
--resume
--dry-run
--candidate-id
--log-level
```

## 工作目录

阶段输出先写入：

```text
data-staging/phase3b2a8_work/
```

只有所有阶段和测试通过后，后续才允许原子移动到正式候选目录并登记候选索引。

## 日志

日志文件：

```text
logs/phase3b2a8-rebuild.log
logs/phase3b2a8-rebuild.err
```

脚本会输出阶段开始、阶段结束、耗时、当前文件、处理进度和心跳。

## 失败保护

- 阶段失败不登记候选索引；
- 阶段失败不修改旧候选版本；
- 阶段失败不修改正式版本；
- 重跑同一阶段覆盖该阶段检查点，不重复追加。
