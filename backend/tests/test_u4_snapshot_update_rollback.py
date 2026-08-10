"""U4后端核心功能测试：快照、正式更新、回滚

所有测试使用临时目录，不修改真实正式数据。
"""
import json
import shutil
import tempfile
from pathlib import Path
from unittest.mock import patch, MagicMock

import pytest


# ─── 辅助函数 ───

def _setup_temp_workspace(tmp: Path) -> dict:
    """在临时目录中创建模拟的工作区结构。"""
    # 创建目录结构
    data_output = tmp / "data-output"
    data_output.mkdir()
    formal_current = data_output / "formal-current"
    formal_current.mkdir()
    snapshots = tmp / "snapshots"
    snapshots.mkdir()
    formal_versions = data_output / "formal-versions"
    formal_versions.mkdir()
    versions = tmp / "versions"
    versions.mkdir()
    staging = tmp / "data-staging" / "formal-update"
    staging.mkdir(parents=True)
    config = tmp / "config"
    config.mkdir()
    logs = tmp / "logs"
    logs.mkdir()

    # 创建模拟的正式数据文件
    detail_csv = formal_current / "phase2_sku_region_metrics.csv"
    detail_csv.write_text("\ufeffsku_code,region_standard,procurement_type_standard\nSKU001,杭州,集采\nSKU001,上海,集采\nSKU002,北京,地采\n", encoding="utf-8-sig")

    summary_csv = formal_current / "phase2_sku_summary_metrics.csv"
    summary_csv.write_text("\ufeffsku_code,procurement_type_standard,target_region_count\nSKU001,集采,2\nSKU002,地采,1\n", encoding="utf-8-sig")

    region_csv = formal_current / "phase2_region_stock_summary.csv"
    region_csv.write_text("\ufeffregion_standard,sku_count,region_detail_count\n杭州,1,1\n上海,1,1\n北京,1,1\n", encoding="utf-8-sig")

    purchaser_csv = formal_current / "phase2_purchaser_stock_summary.csv"
    purchaser_csv.write_text("\ufeffpurchaser,sku_count,region_detail_count\n张三,2,2\n李四,1,1\n", encoding="utf-8-sig")

    metrics_json = formal_current / "phase2_metrics.json"
    metrics_json.write_text(json.dumps({"sku_count": 2, "sku_region_count": 3}, ensure_ascii=False), encoding="utf-8")

    manifest_json = formal_current / "manifest.json"
    manifest_json.write_text(json.dumps({"created_at": "2026-06-30T00:00:00", "update_history": []}, ensure_ascii=False), encoding="utf-8")

    # 创建formal-version.json
    fv = versions / "formal-version.json"
    fv.write_text(json.dumps({
        "formal_version_id": "test_version",
        "promoted_at": "2026-06-30T00:00:00",
        "source_candidate_id": "candidate_test",
    }, ensure_ascii=False), encoding="utf-8")

    # 创建模拟的批次目录（含预览结果）
    batch_id = "batch_test_001"
    batch_dir = staging / batch_id
    batch_dir.mkdir()

    # metadata
    meta = {
        "batch_id": batch_id,
        "created_at": "2026-06-30T00:00:00",
        "status": "previewed",
        "scan_status": "completed",
        "validation_status": "completed",
        "preview_status": "completed",
        "overall_status": "pass",
    }
    (batch_dir / "metadata.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")

    # scan_result
    (batch_dir / "scan_result.json").write_text(json.dumps({
        "files": [],
        "file_count": 0,
    }, ensure_ascii=False), encoding="utf-8")

    # validation_report
    (batch_dir / "validation_report.json").write_text(json.dumps({
        "overall_status": "pass",
        "blocking_count": 0,
        "warning_count": 0,
    }, ensure_ascii=False), encoding="utf-8")

    # preview_result
    (batch_dir / "preview_result.json").write_text(json.dumps({
        "status": "completed",
        "preview_metrics": {"sku_count": 3, "sku_region_count": 5},
        "formal_metrics": {"sku_count": 2, "sku_region_count": 3},
    }, ensure_ascii=False), encoding="utf-8")

    # preview_detail.csv
    (batch_dir / "preview_detail.csv").write_text(
        "\ufeffsku_code_norm,region_standard,procurement_type_standard,purchaser,brand,"
        "effective_calculation_store_90d_count,sell_through_store_90d_with_yipan_count,"
        "store_sell_through_rate_90d_with_yipan\n"
        "SKU001,杭州,集采,张三,品牌A,1,1,1\n"
        "SKU001,上海,集采,张三,品牌A,1,1,1\n"
        "SKU002,北京,地采,李四,品牌B,1,0,0\n"
        "SKU003,广州,集采,王五,品牌C,1,1,1\n"
        "SKU003,深圳,集采,王五,品牌C,1,1,1\n",
        encoding="utf-8-sig"
    )

    # scope_rules.json
    (config / "scope_rules.json").write_text(json.dumps({
        "regions": ["杭州", "成都", "湖北", "重庆", "广州", "深圳", "北京", "上海", "天津", "南京", "长丰"],
        "region_aliases": {"广深": ["广州", "深圳"]},
        "national_scope_keywords": ["全国"],
    }, ensure_ascii=False), encoding="utf-8")

    return {
        "root": tmp,
        "data_output": data_output,
        "formal_current": formal_current,
        "snapshots": snapshots,
        "formal_versions": formal_versions,
        "versions": versions,
        "staging": staging,
        "batch_id": batch_id,
        "batch_dir": batch_dir,
    }


# ─── 测试1: Python语法检查 ───

def test_import_update_service():
    """测试1: Python语法检查通过 - update_service可正常导入。"""
    from backend.app.services import update_service
    assert hasattr(update_service, "create_snapshot")
    assert hasattr(update_service, "list_snapshots")
    assert hasattr(update_service, "get_snapshot")
    assert hasattr(update_service, "apply_formal_update")
    assert hasattr(update_service, "rollback_snapshot")
    assert hasattr(update_service, "start_formal_update")
    assert hasattr(update_service, "start_rollback")


def test_unvalidated_batch_reports_not_run_instead_of_empty_object():
    """未校验批次必须可区分于校验失败，避免前端把空对象显示成红叉。"""
    from backend.app.services import update_service

    with tempfile.TemporaryDirectory() as tmp_str:
        staging = Path(tmp_str) / "formal-update"
        batch = staging / "batch_unvalidated"
        batch.mkdir(parents=True)
        with patch.object(update_service, "STAGING_BASE", staging):
            result = update_service.get_validation_report("batch_unvalidated")
        assert result == {
            "batch_id": "batch_unvalidated",
            "status": "not_run",
            "message": "该批次尚未执行数据校验",
        }


def test_diff_detail_exposes_validation_errors_without_preview():
    """校验失败时差异接口仍返回文件、缺失字段和阻断错误。"""
    from backend.app.services import update_service

    with tempfile.TemporaryDirectory() as tmp_str:
        staging = Path(tmp_str) / "formal-update"
        batch = staging / "batch_failed"
        batch.mkdir(parents=True)
        (batch / "validation_report.json").write_text(json.dumps({
            "overall_status": "blocking",
            "issues": [{"level": "blocking", "item": "必需字段缺失", "message": "缺少sku_id"}],
            "file_results": [{
                "name": "周五数据.csv",
                "status": "blocking",
                "missing_required_fields": ["sku_code"],
                "issues": [{"level": "blocking", "item": "必需字段缺失", "message": "缺少sku_id"}],
            }],
        }, ensure_ascii=False), encoding="utf-8")
        with patch.object(update_service, "STAGING_BASE", staging):
            result = update_service.get_diff_detail("batch_failed")
        assert result["comparison_available"] is False
        assert result["message"] == "校验失败，暂不能生成指标差异"
        assert result["validation_errors"][0]["item"] == "必需字段缺失"
        assert result["file_errors"][0]["file"] == "周五数据.csv"
        assert result["file_errors"][0]["missing_required_fields"] == ["sku_code"]


@pytest.mark.parametrize(("blocking", "warning", "expected_status", "allows_preview"), [
    (0, 0, "validated", True),
    (0, 3, "validated_with_warnings", True),
    (1, 0, "validation_failed", False),
])
def test_validation_state_and_preview_gate(blocking, warning, expected_status, allows_preview):
    """无警告与带警告均可继续，只有阻断错误禁止预览。"""
    from backend.app.services import update_service

    persisted, validation_status = update_service._validation_persisted_state(blocking, warning)
    report = {
        "blocking_count": blocking,
        "warning_count": warning,
        "overall_status": "blocking" if blocking else ("warning" if warning else "pass"),
    }
    assert persisted == expected_status
    assert validation_status == ("failed" if blocking else "completed")
    assert update_service._validation_allows_preview(report) is allows_preview


def test_task_success_is_exposed_as_completed_after_refresh():
    """持久化 success 必须在刷新查询时映射为前端终态 completed。"""
    from backend.app.services import update_service

    with tempfile.TemporaryDirectory() as tmp_str:
        staging = Path(tmp_str) / "formal-update"
        batch = staging / "batch_success"
        batch.mkdir(parents=True)
        (batch / "metadata.json").write_text(json.dumps({
            "batch_id": "batch_success",
            "status": "validated_with_warnings",
            "scan_status": "completed",
            "validation_status": "completed",
            "task_status": "success",
            "task_step": "validation_completed",
        }), encoding="utf-8")
        with patch.object(update_service, "STAGING_BASE", staging):
            result = update_service.get_task_status("batch_success")
        assert result["status"] == "completed"
        assert result["task_type"] == "validate"
        assert result["overall_status"] == "validated_with_warnings"


# ─── 测试2: 快照可在测试临时目录创建 ───

def test_snapshot_creation():
    """测试2: 快照可在测试临时目录创建。"""
    from backend.app.services import update_service

    with tempfile.TemporaryDirectory() as tmp_str:
        tmp = Path(tmp_str)
        ws = _setup_temp_workspace(tmp)

        # Patch路径常量
        with patch.object(update_service, "ROOT", ws["root"]), \
             patch.object(update_service, "FORMAL_CURRENT_DIR", ws["formal_current"]), \
             patch.object(update_service, "SNAPSHOTS_DIR", ws["snapshots"]), \
             patch.object(update_service, "STAGING_BASE", ws["staging"]), \
             patch.object(update_service, "LOGS", ws["root"] / "logs"), \
             patch.object(update_service, "UPDATE_LOG", ws["root"] / "logs" / "update-center.log"), \
             patch.object(update_service, "UPDATE_ERR", ws["root"] / "logs" / "update-center.err"), \
             patch.object(update_service, "_TASKS", {}), \
             patch.object(update_service, "_TASK_LOCK", __import__("threading").Lock()):

            # 确保formal-current存在
            update_service._ensure_formal_current()

            # 创建快照
            result = update_service.create_snapshot("test_batch")

            assert "snapshot_id" in result
            assert result["snapshot_id"].startswith("update_")
            assert result["file_count"] > 0
            assert "file_hashes" in result

            # 验证快照目录存在
            snapshot_dir = ws["snapshots"] / result["snapshot_id"]
            assert snapshot_dir.exists()

            # 验证快照包含必要文件
            assert (snapshot_dir / "snapshot_meta.json").exists()
            assert (snapshot_dir / "formal-version.json").exists()


# ─── 测试3: 快照文件哈希可验证 ───

def test_snapshot_hash_verification():
    """测试3: 快照文件哈希可验证。"""
    from backend.app.services import update_service

    with tempfile.TemporaryDirectory() as tmp_str:
        tmp = Path(tmp_str)
        ws = _setup_temp_workspace(tmp)

        with patch.object(update_service, "ROOT", ws["root"]), \
             patch.object(update_service, "FORMAL_CURRENT_DIR", ws["formal_current"]), \
             patch.object(update_service, "SNAPSHOTS_DIR", ws["snapshots"]), \
             patch.object(update_service, "STAGING_BASE", ws["staging"]), \
             patch.object(update_service, "LOGS", ws["root"] / "logs"), \
             patch.object(update_service, "UPDATE_LOG", ws["root"] / "logs" / "update-center.log"), \
             patch.object(update_service, "UPDATE_ERR", ws["root"] / "logs" / "update-center.err"), \
             patch.object(update_service, "_TASKS", {}), \
             patch.object(update_service, "_TASK_LOCK", __import__("threading").Lock()):

            update_service._ensure_formal_current()
            result = update_service.create_snapshot("test_batch")

            # 验证每个文件的哈希
            snapshot_dir = ws["snapshots"] / result["snapshot_id"]
            for fname, expected_hash in result["file_hashes"].items():
                fpath = snapshot_dir / fname
                assert fpath.exists(), f"快照文件缺失: {fname}"
                actual_hash = update_service._sha256(fpath)
                assert actual_hash == expected_hash, f"哈希不匹配: {fname}"


# ─── 测试4: 模拟更新失败时旧数据保持不变 ───

def test_update_failure_preserves_old_data():
    """测试4: 模拟更新失败时旧数据保持不变。"""
    from backend.app.services import update_service

    with tempfile.TemporaryDirectory() as tmp_str:
        tmp = Path(tmp_str)
        ws = _setup_temp_workspace(tmp)

        with patch.object(update_service, "ROOT", ws["root"]), \
             patch.object(update_service, "FORMAL_CURRENT_DIR", ws["formal_current"]), \
             patch.object(update_service, "SNAPSHOTS_DIR", ws["snapshots"]), \
             patch.object(update_service, "STAGING_BASE", ws["staging"]), \
             patch.object(update_service, "LOGS", ws["root"] / "logs"), \
             patch.object(update_service, "UPDATE_LOG", ws["root"] / "logs" / "update-center.log"), \
             patch.object(update_service, "UPDATE_ERR", ws["root"] / "logs" / "update-center.err"), \
             patch.object(update_service, "_TASKS", {}), \
             patch.object(update_service, "_TASK_LOCK", __import__("threading").Lock()):

            # 记录原始数据
            original_detail = (ws["formal_current"] / "phase2_sku_region_metrics.csv").read_text(encoding="utf-8-sig")
            original_hash = update_service._sha256(ws["formal_current"] / "phase2_sku_region_metrics.csv")

            # 模拟更新失败：删除preview_detail.csv使更新失败
            (ws["batch_dir"] / "preview_detail.csv").unlink()

            result = update_service.apply_formal_update(ws["batch_id"])

            # 更新应该失败
            assert result["success"] is False

            # 旧数据应保持不变
            current_detail = (ws["formal_current"] / "phase2_sku_region_metrics.csv").read_text(encoding="utf-8-sig")
            current_hash = update_service._sha256(ws["formal_current"] / "phase2_sku_region_metrics.csv")
            assert current_hash == original_hash, "更新失败后旧数据应保持不变"


# ─── 测试5: 模拟原子目录切换通过 ───

def test_atomic_directory_switch():
    """测试5: 模拟原子目录切换通过。"""
    from backend.app.services import update_service

    with tempfile.TemporaryDirectory() as tmp_str:
        tmp = Path(tmp_str)
        ws = _setup_temp_workspace(tmp)

        with patch.object(update_service, "ROOT", ws["root"]), \
             patch.object(update_service, "FORMAL_CURRENT_DIR", ws["formal_current"]), \
             patch.object(update_service, "SNAPSHOTS_DIR", ws["snapshots"]), \
             patch.object(update_service, "STAGING_BASE", ws["staging"]), \
             patch.object(update_service, "LOGS", ws["root"] / "logs"), \
             patch.object(update_service, "UPDATE_LOG", ws["root"] / "logs" / "update-center.log"), \
             patch.object(update_service, "UPDATE_ERR", ws["root"] / "logs" / "update-center.err"), \
             patch.object(update_service, "_TASKS", {}), \
             patch.object(update_service, "_TASK_LOCK", __import__("threading").Lock()), \
             patch.object(update_service, "_verify_formal_data", return_value={"verified": True, "sku_count": 3, "sku_region_count": 5}):

            # 记录原始数据哈希
            original_hash = update_service._sha256(ws["formal_current"] / "phase2_sku_region_metrics.csv")

            # 执行更新
            result = update_service.apply_formal_update(ws["batch_id"])

            # 更新应该成功
            assert result["success"] is True, f"更新失败: {result.get('errors', [])}"

            # formal-current应该包含新数据
            active_dir = update_service._resolve_active_formal_dir()
            assert active_dir.parent == ws["formal_versions"]
            new_detail = active_dir / "phase2_sku_region_metrics.csv"
            assert new_detail.exists()

            # 新数据应与旧数据不同（SKU003被添加）
            new_hash = update_service._sha256(new_detail)
            assert new_hash != original_hash, "更新后数据应发生变化"

            # 不应存在临时目录
            temp_dir = ws["data_output"] / f".temp_formal_update_{ws['batch_id']}"
            assert not temp_dir.exists(), "临时目录应已清理"


# ─── 测试6: 模拟回滚通过 ───

def test_rollback_restores_snapshot():
    """测试6: 模拟回滚通过 - 从快照恢复数据。"""
    from backend.app.services import update_service

    with tempfile.TemporaryDirectory() as tmp_str:
        tmp = Path(tmp_str)
        ws = _setup_temp_workspace(tmp)

        with patch.object(update_service, "ROOT", ws["root"]), \
             patch.object(update_service, "FORMAL_CURRENT_DIR", ws["formal_current"]), \
             patch.object(update_service, "SNAPSHOTS_DIR", ws["snapshots"]), \
             patch.object(update_service, "STAGING_BASE", ws["staging"]), \
             patch.object(update_service, "LOGS", ws["root"] / "logs"), \
             patch.object(update_service, "UPDATE_LOG", ws["root"] / "logs" / "update-center.log"), \
             patch.object(update_service, "UPDATE_ERR", ws["root"] / "logs" / "update-center.err"), \
             patch.object(update_service, "_TASKS", {}), \
             patch.object(update_service, "_TASK_LOCK", __import__("threading").Lock()), \
             patch.object(update_service, "_verify_formal_data", return_value={"verified": True, "sku_count": 2, "sku_region_count": 3}):

            # 1. 创建快照
            update_service._ensure_formal_current()
            snap_result = update_service.create_snapshot("pre_update")
            snapshot_id = snap_result["snapshot_id"]

            # 记录快照时的数据
            snap_hash = update_service._sha256(
                ws["snapshots"] / snapshot_id / "phase2_sku_region_metrics.csv"
            )
            snapshot_detail = (
                ws["snapshots"] / snapshot_id / "phase2_sku_region_metrics.csv"
            ).read_text(encoding="utf-8-sig")

            # 2. 修改formal-current中的数据（模拟更新后的状态）
            (ws["formal_current"] / "phase2_sku_region_metrics.csv").write_text(
                "\ufeffsku_code,region_standard,procurement_type_standard\nSKU999,杭州,集采\n",
                encoding="utf-8-sig"
            )
            modified_hash = update_service._sha256(ws["formal_current"] / "phase2_sku_region_metrics.csv")
            assert modified_hash != snap_hash, "数据应已被修改"

            # 3. 回滚到快照
            rb_result = update_service.rollback_snapshot(snapshot_id)

            # 回滚应该成功
            assert rb_result["success"] is True, f"回滚失败: {rb_result.get('errors', [])}"

            # 数据应恢复到快照时的状态
            restored_hash = update_service._sha256(
                update_service._resolve_active_formal_dir() / "phase2_sku_region_metrics.csv"
            )
            assert restored_hash == snap_hash, "回滚后数据应恢复到快照状态"
            # Simulate a fresh reader after pointer switching. This verifies
            # create snapshot → mutate test data → rollback → reload returns
            # the exact pre-change payload, without accessing formal data.
            reloaded_detail = (
                update_service._resolve_active_formal_dir() / "phase2_sku_region_metrics.csv"
            ).read_text(encoding="utf-8-sig")
            assert reloaded_detail == snapshot_detail


# ─── 测试7: 正式数据、原始Excel和formal-version.json实际未发生变化 ───

def test_formal_version_json_unchanged():
    """测试7: 正式数据和formal-version.json在测试中未发生变化。"""
    from backend.app.services import update_service

    with tempfile.TemporaryDirectory() as tmp_str:
        tmp = Path(tmp_str)
        ws = _setup_temp_workspace(tmp)

        with patch.object(update_service, "ROOT", ws["root"]), \
             patch.object(update_service, "FORMAL_CURRENT_DIR", ws["formal_current"]), \
             patch.object(update_service, "SNAPSHOTS_DIR", ws["snapshots"]), \
             patch.object(update_service, "STAGING_BASE", ws["staging"]), \
             patch.object(update_service, "LOGS", ws["root"] / "logs"), \
             patch.object(update_service, "UPDATE_LOG", ws["root"] / "logs" / "update-center.log"), \
             patch.object(update_service, "UPDATE_ERR", ws["root"] / "logs" / "update-center.err"), \
             patch.object(update_service, "_TASKS", {}), \
             patch.object(update_service, "_TASK_LOCK", __import__("threading").Lock()), \
             patch.object(update_service, "_verify_formal_data", return_value={"verified": True}):

            # 记录formal-version.json原始内容
            fv_path = ws["versions"] / "formal-version.json"
            original_fv = fv_path.read_text(encoding="utf-8")

            # 执行快照和回滚
            update_service._ensure_formal_current()
            snap = update_service.create_snapshot("test")
            rb = update_service.rollback_snapshot(snap["snapshot_id"])

            # formal-version.json应未变化
            current_fv = fv_path.read_text(encoding="utf-8")
            assert current_fv == original_fv, "formal-version.json不应被修改"


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
