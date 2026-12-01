# -*- coding: utf-8 -*-
"""
Pytest Unit & Integration Tests for Smart Forestry System Persistence, Security & SQL Routines.
Runs inside isolated `smart_forestry_pytest` DB (live `smart_forestry` untouched).
"""
import sys
from datetime import datetime, timedelta
from decimal import Decimal
from pathlib import Path
import pytest
from sqlalchemy import text
from sqlalchemy.exc import IntegrityError, OperationalError

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from app.models import (
    SysUser, SysAuditLog, Sensor, EnvMonitorData, AlertRecord, AlertNotification,
    ForestryResource, ResourceChangeLog, DeviceArchive, DeviceMaintenance, DeviceStatusData
)
from app.dao import ForestryDAO, AuthorizedForestryService
from app.security import SecurityService, AuthError, PermissionDeniedError


def _mysql_errno(exc) -> int | None:
    orig = getattr(exc, "orig", None)
    args = getattr(orig, "args", ())
    return args[0] if args else None


# ---- TC01: 基础查询（正常场景）----
def test_01_list_regions_normal(db):
    regions = ForestryDAO.list_regions(db)
    assert len(regions) == 10
    assert any(r.region_id == "REG-F01" and r.region_type == "FOREST" for r in regions)
    assert any(r.region_id == "REG-G01" and r.region_type == "GRASSLAND" for r in regions)


# ---- TC02: 跨表事务——监测入库量化精度校验 + 梯度预警 + TRG2通知 + 1062精确幂等去重 ----
def test_02_ingest_and_idempotent_alert_trigger(db):
    t1 = datetime(2026, 11, 26, 15, 10, 0)
    t2 = datetime(2026, 11, 26, 15, 11, 0)
    t3 = datetime(2026, 11, 26, 16, 10, 0)
    try:
        # 43.20℃ 命中 RULE-F01(>=35), RULE-F02(>=38), RULE-F03(>=42) 共 3 条梯度规则；小写 "valid" 自动归一化
        r1 = ForestryDAO.ingest_env_and_evaluate_alert(
            db, "SEN-001", t1, "TEMP", Decimal("43.20"), data_status="valid"
        )
        assert r1["data_id"] > 0
        assert r1["alerts_created"] == 3

        new_alerts = db.query(AlertRecord).filter(
            AlertRecord.region_id == "REG-F01",
            AlertRecord.dedup_window == "2026-11-26 15",
        ).all()
        assert len(new_alerts) == 3
        notifies = db.query(AlertNotification).filter(
            AlertNotification.alert_id.in_([a.alert_id for a in new_alerts])
        ).all()
        assert len(notifies) == 3

        # 同小时窗再次上报高温 -> SAVEPOINT 精确跳过 1062，不重复触发
        r2 = ForestryDAO.ingest_env_and_evaluate_alert(
            db, "SEN-001", t2, "TEMP", Decimal("43.50"), data_status="VALID"
        )
        assert r2["alerts_created"] == 0

        # 精度一致边界：37.996 四舍五入为 38.00 持久化，同步命中 RULE-F01(>=35) 与 RULE-F02(>=38)
        r3 = ForestryDAO.ingest_env_and_evaluate_alert(
            db, "SEN-001", t3, "TEMP", Decimal("37.996"), data_status="VALID"
        )
        assert r3["alerts_created"] == 2
        stored = db.query(EnvMonitorData).filter(EnvMonitorData.data_id == r3["data_id"]).first()
        assert stored.metric_value == Decimal("38.00")
    finally:
        db.execute(text("DELETE FROM alert_record WHERE region_id = 'REG-F01' AND dedup_window IN ('2026-11-26 15', '2026-11-26 16')"))
        db.execute(text("DELETE FROM env_monitor_data WHERE sensor_id = 'SEN-001' AND collect_at IN (:t1, :t2, :t3)"), {"t1": t1, "t2": t2, "t3": t3})
        db.commit()


# ---- TC03: 监测入库严格校验——精确断言 errno=3819/ck_env_metric_range、NULL绕过拦截、错型与停用传感器拦截 ----
def test_03_monitoring_validation_and_dirty_rollback(db):
    bad_t1 = datetime(2026, 11, 26, 16, 0, 0)
    bad_t2 = datetime(2026, 11, 26, 16, 5, 0)

    # 1) 湿度 150% 超量程 -> 精确断言 errno=3819 且命中 ck_env_metric_range
    with pytest.raises(OperationalError) as exc1:
        ForestryDAO.ingest_env_and_evaluate_alert(
            db, "SEN-002", bad_t1, "HUMIDITY", Decimal("150.00"), data_status="VALID"
        )
    assert _mysql_errno(exc1.value) == 3819
    assert "ck_env_metric_range" in str(exc1.value)
    assert db.query(EnvMonitorData).filter(EnvMonitorData.sensor_id == "SEN-002", EnvMonitorData.collect_at == bad_t1).first() is None

    # 2) HUMIDITY + NULL -> 防止 SQL 三值逻辑 UNKNOWN 绕过 CHECK
    with pytest.raises(OperationalError) as exc2:
        ForestryDAO.ingest_env_and_evaluate_alert(
            db, "SEN-002", bad_t2, "HUMIDITY", None, image_path=None, data_status="VALID"
        )
    assert _mysql_errno(exc2.value) == 3819
    assert "ck_env_metric_range" in str(exc2.value)

    # 3) 错型数据（SEN-001 注册为 TEMP，却传入 HUMIDITY）必须被应用层拒绝，不产生错误预警
    with pytest.raises(ValueError, match="监测类型不匹配"):
        ForestryDAO.ingest_env_and_evaluate_alert(
            db, "SEN-001", bad_t2, "HUMIDITY", Decimal("10.00"), data_status="VALID"
        )

    # 4) 停用传感器（is_enabled=0）必须拒绝采集入库
    try:
        db.execute(text("UPDATE sensor SET is_enabled = 0 WHERE sensor_id = 'SEN-008'"))
        db.commit()
        with pytest.raises(ValueError, match="已停用"):
            ForestryDAO.ingest_env_and_evaluate_alert(
                db, "SEN-008", bad_t2, "TEMP", Decimal("25.00"), data_status="VALID"
            )
    finally:
        db.execute(text("UPDATE sensor SET is_enabled = 1 WHERE sensor_id = 'SEN-008'"))
        db.commit()


# ---- TC04: 跨表事务——林草资源行锁更新 + 方向校验 + 下游FK失败整批回滚 + TRG3删痕拦截 ----
def test_04_resource_update_rollback_and_trg3(db):
    before = db.query(ForestryResource).filter(ForestryResource.resource_id == "RES-T002").first()
    orig_val = Decimal(str(before.quantity_or_area))
    orig_stage = before.growth_stage

    # 1) 超额扣减 -> 拒绝且不产生日志
    log_cnt_before = db.query(ResourceChangeLog).filter(ResourceChangeLog.resource_id == "RES-T002").count()
    with pytest.raises(ValueError, match="不能小于0"):
        ForestryDAO.update_resource_with_audit(
            db, "RES-T002", Decimal("-999999.00"), "GROWING", "REDUCE", "超额扣减测试", 5
        )
    assert db.query(ResourceChangeLog).filter(ResourceChangeLog.resource_id == "RES-T002").count() == log_cnt_before

    # 2) change_type 与 delta 方向矛盾（ADD 给负数）-> 拒绝
    with pytest.raises(ValueError, match="ADD 类型变动增量必须大于 0"):
        ForestryDAO.update_resource_with_audit(
            db, "RES-T002", Decimal("-10.00"), orig_stage, "ADD", "方向错误测试", 5
        )

    # 3) 主表更新后下游日志写入触发 FK 失败（operator_user_id=999999）-> 整批回滚，主表数值不变！
    with pytest.raises(IntegrityError) as exc_fk:
        ForestryDAO.update_resource_with_audit(
            db, "RES-T002", Decimal("50.00"), orig_stage, "ADD", "下游FK失败回滚验证", 999999
        )
    assert _mysql_errno(exc_fk.value) == 1452
    assert "fk_rc_user" in str(exc_fk.value)
    db.expire_all()
    assert Decimal(str(db.query(ForestryResource).filter(ForestryResource.resource_id == "RES-T002").first().quantity_or_area)) == orig_val

    # 4) 正常原子增加 100 株 + 验证 TRG3 精确拒绝 DELETE (errno=1644)
    res = ForestryDAO.update_resource_with_audit(
        db, "RES-T002", Decimal("100.00"), orig_stage, "ADD", "pytest自动化补植测试", 5
    )
    assert res["after_value"] == orig_val + Decimal("100.00")

    with pytest.raises(OperationalError) as exc_trg3:
        db.execute(text("DELETE FROM resource_change_log WHERE change_id = :cid"), {"cid": res["change_id"]})
    assert _mysql_errno(exc_trg3.value) == 1644
    assert "禁止执行删除操作" in str(exc_trg3.value)
    db.rollback()


# ---- TC05: 设备维护同步 + ck_dm_time 精确断言 + TRG4 防迟到心跳覆盖与 NORMAL 自动恢复 ----
def test_05_device_maintenance_and_trg4_monotonic(db):
    dev_before = db.query(DeviceArchive).filter(DeviceArchive.device_id == "DEV-005").first()
    orig_status = dev_before.current_status

    # 1) 维护时间早于派单时间 -> 精确断言 errno=3819 / ck_dm_time，主表状态不变
    with pytest.raises(OperationalError) as exc_chk:
        ForestryDAO.complete_device_maintenance(
            db, "DEV-005", "REPAIR",
            dispatched_at=datetime(2026, 11, 26, 14, 0, 0),
            maintained_at=datetime(2026, 11, 26, 12, 0, 0),
            maintainer_user_id=6,
            after_status="NORMAL",
            maintenance_cost=Decimal("300.00"),
            maintenance_content="时间倒置异常测试",
            maintenance_result="应被拒绝",
        )
    assert _mysql_errno(exc_chk.value) == 3819
    assert "ck_dm_time" in str(exc_chk.value)
    db.expire_all()
    assert db.query(DeviceArchive).filter(DeviceArchive.device_id == "DEV-005").first().current_status == orig_status

    # 2) 正常维修于 2026-11-26 11:30 恢复为 NORMAL，写入 status_updated_at
    ret = ForestryDAO.complete_device_maintenance(
        db, "DEV-005", "REPAIR",
        dispatched_at=datetime(2026, 11, 26, 9, 0, 0),
        maintained_at=datetime(2026, 11, 26, 11, 30, 0),
        maintainer_user_id=6,
        after_status="NORMAL",
        maintenance_cost=Decimal("380.00"),
        maintenance_content="更换主控板完成修复",
        maintenance_result="复测正常",
    )
    assert ret["after_status"] == "NORMAL"
    db.expire_all()
    dev_now = db.query(DeviceArchive).filter(DeviceArchive.device_id == "DEV-005").first()
    assert dev_now.current_status == "NORMAL"
    assert dev_now.status_updated_at == datetime(2026, 11, 26, 11, 30, 0)

    # 3) TRG4 防迟到心跳覆盖：补传早于维修时间(10:00)的 FAULT 心跳，绝不能覆盖已恢复的 NORMAL 状态！
    db.add(DeviceStatusData(
        device_id="DEV-005",
        collect_at=datetime(2026, 11, 26, 10, 0, 0),
        run_status="FAULT",
        battery_pct=None,
        signal_strength=-96,
    ))
    db.commit()
    db.expire_all()
    assert db.query(DeviceArchive).filter(DeviceArchive.device_id == "DEV-005").first().current_status == "NORMAL"

    # 4) TRG4 新心跳同步与 NORMAL 恢复：12:00 故障 -> 同步 FAULT；13:00 正常 -> 自动恢复 NORMAL
    db.add(DeviceStatusData(
        device_id="DEV-005", collect_at=datetime(2026, 11, 26, 12, 0, 0),
        run_status="FAULT", battery_pct=None, signal_strength=-99,
    ))
    db.commit()
    db.expire_all()
    assert db.query(DeviceArchive).filter(DeviceArchive.device_id == "DEV-005").first().current_status == "FAULT"

    db.add(DeviceStatusData(
        device_id="DEV-005", collect_at=datetime(2026, 11, 26, 13, 0, 0),
        run_status="NORMAL", battery_pct=None, signal_strength=-65,
    ))
    db.commit()
    db.expire_all()
    assert db.query(DeviceArchive).filter(DeviceArchive.device_id == "DEV-005").first().current_status == "NORMAL"


# ---- TC06: 安全机制——加盐哈希同密不同盐 + SQL注入免疫（错密与真密载荷均拦截）----
def test_06_salted_hash_and_sqli_defense(db):
    u1 = db.query(SysUser).filter(SysUser.username == "admin_zhu").first()
    u2 = db.query(SysUser).filter(SysUser.username == "admin_sys").first()
    assert u1.password_salt != u2.password_salt
    assert u1.password_hash != u2.password_hash
    assert "Forest@2026" not in u1.password_hash

    sec = SecurityService()
    for pwd in ("wrong_pass", "Forest@2026"):
        with pytest.raises(AuthError):
            sec.login(db, "admin_zhu' OR '1'='1", pwd)


# ---- TC07: 安全机制——5次锁定 + 锁期审计 + 锁过期清零 + 30min精确超时 + 实时停用撤销 + 审计不提交业务事务 ----
def test_07_lockout_expiry_reset_timeout_and_independent_audit(db, test_session_factory):
    sec = SecurityService()
    t0 = datetime(2026, 11, 26, 10, 0, 0)
    try:
        # 1) 连续 5 次输错触发锁定
        for _ in range(4):
            with pytest.raises(AuthError, match="用户名或密码错误"):
                sec.login(db, "pub_wu", "bad_pwd", now=t0)
        with pytest.raises(AuthError, match="锁定 15 分钟"):
            sec.login(db, "pub_wu", "bad_pwd", now=t0)

        # 2) 锁定期内尝试登录被拒绝、写入 LOCKED 审计，且绝不误提交调用方未决业务改写！
        locked_before = db.query(SysAuditLog).filter(
            SysAuditLog.action_type == "LOCKED", SysAuditLog.target_pk == "10"
        ).count()
        pending_res_lock = db.query(ForestryResource).filter(ForestryResource.resource_id == "RES-T001").first()
        orig_sp_lock = pending_res_lock.species_name
        pending_res_lock.species_name = "UNCOMMITTED_DURING_LOCKED_LOGIN"
        db.flush()
        with pytest.raises(AuthError, match="账号已锁定"):
            sec.login(db, "pub_wu", "Public@2026", now=t0 + timedelta(minutes=5))
        db.rollback()
        with test_session_factory() as verify_lock_db:
            assert verify_lock_db.query(ForestryResource).filter(
                ForestryResource.resource_id == "RES-T001"
            ).first().species_name == orig_sp_lock
            locked_after = verify_lock_db.query(SysAuditLog).filter(
                SysAuditLog.action_type == "LOCKED", SysAuditLog.target_pk == "10"
            ).count()
            assert locked_after == locked_before + 1

        # 3) 15 分钟锁过期后首次输错密码 -> failed_login_count 先清零再记为 1（绝不一次重锁！）
        with pytest.raises(AuthError, match="用户名或密码错误"):
            sec.login(db, "pub_wu", "bad_pwd_after_expire", now=t0 + timedelta(minutes=15))
        db.expire_all()
        u_wu = db.query(SysUser).filter(SysUser.username == "pub_wu").first()
        assert u_wu.failed_login_count == 1
        assert u_wu.locked_until_at is None

        # 4) 随后输入正确密码登录成功
        pub_sess = sec.login(db, "pub_wu", "Public@2026", now=t0 + timedelta(minutes=16))
        assert pub_sess.role_code == "PUBLIC"

        # 5) 独立审计事务验证：调用方 session 上有未提交修改时，authorize 拒绝写 ACCESS_DENIED 绝不误提交调用方事务！
        pending_region = db.query(ForestryResource).filter(ForestryResource.resource_id == "RES-T001").first()
        orig_species = pending_region.species_name
        pending_region.species_name = "UNCOMMITTED_DIRTY_NAME"
        db.flush()
        with pytest.raises(PermissionDeniedError):
            sec.authorize(db, pub_sess.token, "device_archive", "D", now=t0 + timedelta(minutes=20))
        db.rollback()
        with test_session_factory() as verify_db:
            assert verify_db.query(ForestryResource).filter(
                ForestryResource.resource_id == "RES-T001"
            ).first().species_name == orig_species
            denied_cnt = verify_db.query(SysAuditLog).filter(
                SysAuditLog.user_id == pub_sess.user_id,
                SysAuditLog.action_type == "ACCESS_DENIED",
                SysAuditLog.target_table == "device_archive",
            ).count()
            assert denied_cnt >= 1

        # 6) 越权请求不得续期：上次成功活跃为 t0+16min，在 t0+46min（恰好满30分钟）应精确判定超时
        with pytest.raises(AuthError, match="30 分钟"):
            sec.validate_session(pub_sess.token, now=t0 + timedelta(minutes=46))

        # 7) 实时账号停用生效：重新登录后若后台停用账号，旧会话在 authorize 时立即失效
        pub_sess2 = sec.login(db, "pub_wu", "Public@2026", now=t0 + timedelta(minutes=50))
        db.execute(text("UPDATE sys_user SET is_active = 0 WHERE username = 'pub_wu'"))
        db.commit()
        with pytest.raises(AuthError, match="已停用"):
            sec.authorize(db, pub_sess2.token, "v_stat_public_overview", "R", now=t0 + timedelta(minutes=51))
    finally:
        db.execute(text("UPDATE sys_user SET is_active = 1, failed_login_count = 0, locked_until_at = NULL WHERE username = 'pub_wu'"))
        db.commit()


# ---- TC08: AuthorizedForestryService 真实数据路径 RBAC 与水平/垂直行级隔离 ----
def test_08_authorized_service_rbac_and_row_scope(db):
    sec = SecurityService()
    svc = AuthorizedForestryService(sec)
    now = datetime(2026, 11, 27, 9, 0, 0)

    # 护林员 ranger_chen (user_id=5) 管辖 REG-F01 / REG-F02 / REG-G04；不管理 REG-F03 (user_id=6)
    ranger_sess = sec.login(db, "ranger_chen", "Ranger@2026", now=now)
    pub_zhou_sess = sec.login(db, "pub_zhou", "Public@2026", now=now)
    pub_wu_sess = sec.login(db, "pub_wu", "Public@2026", now=now)
    sup_sess = sec.login(db, "sup_zheng", "Super@2026", now=now)

    # 1) 护林员查待处理预警 -> 自动仅返回本人辖区
    my_alerts = svc.list_open_alerts(db, ranger_sess.token, now=now)
    assert all(a.region_id in {"REG-F01", "REG-F02", "REG-G04"} for a in my_alerts)
    # 护林员显式查他人辖区 REG-F03 -> 水平越权拦截
    with pytest.raises(PermissionDeniedError, match="非辖区"):
        svc.list_open_alerts(db, ranger_sess.token, region_id="REG-F03", now=now)

    # 2) 护林员更新本人辖区资源 RES-T001(REG-F01) 成功，且操作人自动取会话 ID=5；更新他人辖区 RES-T004(REG-F03) 被拦截
    upd = svc.update_resource_with_audit(
        db, ranger_sess.token, "RES-T001", Decimal("10.00"), "MATURE", "ADD", "辖区补植验收", now=now
    )
    log_row = db.query(ResourceChangeLog).filter(ResourceChangeLog.change_id == upd["change_id"]).first()
    assert log_row.operator_user_id == ranger_sess.user_id

    with pytest.raises(PermissionDeniedError, match="非辖区"):
        svc.update_resource_with_audit(
            db, ranger_sess.token, "RES-T004", Decimal("10.00"), "MATURE", "ADD", "跨区越权修改测试", now=now
        )

    # 3) 护林员维护他人辖区设备 DEV-004(REG-F03) 被拦截，且跨辖区拒绝绝不续期会话 TTL！
    with pytest.raises(PermissionDeniedError, match="非辖区"):
        svc.complete_device_maintenance(
            db, ranger_sess.token, "DEV-004", "INSPECT",
            dispatched_at=now + timedelta(minutes=20), maintained_at=now + timedelta(hours=1),
            after_status="NORMAL", maintenance_cost=Decimal("50.00"),
            maintenance_content="跨区测试", maintenance_result="应拦截", now=now + timedelta(minutes=20),
        )
    # 若上面跨区拒绝未续期，则上次成功活跃仍为 now，满 30 分钟后必须超时！
    with pytest.raises(AuthError, match="30 分钟"):
        sec.validate_session(ranger_sess.token, now=now + timedelta(minutes=30))

    # 4) 公众用户：允许看公开概览、提交本人反馈；查反馈时严格只能看到本人记录，且不能读取内部预警
    overview = svc.list_public_overview(db, pub_zhou_sess.token, now=now)
    assert len(overview) == 10
    fb_ret = svc.submit_public_feedback(db, pub_zhou_sess.token, "REG-F01", "OTHER", "步道指示牌字迹清晰建议保持", now=now)
    assert fb_ret["reporter_user_id"] == pub_zhou_sess.user_id

    zhou_fbs = svc.list_public_feedback(db, pub_zhou_sess.token, now=now)
    wu_fbs = svc.list_public_feedback(db, pub_wu_sess.token, now=now)
    assert len(zhou_fbs) > 0 and all(f.reporter_user_id == pub_zhou_sess.user_id for f in zhou_fbs)
    assert len(wu_fbs) > 0 and all(f.reporter_user_id == pub_wu_sess.user_id for f in wu_fbs)

    with pytest.raises(PermissionDeniedError):
        svc.list_open_alerts(db, pub_zhou_sess.token, now=now)
    with pytest.raises(PermissionDeniedError):
        svc.ingest_env_and_evaluate_alert(db, pub_zhou_sess.token, "SEN-001", now, "TEMP", Decimal("22.00"), now=now)

    # 5) 监管人员：可读全域未结案预警，但禁止修改林草资源
    all_open = svc.list_open_alerts(db, sup_sess.token, now=now)
    assert any(a.region_id == "REG-F04" for a in all_open)
    with pytest.raises(PermissionDeniedError):
        svc.update_resource_with_audit(
            db, sup_sess.token, "RES-T001", Decimal("5.00"), "MATURE", "ADD", "监管越权写测试", now=now
        )


# ---- TC09: 5个存储过程真实 CALL 联调 + 15个业务视图核验 ----
def test_09_all_5_stored_procedures_and_15_views(db):
    # 1) SP1：正常入库 + 重复1062幂等跳过 + 非法量程(3819)与错型(45000)绝不静默吞掉
    db.execute(text("CALL sp_ingest_env_data('SEN-001', '2026-11-27 10:00:00', 'TEMP', 36.50, NULL, 'VALID')"))
    db.execute(text("CALL sp_ingest_env_data('SEN-001', '2026-11-27 10:00:00', 'TEMP', 36.50, NULL, 'VALID')"))  # 1062 skip
    cnt = db.execute(text("SELECT COUNT(*) FROM env_monitor_data WHERE sensor_id='SEN-001' AND collect_at='2026-11-27 10:00:00'")).scalar()
    assert cnt == 1
    triggered = db.execute(text(
        "SELECT COUNT(*) FROM alert_record WHERE rule_id='RULE-F01' AND triggered_at='2026-11-27 10:00:00'"
    )).scalar_one()
    assert triggered == 1

    with pytest.raises(OperationalError) as exc_sp1_chk:
        db.execute(text("CALL sp_ingest_env_data('SEN-002', '2026-11-27 10:05:00', 'HUMIDITY', 180.00, NULL, 'VALID')"))
    assert _mysql_errno(exc_sp1_chk.value) == 3819
    db.rollback()

    with pytest.raises(OperationalError) as exc_sp1_type:
        db.execute(text("CALL sp_ingest_env_data('SEN-001', '2026-11-27 10:05:00', 'HUMIDITY', 50.00, NULL, 'VALID')"))
    assert _mysql_errno(exc_sp1_type.value) == 1644
    db.rollback()

    # 2) SP2：拒绝负湿度与 NULL 类型；合法值先触发 RULE-F01(>=35) 生成1条，再同小时升温到42.5℃ -> 跳过1062并新增2条！
    with pytest.raises(OperationalError) as exc_sp2_neg:
        db.execute(text("CALL sp_evaluate_and_trigger_alert('SEN-002', 'HUMIDITY', -10.00, '2026-11-27 10:00:00', @c_bad)"))
    assert _mysql_errno(exc_sp2_neg.value) == 1644
    db.rollback()

    with pytest.raises(OperationalError) as exc_sp2_null:
        db.execute(text("CALL sp_evaluate_and_trigger_alert('SEN-002', NULL, 10.00, '2026-11-27 10:00:00', @c_bad2)"))
    assert _mysql_errno(exc_sp2_null.value) == 1644
    db.rollback()

    db.execute(text("CALL sp_evaluate_and_trigger_alert('SEN-001', 'TEMP', 36.50, '2026-11-27 10:00:00', @c1)"))
    c1 = db.execute(text("SELECT @c1")).scalar()
    assert c1 == 0
    db.execute(text("CALL sp_evaluate_and_trigger_alert('SEN-001', 'TEMP', 42.50, '2026-11-27 10:15:00', @c2)"))
    c2 = db.execute(text("SELECT @c2")).scalar()
    assert c2 == 2

    # 3) SP3：基于增量原子更新资源
    before_t3 = db.execute(text("SELECT quantity_or_area FROM forestry_resource WHERE resource_id='RES-T003'")).scalar()
    db.execute(text("CALL sp_update_resource_with_log('RES-T003', 20.00, 'MATURE', 'ADD', 'SP3增量补植测试', 5)"))
    after_t3 = db.execute(text("SELECT quantity_or_area FROM forestry_resource WHERE resource_id='RES-T003'")).scalar()
    assert after_t3 == before_t3 + Decimal("20.00")

    # 4) SP4：登记维护并同步状态与 status_updated_at
    db.execute(text(
        "CALL sp_record_device_maintenance('DEV-010', 'REPAIR', '2026-11-27 08:00:00', '2026-11-27 10:00:00', "
        "8, 'NORMAL', 260.00, 'SP4无线模块修复', '上线正常')"
    ))
    st10 = db.execute(text("SELECT current_status FROM device_archive WHERE device_id='DEV-010'")).scalar()
    assert st10 == "NORMAL"

    # 5) SP5：已审核模板幂等生成；未审核模板 TPL-010 必须报错 1644（绝不被忽略！）
    db.execute(text("CALL sp_generate_periodic_report('TPL-001', '2026-11-27', 3, '/reports/2026/11/sp5.pdf', 'SP5测试')"))
    db.execute(text("CALL sp_generate_periodic_report('TPL-001', '2026-11-27', 3, '/reports/2026/11/sp5.pdf', 'SP5重复测试')"))
    with pytest.raises(OperationalError) as exc_sp5:
        db.execute(text("CALL sp_generate_periodic_report('TPL-010', '2026-11-27', 3, '/reports/bad.pdf', '未审核拦截')"))
    assert _mysql_errno(exc_sp5.value) == 1644
    db.rollback()

    # 6) 15 个业务视图全部可读且脱敏视图手机号含 ****
    views = [
        "v_env_region_daily_avg", "v_env_abnormal_data", "v_env_sensor_summary",
        "v_alert_handle_sla", "v_alert_pending_dispatch", "v_alert_notify_tracking",
        "v_res_region_summary", "v_res_growth_distribution", "v_res_change_audit",
        "v_dev_health_monitor", "v_dev_maintenance_cost", "v_dev_warranty_alert",
        "v_stat_public_overview", "v_stat_report_catalog", "v_stat_region_kpi",
    ]
    for v in views:
        cnt_v = db.execute(text(f"SELECT COUNT(*) FROM `{v}`")).scalar()
        assert cnt_v > 0, f"View {v} unexpectedly returned 0 rows"
    assert "****" in db.execute(text("SELECT masked_phone FROM v_env_sensor_summary LIMIT 1")).scalar()
    assert "****" in db.execute(text("SELECT masked_phone FROM v_alert_notify_tracking LIMIT 1")).scalar()
