# -*- coding: utf-8 -*-
"""
DAO & Authorized Transactional Business Service Layer for Smart Forestry System:
- ForestryDAO: low-level CRUD + 3 cross-table transactional business methods with explicit rollback,
  quantized validation, savepoint-scoped 1062 idempotency, and SELECT ... FOR UPDATE + populate_existing()
- AuthorizedForestryService: unified RBAC + row-level scope (RANGER region isolation / PUBLIC self-feedback
  isolation / session-derived operator IDs) wrapping real data operations
"""
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from sqlalchemy import text
from sqlalchemy.orm import Session
from sqlalchemy.exc import IntegrityError
from app.models import (
    ForestRegion, Sensor, EnvMonitorData, AlertRule, AlertRecord,
    ForestryResource, ResourceChangeLog, DeviceArchive, DeviceMaintenance,
    PublicFeedback
)
from app.security import SecurityService, PermissionDeniedError


def _is_mysql_dup_key(exc: IntegrityError) -> bool:
    orig = getattr(exc, "orig", None)
    args = getattr(orig, "args", ())
    return bool(args and args[0] == 1062)


def _quantize_2dp(value: Decimal | None) -> Decimal | None:
    if value is None:
        return None
    return Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


class ForestryDAO:
    """Core CRUD + 3 Transactional Cross-Table Business Services."""

    # ---------- Basic CRUD ----------
    @staticmethod
    def list_regions(db: Session) -> list[ForestRegion]:
        return db.query(ForestRegion).order_by(ForestRegion.region_id).all()

    @staticmethod
    def get_sensor(db: Session, sensor_id: str) -> Sensor | None:
        return db.query(Sensor).filter(Sensor.sensor_id == sensor_id).first()

    @staticmethod
    def list_open_alerts(
        db: Session,
        region_id: str | None = None,
        region_ids: list[str] | None = None,
    ) -> list[AlertRecord]:
        q = db.query(AlertRecord).filter(AlertRecord.handle_status.in_(["PENDING", "PROCESSING"]))
        if region_id is not None:
            q = q.filter(AlertRecord.region_id == region_id)
        if region_ids is not None:
            if not region_ids:
                return []
            q = q.filter(AlertRecord.region_id.in_(region_ids))
        return q.order_by(AlertRecord.triggered_at.desc(), AlertRecord.alert_id.desc()).all()

    @staticmethod
    def list_public_overview(db: Session) -> list[dict]:
        rows = db.execute(
            text(
                """
                SELECT region_name, region_type, area_hectares, tree_count, grass_hectares
                FROM v_stat_public_overview
                ORDER BY region_name ASC
                """
            )
        ).mappings().all()
        return [dict(r) for r in rows]

    @staticmethod
    def submit_public_feedback(
        db: Session,
        reporter_user_id: int,
        region_id: str,
        feedback_type: str,
        description: str,
    ) -> dict:
        try:
            fb = PublicFeedback(
                reporter_user_id=reporter_user_id,
                region_id=region_id,
                feedback_type=feedback_type.strip().upper(),
                description=description,
                handle_status="PENDING",
            )
            db.add(fb)
            db.flush()
            fid = fb.feedback_id
            db.commit()
            return {"feedback_id": fid, "reporter_user_id": reporter_user_id, "region_id": region_id}
        except Exception:
            db.rollback()
            raise

    @staticmethod
    def list_public_feedback(
        db: Session,
        reporter_user_id: int | None = None,
        region_ids: list[str] | None = None,
    ) -> list[PublicFeedback]:
        q = db.query(PublicFeedback)
        if reporter_user_id is not None:
            q = q.filter(PublicFeedback.reporter_user_id == reporter_user_id)
        if region_ids is not None:
            if not region_ids:
                return []
            q = q.filter(PublicFeedback.region_id.in_(region_ids))
        return q.order_by(PublicFeedback.submitted_at.desc(), PublicFeedback.feedback_id.desc()).all()

    # ---------- Cross-Table Business Method 1: 监测数据入库 + 幂等预警触发 ----------
    @staticmethod
    def ingest_env_and_evaluate_alert(
        db: Session,
        sensor_id: str,
        collect_at: datetime,
        monitor_type: str,
        metric_value: Decimal | None,
        image_path: str | None = None,
        data_status: str = "VALID",
    ) -> dict:
        """
        单事务内完成：
        1) 严格校验传感器存在、已启用(is_enabled=1)且 monitor_type 与传感器注册类型一致；
        2) 统一状态大写并将数值按入库精度(2位小数)量化后写入 env_monitor_data（违反CHECK/唯一键将整批回滚）；
        3) 若数据有效且命中启用预警规则，在 SAVEPOINT 内写入 alert_record，仅对唯一键 1062 幂等跳过，
           任何非 1062 异常均向上传播并触发整批回滚；成功插入由触发器 TRG2 自动登记 alert_notification。
        """
        try:
            mtype = monitor_type.strip().upper()
            status_norm = data_status.strip().upper()
            val_quant = _quantize_2dp(metric_value)

            sensor = (
                db.query(Sensor)
                .filter(Sensor.sensor_id == sensor_id)
                .populate_existing()
                .first()
            )
            if not sensor:
                raise ValueError(f"传感器 {sensor_id} 不存在")
            if sensor.is_enabled != 1:
                raise ValueError(f"传感器 {sensor_id} 已停用，拒绝采集入库")
            if (sensor.monitor_type or "").strip().upper() != mtype:
                raise ValueError(
                    f"监测类型不匹配：传感器 {sensor_id} 注册类型为 {sensor.monitor_type}，传入为 {mtype}"
                )

            record = EnvMonitorData(
                sensor_id=sensor_id,
                collect_at=collect_at,
                monitor_type=mtype,
                metric_value=val_quant,
                image_path=image_path,
                data_status=status_norm,
            )
            db.add(record)
            db.flush()  # 立即触发 CHECK / UNIQUE 校验，出错即抛异常回滚
            data_id = record.data_id

            alerts_created = 0
            if status_norm == "VALID" and val_quant is not None:
                dedup_window = collect_at.strftime("%Y-%m-%d %H")
                rules = (
                    db.query(AlertRule)
                    .filter(AlertRule.is_enabled == 1, AlertRule.monitor_type == mtype)
                    .order_by(AlertRule.rule_id)
                    .all()
                )
                for rl in rules:
                    th = _quantize_2dp(rl.threshold_value)
                    hit = (
                        (rl.operator == ">=" and val_quant >= th) or
                        (rl.operator == ">"  and val_quant >  th) or
                        (rl.operator == "<=" and val_quant <= th) or
                        (rl.operator == "<"  and val_quant <  th)
                    )
                    if hit:
                        # SAVEPOINT 精确仅跳过 uk_alert_dedup(1062)，绝不吞掉 FK/CHECK/触发器异常
                        try:
                            with db.begin_nested():
                                alert_obj = AlertRecord(
                                    rule_id=rl.rule_id,
                                    region_id=sensor.region_id,
                                    triggered_at=collect_at,
                                    dedup_window=dedup_window,
                                    alert_content=f"传感器[{sensor_id}]触发{rl.condition_expr}，实测值={val_quant}",
                                    handle_status="PENDING",
                                )
                                db.add(alert_obj)
                                db.flush()
                            alerts_created += 1
                        except IntegrityError as ie:
                            if not _is_mysql_dup_key(ie):
                                raise

            db.commit()
            return {"data_id": data_id, "alerts_created": alerts_created}
        except Exception:
            db.rollback()
            raise

    # ---------- Cross-Table Business Method 2: 悲观锁原子更新林草资源并强制留痕 ----------
    @staticmethod
    def update_resource_with_audit(
        db: Session,
        resource_id: str,
        delta_amount: Decimal,
        new_stage: str,
        change_type: str,
        change_reason: str,
        operator_user_id: int,
        required_manager_user_id: int | None = None,
    ) -> dict:
        """
        通过 SELECT ... FOR UPDATE + populate_existing() 悲观行锁防止并发扣减导致负库存/旧值覆盖，
        强校验 change_type 与 delta 方向一致，并在同一事务内写入 resource_change_log，任一步失败整体回滚。
        """
        try:
            ctype = change_type.strip().upper()
            delta = _quantize_2dp(delta_amount)
            if delta is None:
                raise ValueError("资源变动增量不能为空")
            if ctype == "ADD" and delta <= Decimal("0.00"):
                raise ValueError("ADD 类型变动增量必须大于 0")
            if ctype == "REDUCE" and delta >= Decimal("0.00"):
                raise ValueError("REDUCE 类型变动增量必须小于 0")
            if ctype == "STAGE_UPDATE" and delta != Decimal("0.00"):
                raise ValueError("STAGE_UPDATE 类型变动增量必须为 0")

            res = (
                db.query(ForestryResource)
                .filter(ForestryResource.resource_id == resource_id)
                .with_for_update()
                .populate_existing()
                .first()
            )
            if not res:
                raise ValueError(f"林草资源 {resource_id} 不存在")

            if required_manager_user_id is not None:
                region = (
                    db.query(ForestRegion)
                    .filter(ForestRegion.region_id == res.region_id)
                    .with_for_update(read=True)
                    .populate_existing()
                    .first()
                )
                if not region or region.manager_user_id != required_manager_user_id:
                    raise PermissionDeniedError(f"权限不足：无权修改非辖区资源 {resource_id}")

            before_val = _quantize_2dp(res.quantity_or_area)
            after_val = before_val + delta
            if after_val < Decimal("0.00"):
                raise ValueError(f"资源扣减后数值({after_val})不能小于0，操作拒绝")

            res.quantity_or_area = after_val
            res.growth_stage = new_stage.strip().upper()

            log = ResourceChangeLog(
                resource_id=resource_id,
                change_type=ctype,
                before_value=before_val,
                after_value=after_val,
                change_reason=change_reason,
                operator_user_id=operator_user_id,
            )
            db.add(log)
            db.flush()
            change_id = log.change_id
            db.commit()
            return {
                "resource_id": resource_id,
                "before_value": before_val,
                "after_value": after_val,
                "change_id": change_id,
            }
        except Exception:
            db.rollback()
            raise

    # ---------- Cross-Table Business Method 3: 登记设备维护并同步档案状态 ----------
    @staticmethod
    def complete_device_maintenance(
        db: Session,
        device_id: str,
        maintenance_type: str,
        dispatched_at: datetime,
        maintained_at: datetime,
        maintainer_user_id: int,
        after_status: str,
        maintenance_cost: Decimal,
        maintenance_content: str,
        maintenance_result: str,
        required_manager_user_id: int | None = None,
    ) -> dict:
        """
        单事务内行锁读取 device_archive（populate_existing 防旧值）-> 写入 device_maintenance（校验时间与费用CHECK）
        -> 当 maintained_at >= status_updated_at 时同步更新 current_status 与 status_updated_at；异常整批回滚。
        """
        try:
            dev = (
                db.query(DeviceArchive)
                .filter(DeviceArchive.device_id == device_id)
                .with_for_update()
                .populate_existing()
                .first()
            )
            if not dev:
                raise ValueError(f"设备 {device_id} 不存在")

            if required_manager_user_id is not None:
                region = (
                    db.query(ForestRegion)
                    .filter(ForestRegion.region_id == dev.region_id)
                    .with_for_update(read=True)
                    .populate_existing()
                    .first()
                )
                if not region or region.manager_user_id != required_manager_user_id:
                    raise PermissionDeniedError(f"权限不足：无权维护非辖区设备 {device_id}")

            before_status = dev.current_status
            after_st = after_status.strip().upper()
            cost_quant = _quantize_2dp(maintenance_cost)
            maint = DeviceMaintenance(
                device_id=device_id,
                maintenance_type=maintenance_type.strip().upper(),
                dispatched_at=dispatched_at,
                maintained_at=maintained_at,
                maintainer_user_id=maintainer_user_id,
                before_status=before_status,
                after_status=after_st,
                maintenance_cost=cost_quant,
                maintenance_content=maintenance_content,
                maintenance_result=maintenance_result,
            )
            db.add(maint)
            if dev.status_updated_at is None or maintained_at >= dev.status_updated_at:
                dev.current_status = after_st
                dev.status_updated_at = maintained_at
            db.flush()
            maint_id = maint.maintenance_id
            db.commit()
            return {
                "maintenance_id": maint_id,
                "before_status": before_status,
                "after_status": after_st,
            }
        except Exception:
            db.rollback()
            raise


class AuthorizedForestryService:
    """
    受控业务服务入口：强制校验登录态、实时角色权限矩阵与行级数据范围，
    所有写操作的操作人/维护人/反馈人 ID 均由已认证会话注入，杜绝前端/调用方伪造身份。
    """

    def __init__(self, security: SecurityService):
        self.security = security

    def list_open_alerts(
        self,
        db: Session,
        token: str,
        region_id: str | None = None,
        now: datetime | None = None,
    ) -> list[AlertRecord]:
        sess = self.security.authorize(db, token, "alert_record", "R", now=now, region_id=region_id)
        region_ids: list[str] | None = None
        if sess.role_code == "RANGER" and region_id is None:
            region_ids = self.security.get_managed_region_ids(db, sess.user_id)
        return ForestryDAO.list_open_alerts(db, region_id=region_id, region_ids=region_ids)

    def ingest_env_and_evaluate_alert(
        self,
        db: Session,
        token: str,
        sensor_id: str,
        collect_at: datetime,
        monitor_type: str,
        metric_value: Decimal | None,
        image_path: str | None = None,
        data_status: str = "VALID",
        now: datetime | None = None,
    ) -> dict:
        self.security.authorize(db, token, "env_monitor_data", "C", now=now)
        return ForestryDAO.ingest_env_and_evaluate_alert(
            db,
            sensor_id=sensor_id,
            collect_at=collect_at,
            monitor_type=monitor_type,
            metric_value=metric_value,
            image_path=image_path,
            data_status=data_status,
        )

    def update_resource_with_audit(
        self,
        db: Session,
        token: str,
        resource_id: str,
        delta_amount: Decimal,
        new_stage: str,
        change_type: str,
        change_reason: str,
        now: datetime | None = None,
    ) -> dict:
        # Resolve target region_id on fresh snapshot BEFORE authorize() so cross-region denial never touches session TTL
        with self.security._new_independent_session(db) as lookup_db:
            res = lookup_db.query(ForestryResource).filter(ForestryResource.resource_id == resource_id).first()
            target_region_id = res.region_id if res else None
        sess = self.security.authorize(
            db, token, "forestry_resource", "U", now=now, region_id=target_region_id
        )
        if target_region_id is None:
            raise ValueError(f"林草资源 {resource_id} 不存在")
        required_mgr = sess.user_id if sess.role_code == "RANGER" else None

        return ForestryDAO.update_resource_with_audit(
            db,
            resource_id=resource_id,
            delta_amount=delta_amount,
            new_stage=new_stage,
            change_type=change_type,
            change_reason=change_reason,
            operator_user_id=sess.user_id,
            required_manager_user_id=required_mgr,
        )

    def complete_device_maintenance(
        self,
        db: Session,
        token: str,
        device_id: str,
        maintenance_type: str,
        dispatched_at: datetime,
        maintained_at: datetime,
        after_status: str,
        maintenance_cost: Decimal,
        maintenance_content: str,
        maintenance_result: str,
        now: datetime | None = None,
    ) -> dict:
        with self.security._new_independent_session(db) as lookup_db:
            dev = lookup_db.query(DeviceArchive).filter(DeviceArchive.device_id == device_id).first()
            target_region_id = dev.region_id if dev else None
        sess = self.security.authorize(
            db, token, "device_maintenance", "C", now=now, region_id=target_region_id
        )
        if target_region_id is None:
            raise ValueError(f"设备 {device_id} 不存在")
        required_mgr = sess.user_id if sess.role_code == "RANGER" else None

        return ForestryDAO.complete_device_maintenance(
            db,
            device_id=device_id,
            maintenance_type=maintenance_type,
            dispatched_at=dispatched_at,
            maintained_at=maintained_at,
            maintainer_user_id=sess.user_id,
            after_status=after_status,
            maintenance_cost=maintenance_cost,
            maintenance_content=maintenance_content,
            maintenance_result=maintenance_result,
            required_manager_user_id=required_mgr,
        )

    def list_public_overview(self, db: Session, token: str, now: datetime | None = None) -> list[dict]:
        self.security.authorize(db, token, "v_stat_public_overview", "R", now=now)
        return ForestryDAO.list_public_overview(db)

    def submit_public_feedback(
        self,
        db: Session,
        token: str,
        region_id: str,
        feedback_type: str,
        description: str,
        now: datetime | None = None,
    ) -> dict:
        sess = self.security.authorize(db, token, "public_feedback", "C", now=now)
        return ForestryDAO.submit_public_feedback(
            db,
            reporter_user_id=sess.user_id,
            region_id=region_id,
            feedback_type=feedback_type,
            description=description,
        )

    def list_public_feedback(self, db: Session, token: str, now: datetime | None = None) -> list[PublicFeedback]:
        sess = self.security.authorize(db, token, "public_feedback", "R", now=now)
        if sess.role_code == "PUBLIC":
            return ForestryDAO.list_public_feedback(db, reporter_user_id=sess.user_id)
        if sess.role_code == "RANGER":
            rids = self.security.get_managed_region_ids(db, sess.user_id)
            return ForestryDAO.list_public_feedback(db, region_ids=rids)
        return ForestryDAO.list_public_feedback(db)
