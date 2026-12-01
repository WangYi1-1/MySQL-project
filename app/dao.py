# -*- coding: utf-8 -*-
"""
DAO & Authorized Transactional Business Service Layer for Smart Forestry System:
- ForestryDAO: low-level CRUD + 3 cross-table transactional business methods with explicit rollback,
  quantized validation, savepoint-scoped 1062 idempotency, and SELECT ... FOR UPDATE + populate_existing()
- AuthorizedForestryService: unified RBAC + row-level scope (RANGER region isolation / PUBLIC self-feedback
  isolation / session-derived operator IDs) wrapping real data operations
"""
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from sqlalchemy import func, text
from sqlalchemy.orm import Session
from sqlalchemy.exc import DBAPIError, IntegrityError
from app.administration import ForestryAdministration
from app.models import (
    ForestRegion, Sensor, EnvMonitorData, AlertRule, AlertRecord, AlertNotification,
    ForestryResource, ResourceChangeLog, DeviceArchive, DeviceMaintenance, DeviceStatusData,
    PublicFeedback, SysAuditLog,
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


def _lock_region(db: Session, region_id: str, manager_id: int | None = None) -> None:
    region = db.query(ForestRegion).filter_by(region_id=region_id).with_for_update().populate_existing().first()
    if region is None:
        raise ValueError(f"区域 {region_id} 不存在")
    if manager_id is not None and region.manager_user_id != manager_id:
        raise PermissionDeniedError(f"权限不足：无权操作非辖区 {region_id}")


def _get_ingest_sensor(db: Session, sensor_id: str, monitor_type: str) -> Sensor:
    sensor = db.query(Sensor).filter_by(sensor_id=sensor_id).with_for_update(read=True).populate_existing().first()
    if sensor is None:
        raise ValueError(f"传感器 {sensor_id} 不存在")
    if not sensor.is_enabled:
        raise ValueError(f"传感器 {sensor_id} 已停用，拒绝采集入库")
    if sensor.monitor_type.upper() != monitor_type:
        raise ValueError(f"监测类型不匹配：传感器 {sensor_id} 注册类型为 {sensor.monitor_type}，传入为 {monitor_type}")
    return sensor


def _match_env_alerts(db: Session, sensor: Sensor, value: Decimal | None, collect_at: datetime) -> int:
    if value is None:
        return 0
    db.execute(
        text("CALL sp_match_env_alerts(:sensor, :region, :type, :value, :time, @matched_count)"),
        {"sensor": sensor.sensor_id, "region": sensor.region_id, "type": sensor.monitor_type,
         "value": value, "time": collect_at},
    ).close()
    return int(db.execute(text("SELECT @matched_count")).scalar_one())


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
        """写入分钟样本并事务性评估预警，采集端标记无效的样本仅记审计。"""
        try:
            mtype = monitor_type.strip().upper()
            status_norm = data_status.strip().upper()
            if status_norm not in {"VALID", "INVALID"}:
                raise ValueError("数据状态必须为 VALID 或 INVALID")
            collect_at = collect_at.replace(second=0, microsecond=0)
            sensor = _get_ingest_sensor(db, sensor_id, mtype)
            if status_norm == "INVALID":
                db.add(SysAuditLog(
                    action_type="INVALID_DATA", target_table="env_monitor_data", target_pk=sensor_id,
                    detail=f"已剔除传感器 {sensor_id} 在 {collect_at:%Y-%m-%d %H:%M} 上报的无效样本",
                ))
                db.commit()
                return {"data_id": None, "alerts_created": 0, "discarded": True}

            _lock_region(db, sensor.region_id)
            val_quant = _quantize_2dp(metric_value)
            existing = (
                db.query(EnvMonitorData).filter_by(sensor_id=sensor_id, collect_at=collect_at)
                .with_for_update().populate_existing().first()
            )
            if existing is not None:
                if (existing.data_status, existing.metric_value, existing.image_path) != (
                    status_norm, val_quant, image_path
                ):
                    raise ValueError("该传感器在此分钟已有不同的监测值，请通过复核流程处理")
                data_id = existing.data_id
                db.commit()
                return {"data_id": data_id, "alerts_created": 0}
            record = EnvMonitorData(
                sensor_id=sensor_id,
                collect_at=collect_at,
                monitor_type=mtype,
                metric_value=val_quant,
                image_path=image_path,
                data_status=status_norm,
            )
            db.add(record)
            db.flush()
            data_id = record.data_id
            alerts_created = _match_env_alerts(db, sensor, val_quant, collect_at)
            db.commit()
            return {"data_id": data_id, "alerts_created": alerts_created}
        except Exception:
            db.rollback()
            raise

    @staticmethod
    def correct_invalid_monitoring(
        db: Session, data_id: int, metric_value: Decimal | None, image_path: str | None, operator_id: int
    ) -> dict:
        try:
            target = db.get(EnvMonitorData, data_id)
            if target is None:
                raise ValueError(f"监测记录 {data_id} 不存在")
            sensor = _get_ingest_sensor(db, target.sensor_id, target.monitor_type)
            _lock_region(db, sensor.region_id)
            row = db.query(EnvMonitorData).filter_by(data_id=data_id).with_for_update().populate_existing().one()
            if row.data_status != "INVALID":
                raise ValueError("该监测记录已有效，不能重复复核")
            original = row.image_path if row.monitor_type == "IMAGE" else row.metric_value
            row.metric_value = _quantize_2dp(metric_value)
            row.image_path = image_path
            row.data_status = "VALID"
            db.flush()
            corrected = row.image_path if row.monitor_type == "IMAGE" else row.metric_value
            db.add(SysAuditLog(
                user_id=operator_id, action_type="DML_CHANGE", target_table="env_monitor_data",
                target_pk=str(data_id), detail=f"异常监测数据复核通过：{original!s:.140} → {corrected!s:.140}",
            ))
            created = _match_env_alerts(db, sensor, row.metric_value, row.collect_at.replace(second=0, microsecond=0))
            db.commit()
            return {"data_id": data_id, "alerts_created": created}
        except Exception:
            db.rollback()
            raise

    @staticmethod
    def handle_alert(
        db: Session, alert_id: int, status: str, result: str | None, actor_id: int,
        effective_at: datetime, required_manager_user_id: int | None,
    ) -> dict:
        try:
            # Ingestion also locks the region before alert rows.
            region_id = db.query(AlertRecord.region_id).filter_by(alert_id=alert_id).scalar()
            if region_id is None:
                raise ValueError(f"预警 {alert_id} 不存在")
            _lock_region(db, region_id, required_manager_user_id)
            alert = db.query(AlertRecord).filter_by(alert_id=alert_id).with_for_update().populate_existing().one()
            status = status.strip().upper()
            result = result.strip() if result is not None else None
            if (alert.handle_status, status) not in {
                ("PENDING", "PROCESSING"), ("PROCESSING", "CLOSED")
            }:
                raise ValueError("预警状态须依次从未处理变为处理中、已结案")
            if alert.region_id != region_id:
                raise ValueError("预警所属区域已变更，请重新操作")
            if effective_at < alert.triggered_at:
                raise ValueError("处理时间不能早于触发时间")
            if status == "CLOSED" and not result:
                raise ValueError("结案须填写处理结果")
            alert.handle_status = status
            alert.handler_user_id = actor_id
            alert.handle_result = result or alert.handle_result
            alert.handled_at = effective_at if status == "CLOSED" else None
            db.add(SysAuditLog(
                user_id=actor_id, action_type="DML_CHANGE", target_table="alert_record",
                target_pk=str(alert_id), detail=f"预警处理状态更新为 {status}",
            ))
            db.commit()
            return {"alert_id": alert_id, "handle_status": status, "handler_user_id": actor_id}
        except Exception:
            db.rollback()
            raise

    @staticmethod
    def ingest_device_status(
        db: Session, device_id: str, collect_at: datetime, run_status: str, signal_strength: int,
        battery_pct: int | None,
    ) -> dict:
        """保存同一设备每小时首条状态，识别重传与冲突并由触发器同步状态。"""
        try:
            collect_at = collect_at.replace(minute=0, second=0, microsecond=0)
            run_status = run_status.strip().upper()
            device = db.query(DeviceArchive).filter_by(device_id=device_id).with_for_update().populate_existing().first()
            if device is None:
                raise ValueError(f"设备 {device_id} 不存在")
            if battery_pct is not None and not device.is_mobile:
                raise ValueError("固定设备不记录电池电量")
            reading = (
                db.query(DeviceStatusData).filter_by(device_id=device_id, collect_at=collect_at)
                .with_for_update().populate_existing().first()
            )
            if reading is not None:
                if (reading.run_status, reading.signal_strength, reading.battery_pct) != (
                    run_status, signal_strength, battery_pct
                ):
                    raise ValueError("该设备在此小时已有不同的状态记录")
                status_id = reading.status_id
                db.commit()
                return {"status_id": status_id, "duplicate": True}
            reading = DeviceStatusData(
                device_id=device_id, collect_at=collect_at, run_status=run_status,
                signal_strength=signal_strength, battery_pct=battery_pct,
            )
            db.add(reading)
            db.flush()
            status_id = reading.status_id
            db.commit()
            return {"status_id": status_id, "duplicate": False}
        except Exception:
            db.rollback()
            raise

    # ---------- Cross-Table Business Method 2: 悲观锁原子更新林草资源并强制留痕 ----------
    @staticmethod
    def list_resources(
        db: Session,
        region_id: str | None = None,
        resource_type: str | None = None,
        growth_stage: str | None = None,
        region_ids: list[str] | None = None,
    ) -> list[ForestryResource]:
        query = db.query(ForestryResource)
        if region_id is not None:
            query = query.filter(ForestryResource.region_id == region_id)
        if region_ids is not None:
            query = query.filter(ForestryResource.region_id.in_(region_ids))
        if resource_type is not None:
            query = query.filter(ForestryResource.resource_type == resource_type.upper())
        if growth_stage is not None:
            query = query.filter(ForestryResource.growth_stage == growth_stage.upper())
        return query.order_by(ForestryResource.region_id, ForestryResource.resource_id).all()

    @staticmethod
    def resource_statistics(
        db: Session,
        region_id: str | None = None,
        resource_type: str | None = None,
        growth_stage: str | None = None,
        region_ids: list[str] | None = None,
    ) -> list[dict]:
        dimensions = (
            ForestryResource.region_id, ForestryResource.resource_type,
            ForestryResource.growth_stage, ForestryResource.measure_unit,
        )
        query = db.query(*dimensions, func.count().label("record_count"),
                         func.sum(ForestryResource.quantity_or_area).label("total_amount"))
        if region_id is not None:
            query = query.filter(ForestryResource.region_id == region_id)
        if region_ids is not None:
            query = query.filter(ForestryResource.region_id.in_(region_ids))
        if resource_type is not None:
            query = query.filter(ForestryResource.resource_type == resource_type.upper())
        if growth_stage is not None:
            query = query.filter(ForestryResource.growth_stage == growth_stage.upper())
        return [row._asdict() for row in query.group_by(*dimensions).order_by(*dimensions).all()]

    @staticmethod
    def list_resource_changes(
        db: Session,
        resource_id: str | None = None,
        region_id: str | None = None,
        region_ids: list[str] | None = None,
    ) -> list[ResourceChangeLog]:
        query = db.query(ResourceChangeLog).join(ForestryResource)
        if resource_id is not None:
            query = query.filter(ResourceChangeLog.resource_id == resource_id)
        if region_id is not None:
            query = query.filter(ForestryResource.region_id == region_id)
        if region_ids is not None:
            query = query.filter(ForestryResource.region_id.in_(region_ids))
        return query.order_by(ResourceChangeLog.changed_at.desc(), ResourceChangeLog.change_id.desc()).all()

    @staticmethod
    def create_resource(
        db: Session,
        resource_id: str,
        resource_type: str,
        region_id: str,
        species_name: str,
        quantity_or_area: Decimal,
        growth_stage: str,
        planted_date: date,
        change_reason: str,
        operator_user_id: int,
    ) -> dict:
        """Record the starting quantity and growth stage together with the new resource."""
        try:
            kind = resource_type.strip().upper()
            unit = {"TREE": "株", "GRASSLAND": "公顷"}.get(kind)
            amount = _quantize_2dp(quantity_or_area)
            if unit is None:
                raise ValueError("资源类型必须是 TREE 或 GRASSLAND")
            if amount is None or not amount.is_finite() or amount < 0:
                raise ValueError("资源初始数量或面积必须为非负数")
            if kind == "TREE" and amount != amount.to_integral_value():
                raise ValueError("树木数量必须为整数株")
            if not species_name.strip() or not change_reason.strip():
                raise ValueError("品种名称和变动原因不能为空")
            stage = growth_stage.strip().upper()
            resource = ForestryResource(
                resource_id=resource_id,
                resource_type=kind,
                region_id=region_id,
                species_name=species_name.strip(),
                quantity_or_area=amount,
                measure_unit=unit,
                growth_stage=stage,
                planted_date=planted_date,
            )
            db.add(resource)
            db.flush()
            log = ResourceChangeLog(
                resource_id=resource_id,
                change_type="ADD",
                before_value=Decimal("0.00"),
                after_value=amount,
                after_stage=stage,
                change_reason=change_reason.strip(),
                operator_user_id=operator_user_id,
            )
            db.add(log)
            db.flush()
            result = {"resource_id": resource_id, "change_id": log.change_id}
            db.commit()
            return result
        except Exception:
            db.rollback()
            raise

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
        return ForestryDAO.bulk_update_resources_with_audit(
            db,
            [{"resource_id": resource_id, "delta_amount": delta_amount, "new_stage": new_stage,
              "change_type": change_type, "change_reason": change_reason}],
            operator_user_id,
            required_manager_user_id,
        )[0]

    @staticmethod
    def bulk_update_resources_with_audit(
        db: Session,
        changes: list[dict],
        operator_user_id: int,
        required_manager_user_id: int | None = None,
    ) -> list[dict]:
        """Update in identifier order to keep lock acquisition deterministic; commit all or none."""
        try:
            if not changes:
                raise ValueError("批量更新至少需要一条资源变动")
            resource_ids = [str(item["resource_id"]).casefold() for item in changes]
            if len(set(resource_ids)) != len(resource_ids):
                raise ValueError("同一批次不能重复更新同一资源")
            logs = {}
            matched_ids = set()
            for item in sorted(changes, key=lambda item: item["resource_id"].casefold()):
                log = ForestryDAO._apply_resource_change(
                    db, operator_user_id=operator_user_id,
                    required_manager_user_id=required_manager_user_id, **item,
                )
                if log.resource_id in matched_ids:
                    raise ValueError("同一批次不能重复更新同一资源")
                matched_ids.add(log.resource_id)
                logs[item["resource_id"]] = log
            db.flush()
            results = []
            for item in changes:
                log = logs[item["resource_id"]]
                results.append({
                    "resource_id": log.resource_id,
                    "before_value": log.before_value,
                    "after_value": log.after_value,
                    "before_stage": log.before_stage,
                    "after_stage": log.after_stage,
                    "change_id": log.change_id,
                })
            db.commit()
            return results
        except Exception:
            db.rollback()
            raise

    @staticmethod
    def _apply_resource_change(
        db: Session,
        resource_id: str,
        delta_amount: Decimal,
        new_stage: str,
        change_type: str,
        change_reason: str,
        operator_user_id: int,
        required_manager_user_id: int | None,
    ) -> ResourceChangeLog:
        ctype = change_type.strip().upper()
        if ctype not in {"ADD", "REDUCE", "STAGE_UPDATE"}:
            raise ValueError("资源变动类型无效")
        delta = _quantize_2dp(delta_amount)
        if delta is None or not delta.is_finite():
            raise ValueError("资源变动增量必须为有限数值")
        if ctype == "ADD" and delta <= 0:
            raise ValueError("ADD 类型变动增量必须大于 0")
        if ctype == "REDUCE" and delta >= 0:
            raise ValueError("REDUCE 类型变动增量必须小于 0")
        if ctype == "STAGE_UPDATE" and delta != 0:
            raise ValueError("STAGE_UPDATE 类型变动增量必须为 0")
        if not change_reason.strip():
            raise ValueError("资源变动原因不能为空")

        resource = (
            db.query(ForestryResource)
            .filter(ForestryResource.resource_id == resource_id)
            .with_for_update().populate_existing().first()
        )
        if resource is None:
            raise ValueError(f"林草资源 {resource_id} 不存在")
        if required_manager_user_id is not None:
            region = (
                db.query(ForestRegion).filter(ForestRegion.region_id == resource.region_id)
                .with_for_update(read=True).populate_existing().first()
            )
            if region is None or region.manager_user_id != required_manager_user_id:
                raise PermissionDeniedError(f"权限不足：无权修改非辖区资源 {resource_id}")

        before_value = resource.quantity_or_area
        after_value = before_value + delta
        if after_value < 0:
            raise ValueError(f"资源扣减后数值({after_value})不能小于0，操作拒绝")
        if resource.resource_type == "TREE" and after_value != after_value.to_integral_value():
            raise ValueError("树木数量必须为整数株")

        log = ResourceChangeLog(
            resource_id=resource.resource_id,
            change_type=ctype,
            before_value=before_value,
            after_value=after_value,
            before_stage=resource.growth_stage,
            after_stage=new_stage.strip().upper(),
            change_reason=change_reason.strip(),
            operator_user_id=operator_user_id,
        )
        resource.quantity_or_area = after_value
        resource.growth_stage = log.after_stage
        db.add(log)
        return log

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


class AuthorizedForestryService(ForestryAdministration):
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
        actor = self.security.authorize(db, token, "env_monitor_data", "C", now=now)
        try:
            return ForestryDAO.ingest_env_and_evaluate_alert(
                db, sensor_id=sensor_id, collect_at=collect_at, monitor_type=monitor_type,
                metric_value=metric_value, image_path=image_path, data_status=data_status,
            )
        except DBAPIError as error:
            details = getattr(error.orig, "args", ())
            if len(details) > 1 and details[0] == 3819 and "ck_env_metric_range" in str(details[1]):
                self.security._write_independent_audit(
                    db, actor.user_id, "INVALID_DATA", "env_monitor_data", sensor_id,
                    f"传感器 {sensor_id} 在 {collect_at:%Y-%m-%d %H:%M} 的样本未通过量程或类型检查，已剔除",
                )
            raise

    def list_monitoring(
        self, db: Session, token: str, region_id: str | None = None, *,
        latest: bool = False, limit: int = 100, now: datetime | None = None,
    ) -> list[dict]:
        if not 1 <= limit <= 500:
            raise ValueError("查询条数须在 1 到 500 之间")
        actor = self.security.authorize(db, token, "env_monitor_data", "R", now=now, region_id=region_id)
        stmt = (
            db.query(EnvMonitorData.data_id, Sensor.region_id, EnvMonitorData.sensor_id,
                     EnvMonitorData.monitor_type, EnvMonitorData.collect_at,
                     EnvMonitorData.metric_value, EnvMonitorData.image_path)
            .join(Sensor, EnvMonitorData.sensor_id == Sensor.sensor_id)
            .join(ForestRegion, Sensor.region_id == ForestRegion.region_id)
            .filter(EnvMonitorData.data_status == "VALID")
        )
        if actor.role_code == "RANGER":
            stmt = stmt.filter(ForestRegion.manager_user_id == actor.user_id)
        if region_id is not None:
            stmt = stmt.filter(Sensor.region_id == region_id)
        if latest:
            ranked = stmt.add_columns(func.row_number().over(
                partition_by=EnvMonitorData.sensor_id,
                order_by=(EnvMonitorData.collect_at.desc(), EnvMonitorData.data_id.desc()),
            ).label("rank_no")).subquery()
            stmt = db.query(*(col for col in ranked.c if col.key != "rank_no")).filter(ranked.c.rank_no == 1)
            stmt = stmt.order_by(ranked.c.collect_at.desc(), ranked.c.data_id.desc())
        else:
            stmt = stmt.order_by(EnvMonitorData.collect_at.desc(), EnvMonitorData.data_id.desc())
        return [dict(row._mapping) for row in stmt.limit(limit)]

    def list_public_environment(self, db: Session, token: str, now: datetime | None = None) -> list[dict]:
        self.security.authorize(db, token, "v_stat_public_overview", "R", now=now)
        rows = db.execute(text("""
            SELECT v.region_name, v.stat_date, v.monitor_type, v.avg_value
            FROM v_env_region_daily_avg v JOIN forest_region r ON v.region_id = r.region_id
            WHERE r.is_public_env = 1 AND v.monitor_type IN ('TEMP', 'HUMIDITY')
            ORDER BY v.stat_date DESC, v.region_name, v.monitor_type LIMIT 100
        """)).mappings()
        return [dict(row) for row in rows]

    def list_monitoring_issues(self, db: Session, token: str, now: datetime | None = None) -> dict[str, list]:
        self.security.authorize(db, token, "v_env_abnormal_data", "R", now=now)
        samples = db.execute(text(
            "SELECT * FROM v_env_abnormal_data ORDER BY collect_at DESC, data_id DESC LIMIT 100"
        )).mappings().all()
        discarded = db.query(SysAuditLog).filter_by(
            action_type="INVALID_DATA", target_table="env_monitor_data"
        ).order_by(SysAuditLog.audit_id.desc()).limit(100).all()
        return {"samples": [dict(row) for row in samples],
                "events": [{"time": event.created_at, "detail": event.detail} for event in discarded]}

    def correct_invalid_monitoring(
        self, db: Session, token: str, data_id: int, metric_value: Decimal | None = None,
        image_path: str | None = None, now: datetime | None = None,
    ) -> dict:
        actor = self.security.authorize(db, token, "env_monitor_data", "U", now=now)
        return ForestryDAO.correct_invalid_monitoring(db, data_id, metric_value, image_path, actor.user_id)

    def list_alert_inbox(self, db: Session, token: str, now: datetime | None = None) -> list[dict]:
        actor = self.security.authorize(db, token, "alert_notification", "R", now=now)
        rows = (
            db.query(AlertNotification.notify_id, AlertNotification.alert_id, AlertNotification.sent_at,
                     AlertNotification.notify_channel, AlertNotification.receive_status,
                     AlertRecord.region_id, AlertRecord.alert_content)
            .join(AlertRecord, AlertNotification.alert_id == AlertRecord.alert_id)
            .filter(AlertNotification.receiver_user_id == actor.user_id)
            .order_by(AlertNotification.notify_id.desc()).limit(100)
        )
        return [dict(row._mapping) for row in rows]

    def acknowledge_alert_notification(
        self, db: Session, token: str, notify_id: int, now: datetime | None = None,
    ) -> None:
        actor = self.security.authorize(db, token, "alert_notification", "U", now=now)
        try:
            notification = db.query(AlertNotification).filter_by(
                notify_id=notify_id, receiver_user_id=actor.user_id
            ).with_for_update().populate_existing().first()
            if notification is None:
                raise PermissionDeniedError("通知不存在或不属于当前账号")
            if notification.receive_status not in ("DELIVERED", "READ"):
                raise ValueError("站内信送达后才能确认阅读")
            if notification.receive_status == "DELIVERED":
                notification.receive_status = "READ"
                notification.confirmed_at = max(now or datetime.now(), notification.sent_at)
            db.commit()
        except Exception:
            db.rollback()
            raise

    def handle_alert(self, db: Session, token: str, alert_id: int, status: str,
                     result: str | None = None, now: datetime | None = None) -> dict:
        with self.security._new_independent_session(db) as lookup:
            region_id = lookup.query(AlertRecord.region_id).filter_by(alert_id=alert_id).scalar()
        actor = self.security.authorize(db, token, "alert_record", "U", now=now, region_id=region_id)
        return ForestryDAO.handle_alert(
            db, alert_id, status, result, actor.user_id, now or datetime.now(),
            actor.user_id if actor.role_code == "RANGER" else None,
        )

    def list_devices(self, db: Session, token: str, region_id: str | None = None,
                     now: datetime | None = None) -> list[DeviceArchive]:
        actor = self.security.authorize(db, token, "device_archive", "R", now=now, region_id=region_id)
        stmt = db.query(DeviceArchive)
        if region_id is not None:
            stmt = stmt.filter(DeviceArchive.region_id == region_id)
        if actor.role_code == "RANGER":
            stmt = stmt.join(ForestRegion, ForestRegion.region_id == DeviceArchive.region_id).filter(
                ForestRegion.manager_user_id == actor.user_id
            )
        return stmt.order_by(DeviceArchive.device_id).all()

    def ingest_device_status(
        self, db: Session, token: str, device_id: str, collect_at: datetime, run_status: str,
        *, signal_strength: int, battery_pct: int | None = None, now: datetime | None = None,
    ) -> dict:
        self.security.authorize(db, token, "device_status_data", "C", now=now)
        return ForestryDAO.ingest_device_status(db, device_id, collect_at, run_status, signal_strength, battery_pct)

    def list_device_reminders(self, db: Session, token: str, now: datetime | None = None) -> list[dict]:
        actor = self.security.authorize(db, token, "device_status_data", "R", now=now)
        rows = db.query(SysAuditLog).filter_by(
            user_id=actor.user_id, action_type="FAULT_ALERT"
        ).order_by(SysAuditLog.audit_id.desc()).limit(100).all()
        return [{"time": row.created_at, "detail": row.detail} for row in rows]

    def flag_missing_device_heartbeats(self, db: Session, token: str, now: datetime | None = None) -> list[str]:
        self.security.authorize(db, token, "device_status_data", "C", now=now)
        check_time = now or datetime.now()
        cutoff = check_time - timedelta(hours=2)
        offline = []
        try:
            candidates = (
                db.query(DeviceArchive)
                .filter(DeviceArchive.current_status != "OFFLINE", DeviceArchive.status_updated_at <= cutoff)
                .order_by(DeviceArchive.device_id).with_for_update().populate_existing().all()
            )
            for device in candidates:
                last_heartbeat = db.query(func.max(DeviceStatusData.collect_at)).filter_by(
                    device_id=device.device_id
                ).scalar()
                if last_heartbeat is None or last_heartbeat > cutoff:
                    continue
                manager = db.get(ForestRegion, device.region_id)
                device.current_status = "OFFLINE"
                device.status_updated_at = max(device.status_updated_at, last_heartbeat + timedelta(hours=2))
                db.add(SysAuditLog(user_id=manager.manager_user_id, action_type="FAULT_ALERT",
                                   target_table="device_archive", target_pk=device.device_id,
                                   detail=f"设备 {device.device_id} 连续两小时未收到心跳，已标记为离线"))
                offline.append(device.device_id)
            db.commit()
        except Exception:
            db.rollback()
            raise
        return offline

    def list_resources(
        self,
        db: Session,
        token: str,
        region_id: str | None = None,
        resource_type: str | None = None,
        growth_stage: str | None = None,
        now: datetime | None = None,
    ) -> list[ForestryResource]:
        sess = self.security.authorize(db, token, "forestry_resource", "R", now=now, region_id=region_id)
        regions = self.security.get_managed_region_ids(db, sess.user_id) if sess.role_code == "RANGER" else None
        return ForestryDAO.list_resources(db, region_id, resource_type, growth_stage, regions)

    def resource_statistics(
        self,
        db: Session,
        token: str,
        region_id: str | None = None,
        resource_type: str | None = None,
        growth_stage: str | None = None,
        now: datetime | None = None,
    ) -> list[dict]:
        sess = self.security.authorize(db, token, "forestry_resource", "R", now=now, region_id=region_id)
        regions = self.security.get_managed_region_ids(db, sess.user_id) if sess.role_code == "RANGER" else None
        return ForestryDAO.resource_statistics(db, region_id, resource_type, growth_stage, regions)

    def list_resource_changes(
        self,
        db: Session,
        token: str,
        resource_id: str | None = None,
        region_id: str | None = None,
        now: datetime | None = None,
    ) -> list[ResourceChangeLog]:
        sess = self.security.authorize(db, token, "resource_change_log", "R", now=now, region_id=region_id)
        regions = self.security.get_managed_region_ids(db, sess.user_id) if sess.role_code == "RANGER" else None
        return ForestryDAO.list_resource_changes(db, resource_id, region_id, regions)

    def create_resource(
        self,
        db: Session,
        token: str,
        resource_id: str,
        resource_type: str,
        region_id: str,
        species_name: str,
        quantity_or_area: Decimal,
        growth_stage: str,
        planted_date: date,
        change_reason: str,
        now: datetime | None = None,
    ) -> dict:
        sess = self.security.authorize(db, token, "forestry_resource", "C", now=now, region_id=region_id)
        return ForestryDAO.create_resource(
            db, resource_id, resource_type, region_id, species_name, quantity_or_area,
            growth_stage, planted_date, change_reason, sess.user_id,
        )

    def bulk_update_resources_with_audit(
        self,
        db: Session,
        token: str,
        changes: list[dict],
        now: datetime | None = None,
    ) -> list[dict]:
        with self.security._new_independent_session(db) as lookup_db:
            regions = []
            for change in changes:
                resource = lookup_db.get(ForestryResource, change["resource_id"])
                regions.append(resource.region_id if resource else None)
        sess = self.security.authorize(
            db, token, "forestry_resource", "U", now=now,
            region_ids=sorted({region for region in regions if region is not None}),
        )
        for change, region in zip(changes, regions):
            if region is None:
                raise ValueError(f"林草资源 {change['resource_id']} 不存在")
        return ForestryDAO.bulk_update_resources_with_audit(
            db, changes, sess.user_id, sess.user_id if sess.role_code == "RANGER" else None,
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
