"""Authorized administrative and supervisory operations for the course project."""
from datetime import datetime
from typing import Literal

from sqlalchemy import select, text
from sqlalchemy.orm import Session

from app.models import (
    AlertRule, DeviceArchive, DeviceMaintenance, EnvMonitorData, ForestRegion,
    PublicFeedback, ResourceChangeLog, Sensor, SysAuditLog, SysRole, SysUser,
)
from app.security import PermissionDeniedError, SecurityService, VIEW_ACCESS, hash_password


def _require_record(db: Session, model, ident):
    row = db.get(model, ident, populate_existing=True, with_for_update=True)
    if row is None:
        raise ValueError("目标记录不存在")
    return row


def _audit(db: Session, user_id: int, action: str, table: str, ident, detail: str) -> None:
    db.add(SysAuditLog(user_id=user_id, action_type=action, target_table=table,
                       target_pk=str(ident), detail=detail))


RULE_FIELDS = frozenset({
    "alert_type", "monitor_type", "operator", "threshold_value",
    "secondary_monitor_type", "secondary_operator", "secondary_threshold_value",
    "condition_expr", "alert_level", "response_limit_hours", "is_enabled",
})
DEVICE_FIELDS = frozenset({
    "device_name", "device_type", "model_spec", "purchased_date", "region_id",
    "installer_user_id", "warranty_months", "is_mobile", "current_status",
})


class ForestryAdministration:
    security: SecurityService

    def list_business_view(self, db: Session, token: str, view_name: str,
                           limit: int = 100) -> list[dict]:
        if view_name not in VIEW_ACCESS:
            raise ValueError("请选择受支持的业务视图")
        if not 1 <= limit <= 500:
            raise ValueError("条数须在 1 到 500 之间")
        actor = self.security.authorize(db, token, view_name, "R")
        columns = "*"
        conditions = []
        params = {"limit": limit}
        scope_column = VIEW_ACCESS[view_name][1]
        if actor.role_code == "RANGER" and scope_column:
            conditions.append(
                f"{scope_column} IN (SELECT {scope_column} FROM forest_region WHERE manager_user_id = :actor)"
            )
            params["actor"] = actor.user_id
        if view_name == "v_stat_report_catalog":
            columns = "report_id, template_id, report_name, stat_dimension, generate_cycle, stat_period, generated_at"
            if actor.role_code == "RANGER":
                conditions.append("published_at IS NOT NULL AND stat_dimension = 'REGION'")
        where = " WHERE " + " AND ".join(conditions) if conditions else ""
        rows = db.execute(text(f"SELECT {columns} FROM {view_name}{where} LIMIT :limit"), params)
        return [dict(row) for row in rows.mappings()]

    def set_region_public_environment(self, db: Session, token: str, region_id: str, public: bool) -> None:
        actor = self.security.authorize(db, token, "forest_region", "U")
        try:
            region = _require_record(db, ForestRegion, region_id)
            region.is_public_env = int(public)
            _audit(db, actor.user_id, "REGION_PRIVACY", "forest_region", region_id,
                   "公开温湿度日均值" if public else "取消公开温湿度日均值")
            db.commit()
        except Exception:
            db.rollback()
            raise

    def list_roles(self, db: Session, token: str) -> list[dict]:
        self.security.authorize(db, token, "sys_role", "R")
        rows = db.execute(select(SysRole.role_code, SysRole.role_name).order_by(SysRole.role_id))
        return [dict(row) for row in rows.mappings()]

    def list_users(self, db: Session, token: str) -> list[dict]:
        self.security.authorize(db, token, "sys_user", "R")
        rows = db.execute(
            select(SysUser.user_id, SysUser.username, SysUser.real_name, SysUser.is_active,
                   SysUser.locked_until_at, SysRole.role_code)
            .join(SysRole, SysUser.role_id == SysRole.role_id).order_by(SysUser.user_id)
        )
        return [dict(row) for row in rows.mappings()]

    def create_user(self, db: Session, token: str, *, username: str, real_name: str,
                    phone: str, password: str, role_code: str, email: str | None = None) -> int:
        actor = self.security.authorize(db, token, "sys_user", "C")
        try:
            if not all(value.strip() for value in (username, real_name, phone)) or len(password) < 8:
                raise ValueError("账号、姓名和电话必填，密码至少 8 个字符")
            role = db.scalar(select(SysRole).where(SysRole.role_code == role_code))
            if role is None:
                raise ValueError("角色不存在")
            salt, digest = hash_password(password)
            user = SysUser(username=username.strip(), real_name=real_name.strip(), phone=phone.strip(),
                           email=email, password_salt=salt, password_hash=digest, role_id=role.role_id)
            db.add(user)
            db.flush()
            user_id = user.user_id
            _audit(db, actor.user_id, "USER_CREATE", "sys_user", user_id, f"创建账号，角色 {role.role_code}")
            db.commit()
            return user_id
        except Exception:
            db.rollback()
            raise

    def update_user(self, db: Session, token: str, user_id: int, *, role_code: str | None = None,
                    active: bool | None = None, unlock: bool = False, password: str | None = None,
                    real_name: str | None = None, phone: str | None = None, email: str | None = None) -> None:
        actor = self.security.authorize(db, token, "sys_user", "U")
        try:
            user = _require_record(db, SysUser, user_id)
            if actor.user_id == user_id and (active is False or role_code not in (None, "ADMIN")):
                raise ValueError("当前管理员不能停用自己或取消自己的管理员权限")
            if role_code is not None:
                role = db.scalar(select(SysRole).where(SysRole.role_code == role_code))
                if role is None:
                    raise ValueError("角色不存在")
                user.role_id = role.role_id
            if active is not None:
                user.is_active = int(active)
            if password is not None:
                if len(password) < 8:
                    raise ValueError("密码至少 8 个字符")
                user.password_salt, user.password_hash = hash_password(password)
            if unlock or password is not None:
                user.failed_login_count = 0
                user.locked_until_at = None
            for key, value in (("real_name", real_name), ("phone", phone), ("email", email)):
                if value is not None:
                    if key != "email" and not value.strip():
                        raise ValueError("姓名和电话不能为空")
                    setattr(user, key, value.strip() or None)
            _audit(db, actor.user_id, "USER_UPDATE", "sys_user", user_id, "管理员修改账号信息或访问权限")
            db.commit()
            if active is False or password is not None:
                self.security.revoke_user_sessions(user_id)
        except Exception:
            db.rollback()
            raise

    def list_alert_rules(self, db: Session, token: str) -> list[AlertRule]:
        self.security.authorize(db, token, "alert_rule", "R")
        return list(db.scalars(select(AlertRule).order_by(AlertRule.rule_id)))

    def save_alert_rule(self, db: Session, token: str, rule_id: str,
                        *, create: bool = False, **fields) -> str:
        actor = self.security.authorize(db, token, "alert_rule", "C" if create else "U")
        try:
            if not rule_id.strip() or not fields or fields.keys() - RULE_FIELDS:
                raise ValueError("预警规则编号或字段不合法")
            rule = AlertRule(rule_id=rule_id) if create else _require_record(db, AlertRule, rule_id)
            for key, value in fields.items():
                setattr(rule, key, value)
            if create:
                db.add(rule)
            _audit(db, actor.user_id, "RULE_WRITE", "alert_rule", rule_id, "新增或更新预警规则")
            db.commit()
            return rule_id
        except Exception:
            db.rollback()
            raise

    def save_device(self, db: Session, token: str, device_id: str,
                    *, create: bool = False, **fields) -> str:
        actor = self.security.authorize(db, token, "device_archive", "C" if create else "U")
        try:
            if not device_id.strip() or not fields or fields.keys() - DEVICE_FIELDS:
                raise ValueError("设备编号或档案字段不合法")
            device = DeviceArchive(device_id=device_id) if create else _require_record(db, DeviceArchive, device_id)
            region_id = fields.get("region_id", device.region_id)
            if not create and region_id != device.region_id:
                sensor = db.scalar(select(Sensor).where(Sensor.device_id == device_id).with_for_update())
                if sensor is not None:
                    has_history = db.scalar(
                        select(EnvMonitorData.data_id).where(EnvMonitorData.sensor_id == sensor.sensor_id).limit(1)
                    )
                    if has_history is not None:
                        raise ValueError("传感器已有监测历史。请停用旧测点并在新区域登记测点，保留原始归属")
                    sensor.region_id = region_id
            for key, value in fields.items():
                setattr(device, key, value)
            if "current_status" in fields:
                device.status_updated_at = datetime.now()
            if create:
                db.add(device)
            _audit(db, actor.user_id, "DEVICE_WRITE", "device_archive", device_id, "新增或更新设备档案")
            db.commit()
            return device_id
        except Exception:
            db.rollback()
            raise

    def delete_unused_record(self, db: Session, token: str,
                             target: Literal["device_archive", "alert_rule"], ident: str) -> None:
        models = {"device_archive": DeviceArchive, "alert_rule": AlertRule}
        if target not in models:
            raise ValueError("不支持删除该类记录")
        actor = self.security.authorize(db, token, target, "D")
        try:
            db.delete(_require_record(db, models[target], ident))
            _audit(db, actor.user_id, "RECORD_DELETE", target, ident, "移除未被业务历史引用的记录")
            db.commit()
        except Exception:
            db.rollback()
            raise

    def handle_public_feedback(self, db: Session, token: str, feedback_id: int,
                               status: str, reply: str) -> None:
        expected = {"VERIFIED": "PENDING", "RESOLVED": "VERIFIED"}
        if status not in expected or not 0 < len(reply.strip()) <= 500:
            raise ValueError("请提供有效状态和不超过 500 字的处理说明")
        with self.security._new_independent_session(db) as lookup:
            found = lookup.get(PublicFeedback, feedback_id)
            region_id = found.region_id if found else None
        actor = self.security.authorize(db, token, "public_feedback", "U", region_id=region_id)
        try:
            row = _require_record(db, PublicFeedback, feedback_id)
            if actor.role_code == "RANGER":
                region = db.get(ForestRegion, row.region_id, with_for_update={"read": True}, populate_existing=True)
                if region.manager_user_id != actor.user_id:
                    raise PermissionDeniedError("反馈不在当前辖区")
            if row.handle_status == status and row.reply_content == reply.strip():
                db.rollback()
                return
            if row.handle_status != expected[status]:
                raise ValueError("处理顺序为待核实、已核实、已解决")
            row.handle_status = status
            row.reply_content = reply.strip()
            _audit(db, actor.user_id, "FEEDBACK_REVIEW", "public_feedback", feedback_id, status)
            db.commit()
        except Exception:
            db.rollback()
            raise

    def record_supervision(self, db: Session, token: str, target: str, record_id: int,
                           accepted: bool, notes: str) -> int:
        actor = self.security.authorize(db, token, "record_review", "C")
        sources = {"resource_change_log": ResourceChangeLog, "device_maintenance": DeviceMaintenance}
        try:
            if target not in sources or not 0 < len(notes.strip()) <= 480:
                raise ValueError("请选择资源变动或设备维护记录，并填写核验意见")
            _require_record(db, sources[target], record_id)
            detail = f"{'通过' if accepted else '待整改'} {notes.strip()}"
            event = SysAuditLog(user_id=actor.user_id, action_type="SUPERVISION_REVIEW",
                                target_table=target, target_pk=str(record_id), detail=detail)
            db.add(event)
            db.flush()
            ident = event.audit_id
            db.commit()
            return ident
        except Exception:
            db.rollback()
            raise

    def list_audit(self, db: Session, token: str, action: str | None = None,
                   limit: int = 100) -> list[SysAuditLog]:
        self.security.authorize(db, token, "sys_audit_log", "R")
        if not 1 <= limit <= 500:
            raise ValueError("条数须在 1 到 500 之间")
        stmt = select(SysAuditLog).order_by(SysAuditLog.audit_id.desc()).limit(limit)
        if action is not None:
            stmt = stmt.where(SysAuditLog.action_type == action)
        return list(db.scalars(stmt))
