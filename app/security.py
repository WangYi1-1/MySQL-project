# -*- coding: utf-8 -*-
"""
Security & Access Control Module for Smart Forestry System:
- Salted PBKDF2-HMAC-SHA256 password hashing (16-byte salt, 100,000 iterations)
- Concurrency-safe 5-strike account lockout (independent auth transaction + FOR UPDATE row lock,
  expired-lock reset, locked-attempt audit without ever committing caller's business session)
- In-process idle session timeout (>= 30 minutes), fresh-snapshot live user/role/scope checks on every authorize(),
  and touch() strictly deferred until BOTH role matrix and optional region scope pass
"""
import hashlib
import hmac
import secrets
from datetime import datetime, timedelta
from dataclasses import dataclass, replace
from sqlalchemy.orm import Session, sessionmaker, joinedload
from app.models import SysUser, SysAuditLog, ForestRegion

PBKDF2_ITERATIONS = 100_000
MAX_FAILED_LOGINS = 5
LOCK_MINUTES = 15
SESSION_TIMEOUT_MINUTES = 30

# RBAC 权限矩阵（对应小组报告表 8-2；PUBLIC 仅限公开脱敏概览视图与本人反馈）
RBAC_MATRIX: dict[str, dict[str, set[str]]] = {
    "ADMIN": {
        "forest_region":          {"U"},
        "sys_user":               {"C", "R", "U"},
        "sys_role":               {"R"},
        "env_monitor_data":       {"R"},
        "alert_rule":             {"C", "R", "U", "D"},
        "alert_record":           {"R", "U"},
        "forestry_resource":      {"R"},
        "device_archive":         {"C", "R", "U", "D"},
        "device_status_data":     {"C", "R"},
        "device_maintenance":     {"R"},
        "alert_notification":    {"R", "U"},
        "public_feedback":        {"R", "U"},
        "generated_report":       {"C", "R"},
        "report_template":        {"C", "R", "U", "D"},
        "sys_audit_log":          {"R"},
        "v_stat_public_overview": {"R"},
    },
    "DATA_ADMIN": {
        "env_monitor_data":       {"C", "R", "U"},
        "alert_record":           {"R"},
        "forestry_resource":      {"C", "R", "U"},
        "resource_change_log":    {"R"},
        "device_archive":         {"R"},
        "generated_report":       {"C", "R", "U"},
        "report_template":        {"C", "R"},
        "v_stat_public_overview": {"R"},
    },
    "RANGER": {
        "env_monitor_data":       {"R"},
        "alert_record":           {"R", "U"},
        "alert_notification":    {"R", "U"},
        "forestry_resource":      {"R", "U"},
        "resource_change_log":    {"R"},
        "device_archive":         {"R"},
        "device_status_data":     {"R"},
        "device_maintenance":     {"C", "R"},
        "public_feedback":        {"R", "U"},
        "generated_report":       {"R"},
        "v_stat_public_overview": {"R"},
    },
    "PUBLIC": {
        "v_stat_public_overview": {"R"},
        "public_feedback":        {"C", "R"},
    },
    "SUPERVISOR": {
        "env_monitor_data":       {"R"},
        "alert_record":           {"R"},
        "alert_rule":             {"R"},
        "alert_notification":    {"R"},
        "forestry_resource":      {"R"},
        "resource_change_log":    {"R"},
        "device_archive":         {"R"},
        "device_status_data":     {"R"},
        "device_maintenance":     {"R"},
        "record_review":          {"C"},
        "report_template":        {"R"},
        "public_feedback":        {"R"},
        "generated_report":       {"R"},
        "sys_audit_log":          {"R"},
        "v_stat_public_overview": {"R"},
    },
    # Narrow versions of the five core business roles for separation of duties.
    "MONITOR_OPERATOR": {"env_monitor_data": {"C", "R", "U"}},
    "REPORT_OPERATOR": {"report_template": {"C", "R"}, "generated_report": {"C", "R", "U"}},
    "DEVICE_OPERATOR": {"device_archive": {"R"}, "device_status_data": {"C", "R"}},
    "RESOURCE_AUDITOR": {"forestry_resource": {"R"}, "resource_change_log": {"R"}},
    "PUBLIC_VIEWER": {"v_stat_public_overview": {"R"}},
}

# Each view's permissions are independent of its underlying tables.
VIEW_ACCESS = {
    "v_env_region_daily_avg": ({"ADMIN", "DATA_ADMIN", "RANGER", "SUPERVISOR", "MONITOR_OPERATOR"}, "region_id"),
    "v_env_abnormal_data": ({"DATA_ADMIN", "SUPERVISOR", "MONITOR_OPERATOR"}, None),
    "v_env_sensor_summary": ({"ADMIN", "RANGER", "SUPERVISOR", "DEVICE_OPERATOR"}, "region_name"),
    "v_alert_handle_sla": ({"ADMIN", "RANGER", "SUPERVISOR"}, "region_name"),
    "v_alert_pending_dispatch": ({"ADMIN", "RANGER", "SUPERVISOR"}, "region_id"),
    "v_alert_notify_tracking": ({"ADMIN", "SUPERVISOR"}, None),
    "v_res_region_summary": ({"ADMIN", "DATA_ADMIN", "RANGER", "SUPERVISOR", "RESOURCE_AUDITOR"}, "region_id"),
    "v_res_growth_distribution": ({"DATA_ADMIN", "SUPERVISOR", "RESOURCE_AUDITOR"}, None),
    "v_res_change_audit": ({"DATA_ADMIN", "RANGER", "SUPERVISOR", "RESOURCE_AUDITOR"}, "region_name"),
    "v_dev_health_monitor": ({"ADMIN", "RANGER", "SUPERVISOR", "DEVICE_OPERATOR"}, "region_name"),
    "v_dev_maintenance_cost": ({"ADMIN", "RANGER", "SUPERVISOR"}, "region_id"),
    "v_dev_warranty_alert": ({"ADMIN", "SUPERVISOR"}, None),
    "v_stat_public_overview": (set(RBAC_MATRIX) - {"MONITOR_OPERATOR", "DEVICE_OPERATOR"}, None),
    "v_stat_report_catalog": ({"ADMIN", "DATA_ADMIN", "RANGER", "SUPERVISOR", "REPORT_OPERATOR"}, None),
    "v_stat_region_kpi": ({"ADMIN", "SUPERVISOR"}, None),
}
for view, (roles, _) in VIEW_ACCESS.items():
    for role in roles:
        RBAC_MATRIX[role][view] = {"R"}


def hash_password(plain_password: str, salt_hex: str | None = None) -> tuple[str, str]:
    salt = salt_hex or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac(
        "sha256",
        plain_password.encode("utf-8"),
        bytes.fromhex(salt),
        PBKDF2_ITERATIONS,
    ).hex()
    return salt, digest


def verify_password(plain_password: str, salt_hex: str, expected_hash: str) -> bool:
    _, calc = hash_password(plain_password, salt_hex)
    return hmac.compare_digest(calc, expected_hash)


@dataclass
class UserSession:
    token: str
    user_id: int
    username: str
    role_code: str
    created_at: datetime
    last_active_at: datetime

    def is_expired(self, now: datetime | None = None) -> bool:
        ref = now or datetime.now()
        return (ref - self.last_active_at) >= timedelta(minutes=SESSION_TIMEOUT_MINUTES)

    def touch(self, now: datetime | None = None) -> None:
        self.last_active_at = now or datetime.now()


class AuthError(Exception):
    pass


class PermissionDeniedError(Exception):
    pass


class SecurityService:
    """Handles salted login, row-locked 5-strike lockout, >=30-min idle timeout, fresh-snapshot RBAC & row scope."""

    def __init__(self):
        self._sessions: dict[str, UserSession] = {}

    @staticmethod
    def _new_independent_session(db: Session) -> Session:
        """Open a fresh independent DB session so auth/audit reads latest committed state and never commits caller's tx."""
        factory = sessionmaker(bind=db.get_bind(), autocommit=False, autoflush=False)
        return factory()

    @classmethod
    def _write_independent_audit(
        cls,
        db: Session,
        user_id: int | None,
        action_type: str,
        target_table: str | None,
        target_pk: str | None,
        detail: str,
    ) -> None:
        with cls._new_independent_session(db) as audit_db:
            try:
                audit_db.add(SysAuditLog(
                    user_id=user_id,
                    action_type=action_type[:32],
                    target_table=target_table[:64] if target_table else None,
                    target_pk=target_pk[:64] if target_pk else None,
                    detail=detail[:500],
                ))
                audit_db.commit()
            except Exception:
                audit_db.rollback()
                raise

    def login(self, db: Session, username: str, password: str, now: datetime | None = None) -> UserSession:
        """Authenticate in an independent locked transaction so caller's uncommitted business session is never touched."""
        ref = now or datetime.now()
        safe_uname = (username or "")[:50]
        with self._new_independent_session(db) as auth_db:
            try:
                user = (
                    auth_db.query(SysUser)
                    .options(joinedload(SysUser.role))
                    .filter(SysUser.username == username)
                    .with_for_update()
                    .populate_existing()
                    .first()
                )
                if not user or not user.is_active:
                    auth_db.add(SysAuditLog(
                        user_id=user.user_id if user else None,
                        action_type="LOGIN_FAIL",
                        target_table="sys_user",
                        target_pk=safe_uname[:64],
                        detail=f"登录失败：未知或停用账号 [{safe_uname}]",
                    ))
                    auth_db.commit()
                    raise AuthError("用户名或密码错误")

                # Check lock status; reset stale counter once lock has expired
                if user.locked_until_at is not None:
                    if user.locked_until_at > ref:
                        remain = int((user.locked_until_at - ref).total_seconds() // 60) + 1
                        auth_db.add(SysAuditLog(
                            user_id=user.user_id,
                            action_type="LOCKED",
                            target_table="sys_user",
                            target_pk=str(user.user_id),
                            detail=f"账号 [{safe_uname}] 处于锁定期，拒绝登录尝试",
                        ))
                        auth_db.commit()
                        raise AuthError(f"账号已锁定，请在约 {remain} 分钟后重试")
                    else:
                        user.failed_login_count = 0
                        user.locked_until_at = None

                if not verify_password(password, user.password_salt, user.password_hash):
                    user.failed_login_count += 1
                    if user.failed_login_count >= MAX_FAILED_LOGINS:
                        user.locked_until_at = ref + timedelta(minutes=LOCK_MINUTES)
                        fail_cnt = user.failed_login_count
                        auth_db.add(SysAuditLog(
                            user_id=user.user_id,
                            action_type="LOCKED",
                            target_table="sys_user",
                            target_pk=str(user.user_id),
                            detail=f"账号 [{safe_uname}] 连续失败 {fail_cnt} 次，锁定 {LOCK_MINUTES} 分钟",
                        ))
                        auth_db.commit()
                        raise AuthError(f"连续密码错误 {MAX_FAILED_LOGINS} 次，账号已锁定 {LOCK_MINUTES} 分钟")

                    fail_cnt = user.failed_login_count
                    auth_db.add(SysAuditLog(
                        user_id=user.user_id,
                        action_type="LOGIN_FAIL",
                        target_table="sys_user",
                        target_pk=str(user.user_id),
                        detail=f"账号 [{safe_uname}] 密码校验失败（第 {fail_cnt} 次）",
                    ))
                    auth_db.commit()
                    raise AuthError("用户名或密码错误")

                # Success: reset lock counters atomically
                user.failed_login_count = 0
                user.locked_until_at = None
                user.last_login_at = ref
                uid = user.user_id
                uname = user.username
                role_code = user.role.role_code
                auth_db.add(SysAuditLog(
                    user_id=uid,
                    action_type="LOGIN_SUCCESS",
                    target_table="sys_user",
                    target_pk=str(uid),
                    detail=f"账号 [{uname}]（角色 {role_code}）登录成功",
                ))
                auth_db.commit()
            except AuthError:
                raise
            except Exception:
                auth_db.rollback()
                raise

        token = secrets.token_urlsafe(24)
        sess = UserSession(
            token=token,
            user_id=uid,
            username=uname,
            role_code=role_code,
            created_at=ref,
            last_active_at=ref,
        )
        self._sessions[token] = sess
        return replace(sess)

    def _get_active_session(self, token: str, now: datetime | None = None) -> UserSession:
        sess = self._sessions.get(token)
        if not sess:
            raise AuthError("会话不存在，请先登录")
        if sess.is_expired(now):
            self._sessions.pop(token, None)
            raise AuthError("会话满 30 分钟无操作已超时，请重新登录")
        return sess

    def validate_session(self, token: str, now: datetime | None = None) -> UserSession:
        sess = self._get_active_session(token, now)
        sess.touch(now)
        return replace(sess)

    def logout(self, token: str) -> None:
        self._sessions.pop(token, None)

    def revoke_user_sessions(self, user_id: int) -> None:
        for token, sess in list(self._sessions.items()):
            if sess.user_id == user_id:
                self.logout(token)

    def authorize(
        self,
        db: Session,
        token: str,
        target_object: str,
        action: str,
        now: datetime | None = None,
        region_id: str | None = None,
        *,
        region_ids: list[str] | None = None,
    ) -> UserSession:
        """
        Verify session timeout, live account active/role status, RBAC matrix, and optional RANGER region scope
        against a fresh committed snapshot. Touches session ONLY after ALL checks succeed.
        """
        sess = self._get_active_session(token, now)

        # Fresh independent read guarantees immediate revocation/reassignment visibility even if caller has open RR tx
        with self._new_independent_session(db) as check_db:
            live_user = (
                check_db.query(SysUser)
                .options(joinedload(SysUser.role))
                .filter(SysUser.user_id == sess.user_id)
                .first()
            )
            if not live_user or not live_user.is_active:
                self._sessions.pop(token, None)
                self._write_independent_audit(
                    db,
                    user_id=sess.user_id if live_user else None,
                    action_type="ACCESS_DENIED",
                    target_table=target_object,
                    target_pk=action,
                    detail=f"会话撤销：账号 [{sess.username}] 已被停用或不存在",
                )
                raise AuthError("账号已停用或不存在，会话已失效")

            live_role = live_user.role.role_code
            sess.role_code = live_role
            allowed = RBAC_MATRIX.get(live_role, {}).get(target_object, set())
            if action not in allowed:
                self._write_independent_audit(
                    db,
                    user_id=sess.user_id,
                    action_type="ACCESS_DENIED",
                    target_table=target_object,
                    target_pk=action,
                    detail=f"越权拦截：角色 {live_role} 尝试对 {target_object} 执行 {action}",
                )
                raise PermissionDeniedError(f"权限不足：角色 {live_role} 无权对 {target_object} 执行 {action} 操作")

            requested_regions = set(region_ids or ())
            if region_id is not None:
                requested_regions.add(region_id)
            if requested_regions and live_role == "RANGER":
                managed = {
                    row[0] for row in check_db.query(ForestRegion.region_id)
                    .filter(ForestRegion.region_id.in_(requested_regions),
                            ForestRegion.manager_user_id == sess.user_id).all()
                }
                denied_regions = requested_regions - managed
                if denied_regions:
                    denied_region = min(denied_regions)
                    self._write_independent_audit(
                        db,
                        user_id=sess.user_id,
                        action_type="ACCESS_DENIED",
                        target_table=target_object,
                        target_pk=denied_region,
                        detail=f"跨辖区越权拦截：护林员 [{sess.username}] 无权对区域 {denied_region} 执行 {action}",
                    )
                    raise PermissionDeniedError(f"权限不足：护林员 {sess.username} 无权操作非辖区区域 {denied_region}")

        # Touch session ONLY after both role matrix and region scope checks succeed
        sess.touch(now)
        return replace(sess)

    def get_managed_region_ids(self, db: Session, user_id: int) -> list[str]:
        with self._new_independent_session(db) as check_db:
            rows = (
                check_db.query(ForestRegion.region_id)
                .filter(ForestRegion.manager_user_id == user_id)
                .order_by(ForestRegion.region_id)
                .all()
            )
            return [r[0] for r in rows]

    def require_region_scope(
        self,
        db: Session,
        sess: UserSession,
        region_id: str,
        target_object: str,
        action: str,
    ) -> None:
        """Enforce horizontal row-level isolation for RANGER using fresh committed snapshot."""
        if sess.role_code != "RANGER":
            return
        with self._new_independent_session(db) as check_db:
            region = (
                check_db.query(ForestRegion)
                .filter(ForestRegion.region_id == region_id)
                .first()
            )
            if not region or region.manager_user_id != sess.user_id:
                self._write_independent_audit(
                    db,
                    user_id=sess.user_id,
                    action_type="ACCESS_DENIED",
                    target_table=target_object,
                    target_pk=region_id,
                    detail=f"跨辖区越权拦截：护林员 [{sess.username}] 无权对区域 {region_id} 执行 {action}",
                )
                raise PermissionDeniedError(f"权限不足：护林员 {sess.username} 无权操作非辖区区域 {region_id}")
