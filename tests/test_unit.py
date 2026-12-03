# -*- coding: utf-8 -*-
"""
Pure-Python Unit Tests for Smart Forestry System (ZERO database connections required).
Validates core cryptographic, RBAC, scheduling, precision, CSV-sanitization, and ORM metadata invariants
independently of MySQL so unit tests and isolated MySQL integration tests form a two-tier test pyramid.
"""
from datetime import date, datetime, timedelta
from decimal import Decimal
from types import SimpleNamespace
import pytest
from sqlalchemy.exc import IntegrityError

from app.dao import _is_mysql_dup_key, _quantize_2dp
from app.models import Base
from app.reports import _csv_cell, _metric_codes, latest_completed_period, period_bounds
from app.security import (
    RBAC_MATRIX,
    SESSION_TIMEOUT_MINUTES,
    VIEW_ACCESS,
    UserSession,
    hash_password,
    verify_password,
)


def test_u01_pbkdf2_password_hashing_and_verification():
    """Unit 1: Salted PBKDF2-HMAC-SHA256 hashing produces unique salts and constant-time verification."""
    salt1, hash1 = hash_password("Forest@2026")
    salt2, hash2 = hash_password("Forest@2026")
    assert len(salt1) == 32 and len(hash1) == 64
    assert salt1 != salt2 and hash1 != hash2
    assert verify_password("Forest@2026", salt1, hash1) is True
    assert verify_password("WrongPass!", salt1, hash1) is False
    assert verify_password("", salt1, hash1) is False
    assert verify_password("Forest@2026", salt2, hash1) is False


def test_u02_session_timeout_boundary():
    """Unit 2: Idle session expires strictly at >= 30 minutes and refreshes on touch()."""
    t0 = datetime(2026, 12, 3, 10, 0, 0)
    sess = UserSession(
        token="tok-unit", user_id=1, username="admin_zhu", role_code="ADMIN",
        created_at=t0, last_active_at=t0,
    )
    assert sess.is_expired(t0 + timedelta(minutes=SESSION_TIMEOUT_MINUTES - 1, seconds=59)) is False
    assert sess.is_expired(t0 + timedelta(minutes=SESSION_TIMEOUT_MINUTES)) is True
    sess.touch(t0 + timedelta(minutes=20))
    assert sess.is_expired(t0 + timedelta(minutes=49, seconds=59)) is False
    assert sess.is_expired(t0 + timedelta(minutes=50)) is True


def test_u03_rbac_matrix_and_view_least_privilege():
    """Unit 3: RBAC matrix enforces least privilege for PUBLIC/SUPERVISOR and covers all 15 SQL views."""
    assert len(VIEW_ACCESS) == 15
    # PUBLIC must only access public overview view and own feedback
    pub = RBAC_MATRIX["PUBLIC"]
    assert pub["v_stat_public_overview"] == {"R"}
    assert pub["public_feedback"] == {"C", "R"}
    for forbidden in ("sys_audit_log", "sys_user", "device_archive", "env_monitor_data", "v_env_sensor_summary"):
        assert forbidden not in pub
    # SUPERVISOR must never have write/delete permissions on core business tables
    sup = RBAC_MATRIX["SUPERVISOR"]
    for tbl in ("env_monitor_data", "alert_record", "forestry_resource", "device_archive", "generated_report"):
        assert sup[tbl] == {"R"}


def test_u04_report_periods_metrics_and_csv_injection_guard():
    """Unit 4: Report period boundaries (including year rollover), metric validation, and CSV formula guard."""
    assert period_bounds("DAILY", "2026-12-31") == (date(2026, 12, 31), date(2027, 1, 1))
    assert period_bounds("WEEKLY", "2026-W01") == (date(2025, 12, 29), date(2026, 1, 5))
    assert period_bounds("MONTHLY", "2026-12") == (date(2026, 12, 1), date(2027, 1, 1))
    with pytest.raises(ValueError):
        period_bounds("MONTHLY", "2026/12")

    assert latest_completed_period("DAILY", date(2026, 1, 1)) == "2025-12-31"
    assert latest_completed_period("MONTHLY", date(2026, 1, 1)) == "2025-12"
    assert latest_completed_period("WEEKLY", date(2026, 12, 3)) == "2026-W48"
    with pytest.raises(ValueError):
        latest_completed_period("YEARLY", date(2026, 12, 3))

    assert _metric_codes("TEMP_AVG, HUM_AVG", "REGION") == ("TEMP_AVG", "HUM_AVG")
    with pytest.raises(ValueError):
        _metric_codes("TEMP_AVG, TEMP_AVG", "REGION")
    with pytest.raises(ValueError):
        _metric_codes("TREES", "TIME")  # snapshot resource cannot group by historical date

    assert _csv_cell("=CMD|' /C calc'!A0") == "'=CMD|' /C calc'!A0"
    assert _csv_cell("  +SUM(A1:A2)") == "'  +SUM(A1:A2)"
    assert _csv_cell("-100") == "'-100"
    assert _csv_cell("@malicious") == "'@malicious"
    assert _csv_cell("正常林区名称") == "正常林区名称"


def test_u05_dao_precision_and_mysql_error_helpers():
    """Unit 5: DAO 2dp HALF_UP quantization and exact MySQL 1062 duplicate-key classification."""
    assert _quantize_2dp(None) is None
    assert _quantize_2dp(Decimal("42.555")) == Decimal("42.56")
    assert _quantize_2dp(Decimal("18.1")) == Decimal("18.10")

    dup_err = IntegrityError("INSERT ...", {}, SimpleNamespace(args=(1062, "Duplicate entry")))
    fk_err = IntegrityError("INSERT ...", {}, SimpleNamespace(args=(1452, "Cannot add or update child row")))
    empty_err = IntegrityError("INSERT ...", {}, SimpleNamespace(args=()))
    assert _is_mysql_dup_key(dup_err) is True
    assert _is_mysql_dup_key(fk_err) is False
    assert _is_mysql_dup_key(empty_err) is False


def test_u06_orm_metadata_18_tables_158_columns_contract():
    """Unit 6: In-memory SQLAlchemy ORM metadata aligns with 18 base tables, 158 columns, and key constraints."""
    tables = Base.metadata.tables
    assert len(tables) == 18
    total_cols = sum(len(t.columns) for t in tables.values())
    assert total_cols == 158
    # Verify key unique constraints & 1:1 sensor->device_archive specialization FK in ORM metadata
    env_uqs = {c.name for c in tables["env_monitor_data"].constraints if getattr(c, "name", None)}
    alert_uqs = {c.name for c in tables["alert_record"].constraints if getattr(c, "name", None)}
    rep_uqs = {c.name for c in tables["generated_report"].constraints if getattr(c, "name", None)}
    assert "uk_env_sensor_time" in env_uqs
    assert "uk_alert_dedup" in alert_uqs
    assert "uk_report_tpl_period" in rep_uqs
    sensor_dev_col = tables["sensor"].c["device_id"]
    assert sensor_dev_col.unique is True
    assert any(fk.column.table.name == "device_archive" for fk in sensor_dev_col.foreign_keys)
