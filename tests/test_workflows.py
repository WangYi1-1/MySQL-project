"""End-to-end regressions for the workflows missing from the initial submission."""
import io
import json
from datetime import date, datetime, timedelta
from decimal import Decimal
from secrets import token_urlsafe
from wsgiref.util import setup_testing_defaults

import pytest
from sqlalchemy import text
from sqlalchemy.exc import SQLAlchemyError

from app.dao import AuthorizedForestryService
from app.http_api import create_app
from app.models import AlertRecord, DeviceArchive, EnvMonitorData, ForestryResource
from app.reports import ReportService
from app.security import AuthError, PermissionDeniedError, SecurityService


def accounts(db, *names):
    security = SecurityService()
    service = AuthorizedForestryService(security)
    template = security.login(db, "admin_sys", "Forest@2026")
    password = token_urlsafe(18)
    tokens = {}
    for i, role in enumerate(names):
        username = f"qa_{names[0].lower()}_{role.lower()}_{token_urlsafe(4)}"
        service.create_user(
            db, template.token, username=username, real_name="隔离测试账号",
            phone=f"TEST-{token_urlsafe(8)}", password=password, role_code=role,
        )
        tokens[role] = security.login(db, username, password)
    return security, service, tokens


def login_fixture_account(security, service, db, admin, username, now=None):
    password = token_urlsafe(18)
    user_id = db.execute(text("SELECT user_id FROM sys_user WHERE username=:name"), {"name": username}).scalar_one()
    service.update_user(db, admin, user_id, password=password)
    return security.login(db, username, password, now=now).token, password


def test_01_compound_alert_and_recipient_inbox(db):
    security = SecurityService()
    service = AuthorizedForestryService(security)
    admin = security.login(db, "admin_sys", "Forest@2026").token
    ranger, _ = login_fixture_account(security, service, db, admin, "ranger_chen")
    outsider, _ = login_fixture_account(security, service, db, admin, "ranger_wang")
    data_admin, _ = login_fixture_account(security, service, db, admin, "data_zhan")
    service.save_alert_rule(
        db, admin, "QA_COMPOUND", create=True, alert_type="FIRE", monitor_type="TEMP",
        operator=">=", threshold_value=Decimal("38.00"), secondary_monitor_type="HUMIDITY",
        secondary_operator="<=", secondary_threshold_value=Decimal("20.00"),
        condition_expr="高温且低湿", alert_level="MODERATE", response_limit_hours=4,
    )
    minute = datetime.now().replace(second=0, microsecond=0) - timedelta(hours=4)
    first = service.ingest_env_and_evaluate_alert(
        db, data_admin, "SEN-001", minute + timedelta(seconds=12), "TEMP", Decimal("40")
    )
    assert db.get(EnvMonitorData, first["data_id"]).collect_at == minute
    assert db.query(AlertRecord).filter_by(rule_id="QA_COMPOUND").count() == 0
    second = service.ingest_env_and_evaluate_alert(
        db, data_admin, "SEN-002", minute + timedelta(seconds=55), "HUMIDITY", Decimal("18")
    )
    alert = db.query(AlertRecord).filter_by(rule_id="QA_COMPOUND").one()
    alert_id = alert.alert_id
    item = next(row for row in service.list_alert_inbox(db, ranger) if row["alert_id"] == alert_id)
    assert (item["notify_channel"], item["receive_status"]) == ("SYSTEM_MSG", "DELIVERED")
    with pytest.raises(PermissionDeniedError):
        service.acknowledge_alert_notification(db, outsider, item["notify_id"])
    service.acknowledge_alert_notification(db, ranger, item["notify_id"])
    assert next(row for row in service.list_alert_inbox(db, ranger) if row["alert_id"] == alert_id)["receive_status"] == "READ"
    service.handle_alert(db, ranger, alert_id, "PROCESSING")
    assert service.handle_alert(db, ranger, alert_id, "CLOSED", "已巡查并排除火险")["handle_status"] == "CLOSED"
    repeat = service.ingest_env_and_evaluate_alert(
        db, data_admin, "SEN-002", minute, "HUMIDITY", Decimal("18")
    )
    assert repeat == {"data_id": second["data_id"], "alerts_created": 0}
    invalid = service.ingest_env_and_evaluate_alert(
        db, data_admin, "SEN-002", minute + timedelta(minutes=1), "HUMIDITY",
        Decimal("150"), data_status="INVALID",
    )
    assert invalid["discarded"] and invalid["data_id"] is None
    assert service.list_monitoring_issues(db, data_admin)["events"]
    assert all(row["region_id"] == "REG-F01" for row in service.list_monitoring(db, ranger, "REG-F01", latest=True))
    with pytest.raises(PermissionDeniedError):
        service.list_monitoring(db, ranger, "REG-F03")


def test_02_hourly_fault_reminder_and_resume(db):
    security = SecurityService()
    service = AuthorizedForestryService(security)
    now = datetime.now().replace(minute=25, second=0, microsecond=0)
    admin = security.login(db, "admin_sys", "Forest@2026").token
    ranger, _ = login_fixture_account(security, service, db, admin, "ranger_chen", now)
    service.save_device(
        db, admin, "QA_DEVICE", create=True, device_name="测试设备", device_type="ALARM",
        model_spec="QA-A1", purchased_date=date(2026, 11, 1), region_id="REG-F01",
        installer_user_id=5, warranty_months=12, is_mobile=0,
    )
    sample = now - timedelta(hours=3)
    with pytest.raises(ValueError, match="电量"):
        service.ingest_device_status(db, admin, "QA_DEVICE", sample, "FAULT",
                                     signal_strength=-70, battery_pct=50, now=now)
    service.ingest_device_status(db, admin, "QA_DEVICE", sample, "FAULT",
                                 signal_strength=-70, now=now)
    assert service.ingest_device_status(db, admin, "QA_DEVICE", sample, "FAULT",
                                        signal_strength=-70, now=now)["duplicate"]
    assert any("QA_DEVICE" in row["detail"] for row in service.list_device_reminders(db, ranger, now))
    assert "QA_DEVICE" in service.flag_missing_device_heartbeats(db, admin, now)
    assert db.get(DeviceArchive, "QA_DEVICE", populate_existing=True).current_status == "OFFLINE"
    service.ingest_device_status(db, admin, "QA_DEVICE", now, "NORMAL",
                                 signal_strength=-55, now=now)
    assert db.get(DeviceArchive, "QA_DEVICE", populate_existing=True).current_status == "NORMAL"


def test_03_batch_rollback_append_only_and_supervisor_review(db):
    security, service, roles = accounts(db, "DATA_ADMIN", "SUPERVISOR")
    writer = roles["DATA_ADMIN"].token
    auditor = roles["SUPERVISOR"].token
    first = service.create_resource(db, writer, "QA_TREE", "TREE", "REG-F01",
                                    "示范树种", Decimal("5"), "SEEDLING", date(2026, 1, 1), "试验建档")
    service.create_resource(db, writer, "QA_GRASS", "GRASSLAND", "REG-F01",
                            "示范草种", Decimal("1.00"), "SEEDLING", date(2026, 1, 1), "试验建档")
    changes = [
        {"resource_id": "QA_TREE", "delta_amount": Decimal("2"), "new_stage": "GROWING",
         "change_type": "ADD", "change_reason": "补植"},
        {"resource_id": "QA_GRASS", "delta_amount": Decimal("-2.00"), "new_stage": "SEEDLING",
         "change_type": "REDUCE", "change_reason": "面积调整"},
    ]
    with pytest.raises(ValueError):
        service.bulk_update_resources_with_audit(db, writer, changes)
    assert db.get(ForestryResource, "QA_TREE").quantity_or_area == Decimal("5")
    changes[1]["delta_amount"] = Decimal("-0.50")
    result = service.bulk_update_resources_with_audit(db, writer, changes)
    assert len(result) == 2
    history = service.list_resource_changes(db, auditor, "QA_TREE")
    assert [(line.before_stage, line.after_stage) for line in history][:1] == [("SEEDLING", "GROWING")]
    change_id = first["change_id"]
    with pytest.raises(SQLAlchemyError, match="只允许追加"):
        db.execute(text("UPDATE resource_change_log SET change_reason='改写' WHERE change_id=:id"), {"id": change_id})
    db.rollback()
    review_id = service.record_supervision(db, auditor, "resource_change_log", change_id, True, "对照台账确认")
    assert service.list_audit(db, auditor, action="SUPERVISION_REVIEW")[0].audit_id == review_id


def test_04_role_views_and_account_changes(db):
    security, service, roles = accounts(db, "PUBLIC", "ADMIN")
    public, admin = roles["PUBLIC"], roles["ADMIN"]
    assert service.list_public_environment(db, public.token)
    assert all(set(row) == {"region_name", "stat_date", "monitor_type", "avg_value"}
               for row in service.list_public_environment(db, public.token))
    with pytest.raises(PermissionDeniedError):
        service.list_business_view(db, public.token, "v_dev_health_monitor")
    new_item = service.submit_public_feedback(db, public.token, "REG-F01", "OTHER", "隔离验证")
    feedback_id = new_item["feedback_id"]
    service.handle_public_feedback(db, admin.token, feedback_id, "VERIFIED", "已核实")
    service.handle_public_feedback(db, admin.token, feedback_id, "RESOLVED", "已完成")
    assert service.list_public_feedback(db, public.token)[0].handle_status == "RESOLVED"
    service.update_user(db, admin.token, public.user_id, role_code="PUBLIC_VIEWER")
    with pytest.raises(PermissionDeniedError):
        service.submit_public_feedback(db, public.token, "REG-F01", "OTHER", "只读访客不允许写入")
    service.update_user(db, admin.token, public.user_id, active=False)
    with pytest.raises(AuthError):
        service.list_public_overview(db, public.token)


def _request(app, method, path, payload=None, token=None):
    body = json.dumps(payload or {}).encode() if payload is not None else b""
    environ = {}
    setup_testing_defaults(environ)
    environ.update(REQUEST_METHOD=method, PATH_INFO=path, CONTENT_LENGTH=str(len(body)))
    environ["wsgi.input"] = io.BytesIO(body)
    if token:
        environ["HTTP_AUTHORIZATION"] = f"Bearer {token}"
    result = {}

    def start(status, headers):
        result.update(status=status, headers=dict(headers))

    return result, b"".join(app(environ, start))


def test_05_report_generation_publication_and_http_download(db, test_session_factory, tmp_path):
    security = SecurityService()
    reports = ReportService(security, tmp_path)
    admin = security.login(db, "admin_sys", "Forest@2026").token
    service = AuthorizedForestryService(security)
    writer, writer_password = login_fixture_account(security, service, db, admin, "data_zhan")
    ranger, ranger_password = login_fixture_account(security, service, db, admin, "ranger_chen")
    reports.create_template(db, writer, "QA_REPORT", "验收用区域监测日报", "REGION", "TEMP_AVG", "DAILY")
    with pytest.raises(ValueError, match="已审核"):
        reports.generate(db, writer, "QA_REPORT", "2026-11-20")
    reports.approve_template(db, admin, "QA_REPORT")
    result = reports.generate(db, writer, "QA_REPORT", "2026-11-20")
    report_id = result["report_id"]
    assert result["created"]
    assert not reports.generate(db, writer, "QA_REPORT", "2026-11-20")["created"]
    with pytest.raises(PermissionDeniedError):
        reports.download(db, ranger, report_id)
    reports.publish(db, writer, report_id)
    app = create_app(test_session_factory, tmp_path)
    path = f"/reports/{report_id}/download"
    assert _request(app, "GET", path)[0]["status"].startswith("401")
    login, body = _request(app, "POST", "/session", {"username": "ranger_chen", "password": ranger_password})
    assert login["status"].startswith("200")
    response, csv_content = _request(app, "GET", path, token=json.loads(body)["token"])
    assert response["status"].startswith("200")
    assert response["headers"]["Content-Disposition"].startswith("attachment;")
    csv_text = csv_content.decode("utf-8-sig")
    assert csv_text.startswith("region_id,") and "REG-F01" in csv_text and "27.25" in csv_text
    assert "REG-F03" not in csv_text
    due = reports.generate_due(db, 3, datetime(2026, 11, 28, 0, 15))
    assert len(due) >= 9 and not any("error" in item for item in due)
    assert not any(item["created"] for item in reports.generate_due(db, 3, datetime(2026, 11, 28, 0, 30)))
    with pytest.raises(SQLAlchemyError, match="禁止单独删除"):
        db.execute(text("DELETE FROM generated_report WHERE report_id=:id"), {"id": report_id})
    db.rollback()

    _, body = _request(app, "POST", "/session", {"username": "data_zhan", "password": writer_password})
    token = json.loads(body)["token"]
    reading = {"sensor_id": "SEN-002", "collect_at": "2026-11-29T10:01:55+08:00",
               "monitor_type": "HUMIDITY", "metric_value": "150"}
    assert _request(app, "POST", "/telemetry/monitor", reading, token)[0]["status"].startswith("422")
    reading["metric_value"] = "50"
    response, body = _request(app, "POST", "/telemetry/monitor", reading, token)
    assert response["status"].startswith("200")
    assert db.get(EnvMonitorData, json.loads(body)["data_id"]).collect_at == datetime(2026, 11, 29, 10, 1)
