"""Loopback HTTP API and Claude-inspired Web Console for Smart Forestry System."""
import argparse
import json
import logging
import re
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from socketserver import ThreadingMixIn
from urllib.parse import parse_qs
from wsgiref.simple_server import WSGIServer, make_server

from sqlalchemy.exc import DBAPIError, IntegrityError, SQLAlchemyError

from app.config import SessionLocal
from app.dao import AuthorizedForestryService, ForestryDAO
from app.models import (
    DeviceMaintenance, ForestRegion, Sensor, SysRole, SysUser,
)
from app.reports import ReportService
from app.security import (
    AuthError, PermissionDeniedError, RBAC_MATRIX, SecurityService, VIEW_ACCESS,
)


LOGGER = logging.getLogger(__name__)
MAX_BODY = 32 * 1024
WEB_DIR = Path(__file__).resolve().parent / "web"


class ThreadingWSGIServer(ThreadingMixIn, WSGIServer):
    daemon_threads = True


def read_json(environ) -> dict:
    size = int(environ.get("CONTENT_LENGTH") or "0")
    if not 0 < size <= MAX_BODY:
        raise ValueError("请求须包含不超过 32 KB 的 JSON")
    value = json.loads(environ["wsgi.input"].read(size))
    if not isinstance(value, dict):
        raise ValueError("JSON 须为对象")
    return value


def local_collection_time(value: str) -> datetime:
    parsed = datetime.fromisoformat(value)
    if parsed.tzinfo is not None:
        return parsed.astimezone(timezone(timedelta(hours=8))).replace(tzinfo=None)
    return parsed


def _parse_decimal(val, field: str = "数值") -> Decimal | None:
    if val is None or val == "":
        return None
    dec = Decimal(str(val))
    if not dec.is_finite():
        raise ValueError(f"{field} 须为有限数字")
    return dec


def _can(role_code: str, obj: str, action: str = "R") -> bool:
    return action in RBAC_MATRIX.get(role_code, {}).get(obj, set())


def _serialize_alert(a) -> dict:
    return {
        "alert_id": a.alert_id,
        "rule_id": a.rule_id,
        "region_id": a.region_id,
        "parent_alert_id": a.parent_alert_id,
        "upgrade_seq": a.upgrade_seq,
        "triggered_at": a.triggered_at,
        "dedup_window": a.dedup_window,
        "alert_content": a.alert_content,
        "handle_status": a.handle_status,
        "handler_user_id": a.handler_user_id,
        "handled_at": a.handled_at,
        "handle_result": a.handle_result,
    }


def _serialize_rule(r) -> dict:
    return {
        "rule_id": r.rule_id,
        "alert_type": r.alert_type,
        "monitor_type": r.monitor_type,
        "operator": r.operator,
        "threshold_value": r.threshold_value,
        "secondary_monitor_type": r.secondary_monitor_type,
        "secondary_operator": r.secondary_operator,
        "secondary_threshold_value": r.secondary_threshold_value,
        "condition_expr": r.condition_expr,
        "alert_level": r.alert_level,
        "response_limit_hours": r.response_limit_hours,
        "is_enabled": bool(r.is_enabled),
    }


def _serialize_resource(r) -> dict:
    return {
        "resource_id": r.resource_id,
        "resource_type": r.resource_type,
        "region_id": r.region_id,
        "species_name": r.species_name,
        "quantity_or_area": r.quantity_or_area,
        "measure_unit": r.measure_unit,
        "growth_stage": r.growth_stage,
        "planted_date": r.planted_date,
        "updated_at": r.updated_at,
    }


def _serialize_change(c) -> dict:
    return {
        "change_id": c.change_id,
        "resource_id": c.resource_id,
        "change_type": c.change_type,
        "before_value": c.before_value,
        "after_value": c.after_value,
        "before_stage": c.before_stage,
        "after_stage": c.after_stage,
        "change_reason": c.change_reason,
        "changed_at": c.changed_at,
        "operator_user_id": c.operator_user_id,
    }


def _serialize_device(d) -> dict:
    return {
        "device_id": d.device_id,
        "device_name": d.device_name,
        "device_type": d.device_type,
        "model_spec": d.model_spec,
        "purchased_date": d.purchased_date,
        "region_id": d.region_id,
        "installer_user_id": d.installer_user_id,
        "warranty_months": d.warranty_months,
        "is_mobile": bool(d.is_mobile),
        "current_status": d.current_status,
        "status_updated_at": d.status_updated_at,
    }


def _serialize_feedback(f) -> dict:
    return {
        "feedback_id": f.feedback_id,
        "reporter_user_id": f.reporter_user_id,
        "region_id": f.region_id,
        "feedback_type": f.feedback_type,
        "description": f.description,
        "submitted_at": f.submitted_at,
        "handle_status": f.handle_status,
        "reply_content": f.reply_content,
    }


def _serialize_template(t) -> dict:
    return {
        "template_id": t.template_id,
        "report_name": t.report_name,
        "stat_dimension": t.stat_dimension,
        "stat_metric": t.stat_metric,
        "generate_cycle": t.generate_cycle,
        "is_approved": bool(t.is_approved),
        "approver_user_id": t.approver_user_id,
        "created_at": t.created_at,
    }


def _serialize_audit(a) -> dict:
    return {
        "audit_id": a.audit_id,
        "user_id": a.user_id,
        "action_type": a.action_type,
        "target_table": a.target_table,
        "target_pk": a.target_pk,
        "detail": a.detail,
        "created_at": a.created_at,
    }


def _session_profile(db, security: SecurityService, sess) -> dict:
    user = db.get(SysUser, sess.user_id)
    role = db.query(SysRole).filter_by(role_code=sess.role_code).first()
    managed = security.get_managed_region_ids(db, sess.user_id) if sess.role_code == "RANGER" else []
    perms = {k: sorted(v) for k, v in RBAC_MATRIX.get(sess.role_code, {}).items()}
    return {
        "user_id": sess.user_id,
        "username": sess.username,
        "real_name": user.real_name if user else sess.username,
        "role": sess.role_code,
        "role_name": role.role_name if role else sess.role_code,
        "role_desc": role.description if role else "",
        "managed_regions": managed,
        "permissions": perms,
    }


def create_app(session_factory=SessionLocal, report_dir: Path | None = None):
    security = SecurityService()
    business = AuthorizedForestryService(security)
    reports = ReportService(security, report_dir)

    def app(environ, start_response):
        def response(status, payload, headers=None):
            data = payload if isinstance(payload, bytes) else json.dumps(
                payload, ensure_ascii=False, default=str
            ).encode("utf-8")
            start_response(status, [
                ("Cache-Control", "no-store"),
                ("X-Content-Type-Options", "nosniff"),
                ("Content-Length", str(len(data))),
                *(headers or [("Content-Type", "application/json; charset=utf-8")]),
            ])
            return [data]

        def static_file(filename: str, content_type: str):
            fpath = (WEB_DIR / filename).resolve()
            if fpath.parent != WEB_DIR.resolve() or not fpath.is_file():
                return response("404 Not Found", {"error": "页面资源不存在"})
            return response("200 OK", fpath.read_bytes(), [("Content-Type", content_type)])

        method = environ["REQUEST_METHOD"]
        path = environ["PATH_INFO"]
        qs = parse_qs(environ.get("QUERY_STRING", ""))

        # Static web UI assets (no auth required)
        if method == "GET" and path in ("/", "/index.html"):
            return static_file("index.html", "text/html; charset=utf-8")
        if method == "GET" and path == "/static/styles.css":
            return static_file("styles.css", "text/css; charset=utf-8")
        if method == "GET" and path == "/static/app.js":
            return static_file("app.js", "application/javascript; charset=utf-8")

        download = re.fullmatch(r"/reports/([1-9][0-9]{0,17})/download", path)
        correct_mon = re.fullmatch(r"/api/monitoring/([1-9][0-9]{0,17})/correct", path)
        handle_alert_m = re.fullmatch(r"/api/alerts/([1-9][0-9]{0,17})/handle", path)
        ack_notify_m = re.fullmatch(r"/api/notifications/([1-9][0-9]{0,17})/ack", path)
        update_res_m = re.fullmatch(r"/api/resources/([A-Za-z0-9_-]{1,32})/update", path)
        maint_dev_m = re.fullmatch(r"/api/devices/([A-Za-z0-9_-]{1,32})/maintenance", path)
        handle_fb_m = re.fullmatch(r"/api/feedback/([1-9][0-9]{0,17})/handle", path)
        approve_tpl_m = re.fullmatch(r"/api/reports/templates/([A-Za-z0-9_-]{1,32})/approve", path)
        publish_rep_m = re.fullmatch(r"/api/reports/([1-9][0-9]{0,17})/publish", path)
        view_m = re.fullmatch(r"/api/views/([a-z0-9_]{1,64})", path)

        try:
            with session_factory() as db:
                # ---- Auth: Login ----
                if method == "POST" and path == "/session":
                    payload = read_json(environ)
                    session = security.login(db, payload["username"], payload["password"])
                    profile = _session_profile(db, security, session)
                    return response("200 OK", {"token": session.token, **profile})

                auth_header = environ.get("HTTP_AUTHORIZATION", "").split()
                if len(auth_header) != 2 or auth_header[0].lower() != "bearer":
                    raise AuthError("请使用登录后获得的 Bearer 会话令牌")
                token = auth_header[1]

                if method == "DELETE" and path == "/session":
                    security.logout(token)
                    return response("200 OK", {"logged_out": True})

                # ---- Existing Core Endpoints (100% preserved for regressions) ----
                if method == "GET" and path == "/reports":
                    return response("200 OK", reports.list_reports(db, token))
                if method == "GET" and download:
                    name, data = reports.download(db, token, int(download[1]))
                    return response("200 OK", data, [
                        ("Content-Type", "text/csv; charset=utf-8"),
                        ("Content-Disposition", f'attachment; filename="{name}"'),
                    ])
                if method == "POST" and path == "/telemetry/monitor":
                    payload = read_json(environ)
                    metric = _parse_decimal(payload.get("metric_value"), "监测值")
                    result = business.ingest_env_and_evaluate_alert(
                        db, token, payload["sensor_id"], local_collection_time(payload["collect_at"]),
                        payload["monitor_type"], metric, payload.get("image_path") or None,
                        payload.get("data_status", "VALID"),
                    )
                    return response("200 OK", result)
                if method == "POST" and path == "/telemetry/device":
                    payload = read_json(environ)
                    for field in ("signal_strength", "battery_pct"):
                        if payload.get(field) is not None and type(payload[field]) is not int:
                            raise ValueError(f"{field} 必须为整数")
                    result = business.ingest_device_status(
                        db, token, payload["device_id"], local_collection_time(payload["collect_at"]),
                        payload["run_status"], signal_strength=payload["signal_strength"],
                        battery_pct=payload.get("battery_pct"),
                    )
                    return response("200 OK", result)
                if method == "POST" and path == "/telemetry/check-offline":
                    return response("200 OK", business.flag_missing_device_heartbeats(db, token))

                # ---- Web Console API Endpoints ----
                if method == "GET" and path == "/api/me":
                    sess = security.validate_session(token)
                    profile = _session_profile(db, security, sess)
                    regions = [
                        {"region_id": r.region_id, "region_name": r.region_name,
                         "region_type": r.region_type, "area_hectares": r.area_hectares,
                         "is_public_env": bool(r.is_public_env)}
                        for r in ForestryDAO.list_regions(db)
                    ]
                    sensors = []
                    if sess.role_code != "PUBLIC":
                        q_sen = db.query(Sensor).order_by(Sensor.sensor_id)
                        if sess.role_code == "RANGER":
                            q_sen = q_sen.filter(Sensor.region_id.in_(profile["managed_regions"] or ["__NONE__"]))
                        sensors = [
                            {"sensor_id": s.sensor_id, "device_id": s.device_id, "region_id": s.region_id,
                             "monitor_type": s.monitor_type, "comm_protocol": s.comm_protocol,
                             "is_enabled": bool(s.is_enabled)}
                            for s in q_sen.all()
                        ]
                    return response("200 OK", {"profile": profile, "regions": regions, "sensors": sensors})

                if method == "GET" and path == "/api/overview":
                    sess = security.validate_session(token)
                    role = sess.role_code
                    profile = _session_profile(db, security, sess)
                    data = {"profile": profile}
                    if _can(role, "v_stat_public_overview", "R"):
                        data["public_overview"] = business.list_public_overview(db, token)
                        data["public_env"] = business.list_public_environment(db, token)
                    if _can(role, "alert_record", "R"):
                        data["open_alerts"] = [_serialize_alert(a) for a in business.list_open_alerts(db, token)]
                    if _can(role, "env_monitor_data", "R"):
                        data["monitoring_latest"] = business.list_monitoring(db, token, latest=True, limit=20)
                    if _can(role, "forestry_resource", "R"):
                        data["resources"] = [_serialize_resource(r) for r in business.list_resources(db, token)]
                        data["resource_stats"] = business.resource_statistics(db, token)
                    if _can(role, "device_archive", "R"):
                        data["devices"] = [_serialize_device(d) for d in business.list_devices(db, token)]
                    if _can(role, "public_feedback", "R"):
                        data["feedback"] = [_serialize_feedback(f) for f in business.list_public_feedback(db, token)]
                    if _can(role, "generated_report", "R"):
                        data["reports"] = reports.list_reports(db, token)
                    if _can(role, "sys_audit_log", "R"):
                        data["recent_audits"] = [_serialize_audit(a) for a in business.list_audit(db, token, limit=12)]
                    return response("200 OK", data)

                # 1) Monitoring
                if method == "GET" and path == "/api/monitoring":
                    sess = security.validate_session(token)
                    role = sess.role_code
                    region_id = (qs.get("region_id") or [None])[0] or None
                    latest = (qs.get("latest") or ["0"])[0] == "1"
                    res = {"role": role}
                    if _can(role, "env_monitor_data", "R"):
                        res["records"] = business.list_monitoring(db, token, region_id=region_id, latest=latest, limit=120)
                    if _can(role, "v_env_abnormal_data", "R"):
                        res["issues"] = business.list_monitoring_issues(db, token)
                    if _can(role, "v_stat_public_overview", "R"):
                        res["public_env"] = business.list_public_environment(db, token)
                    return response("200 OK", res)

                if method == "POST" and correct_mon:
                    payload = read_json(environ)
                    result = business.correct_invalid_monitoring(
                        db, token, int(correct_mon[1]),
                        metric_value=_parse_decimal(payload.get("metric_value"), "更正数值"),
                        image_path=payload.get("image_path") or None,
                    )
                    return response("200 OK", result)

                # 2) Alerts
                if method == "GET" and path == "/api/alerts":
                    sess = security.validate_session(token)
                    role = sess.role_code
                    res = {}
                    if _can(role, "alert_record", "R"):
                        res["open_alerts"] = [_serialize_alert(a) for a in business.list_open_alerts(db, token)]
                    if _can(role, "alert_notification", "R"):
                        res["inbox"] = business.list_alert_inbox(db, token)
                    if _can(role, "alert_rule", "R"):
                        res["rules"] = [_serialize_rule(r) for r in business.list_alert_rules(db, token)]
                    return response("200 OK", res)

                if method == "POST" and handle_alert_m:
                    payload = read_json(environ)
                    result = business.handle_alert(
                        db, token, int(handle_alert_m[1]),
                        payload["status"], payload.get("result") or None,
                    )
                    return response("200 OK", result)

                if method == "POST" and ack_notify_m:
                    business.acknowledge_alert_notification(db, token, int(ack_notify_m[1]))
                    return response("200 OK", {"acknowledged": True})

                if method == "POST" and path == "/api/alert-rules":
                    payload = read_json(environ)
                    rule_id = payload.pop("rule_id")
                    create = bool(payload.pop("create", False))
                    if "threshold_value" in payload:
                        payload["threshold_value"] = _parse_decimal(payload["threshold_value"], "阈值")
                    if "secondary_threshold_value" in payload:
                        payload["secondary_threshold_value"] = _parse_decimal(
                            payload["secondary_threshold_value"], "第二阈值"
                        )
                    if "response_limit_hours" in payload:
                        payload["response_limit_hours"] = int(payload["response_limit_hours"])
                    if "is_enabled" in payload:
                        payload["is_enabled"] = int(bool(payload["is_enabled"]))
                    saved = business.save_alert_rule(db, token, rule_id, create=create, **payload)
                    return response("200 OK", {"rule_id": saved})

                # 3) Resources
                if method == "GET" and path == "/api/resources":
                    sess = security.validate_session(token)
                    role = sess.role_code
                    res = {}
                    if _can(role, "forestry_resource", "R"):
                        res["items"] = [_serialize_resource(r) for r in business.list_resources(db, token)]
                        res["stats"] = business.resource_statistics(db, token)
                    if _can(role, "resource_change_log", "R"):
                        res["changes"] = [_serialize_change(c) for c in business.list_resource_changes(db, token)]
                    return response("200 OK", res)

                if method == "POST" and path == "/api/resources":
                    payload = read_json(environ)
                    result = business.create_resource(
                        db, token,
                        resource_id=payload["resource_id"],
                        resource_type=payload["resource_type"],
                        region_id=payload["region_id"],
                        species_name=payload["species_name"],
                        quantity_or_area=_parse_decimal(payload["quantity_or_area"], "初始数量"),
                        growth_stage=payload["growth_stage"],
                        planted_date=date.fromisoformat(payload["planted_date"]),
                        change_reason=payload["change_reason"],
                    )
                    return response("200 OK", result)

                if method == "POST" and update_res_m:
                    payload = read_json(environ)
                    result = business.update_resource_with_audit(
                        db, token, update_res_m[1],
                        delta_amount=_parse_decimal(payload["delta_amount"], "变动增量"),
                        new_stage=payload["new_stage"],
                        change_type=payload["change_type"],
                        change_reason=payload["change_reason"],
                    )
                    return response("200 OK", result)

                # 4) Devices & Public Feedback
                if method == "GET" and path == "/api/devices":
                    sess = security.validate_session(token)
                    role = sess.role_code
                    res = {}
                    if _can(role, "device_archive", "R"):
                        res["devices"] = [_serialize_device(d) for d in business.list_devices(db, token)]
                    if _can(role, "device_status_data", "R"):
                        res["reminders"] = business.list_device_reminders(db, token)
                    if _can(role, "device_maintenance", "R"):
                        q_m = db.query(DeviceMaintenance).order_by(DeviceMaintenance.maintenance_id.desc())
                        if role == "RANGER":
                            managed = security.get_managed_region_ids(db, sess.user_id)
                            dev_ids = [d["device_id"] for d in res.get("devices", [])]
                            q_m = q_m.filter(DeviceMaintenance.device_id.in_(dev_ids or ["__NONE__"]))
                        res["maintenances"] = [
                            {"maintenance_id": m.maintenance_id, "device_id": m.device_id,
                             "maintenance_type": m.maintenance_type, "dispatched_at": m.dispatched_at,
                             "maintained_at": m.maintained_at, "before_status": m.before_status,
                             "after_status": m.after_status, "maintenance_cost": m.maintenance_cost,
                             "maintenance_content": m.maintenance_content,
                             "maintenance_result": m.maintenance_result}
                            for m in q_m.limit(50).all()
                        ]
                    return response("200 OK", res)

                if method == "POST" and maint_dev_m:
                    payload = read_json(environ)
                    result = business.complete_device_maintenance(
                        db, token, maint_dev_m[1],
                        maintenance_type=payload["maintenance_type"],
                        dispatched_at=local_collection_time(payload["dispatched_at"]),
                        maintained_at=local_collection_time(payload["maintained_at"]),
                        after_status=payload["after_status"],
                        maintenance_cost=_parse_decimal(payload["maintenance_cost"], "维护费用"),
                        maintenance_content=payload["maintenance_content"],
                        maintenance_result=payload["maintenance_result"],
                    )
                    return response("200 OK", result)

                if method == "GET" and path == "/api/feedback":
                    items = [_serialize_feedback(f) for f in business.list_public_feedback(db, token)]
                    return response("200 OK", {"items": items})

                if method == "POST" and path == "/api/feedback":
                    payload = read_json(environ)
                    result = business.submit_public_feedback(
                        db, token,
                        region_id=payload["region_id"],
                        feedback_type=payload["feedback_type"],
                        description=payload["description"],
                    )
                    return response("200 OK", result)

                if method == "POST" and handle_fb_m:
                    payload = read_json(environ)
                    business.handle_public_feedback(
                        db, token, int(handle_fb_m[1]), payload["status"], payload["reply"],
                    )
                    return response("200 OK", {"updated": True})

                # 5) Reports & 15 SQL Views
                if method == "GET" and path == "/api/reports/workspace":
                    sess = security.validate_session(token)
                    role = sess.role_code
                    res = {
                        "views": [
                            {"name": vname, "allowed": role in roles, "scoped": bool(scope_col and role == "RANGER")}
                            for vname, (roles, scope_col) in VIEW_ACCESS.items()
                        ]
                    }
                    if _can(role, "report_template", "R"):
                        res["templates"] = [_serialize_template(t) for t in reports.list_templates(db, token)]
                    if _can(role, "generated_report", "R"):
                        res["reports"] = reports.list_reports(db, token)
                    return response("200 OK", res)

                if method == "POST" and approve_tpl_m:
                    return response("200 OK", reports.approve_template(db, token, approve_tpl_m[1]))

                if method == "POST" and path == "/api/reports/generate":
                    payload = read_json(environ)
                    return response("200 OK", reports.generate(
                        db, token, payload["template_id"], payload["stat_period"],
                    ))

                if method == "POST" and publish_rep_m:
                    return response("200 OK", reports.publish(db, token, int(publish_rep_m[1])))

                if method == "GET" and view_m:
                    rows = business.list_business_view(db, token, view_m[1], limit=100)
                    return response("200 OK", {"view_name": view_m[1], "rows": rows})

                # 6) Security, Audit & Live Probe
                if method == "GET" and path == "/api/security/overview":
                    sess = security.validate_session(token)
                    role = sess.role_code
                    core_roles = ["ADMIN", "DATA_ADMIN", "RANGER", "PUBLIC", "SUPERVISOR"]
                    res = {
                        "role": role,
                        "rbac_matrix": {
                            r: {obj: sorted(acts) for obj, acts in RBAC_MATRIX[r].items() if not obj.startswith("v_")}
                            for r in core_roles
                        },
                    }
                    if _can(role, "sys_user", "R"):
                        res["users"] = business.list_users(db, token)
                    if _can(role, "sys_audit_log", "R"):
                        res["audits"] = [_serialize_audit(a) for a in business.list_audit(db, token, limit=40)]
                    return response("200 OK", res)

                if method == "POST" and path == "/api/security/supervision":
                    payload = read_json(environ)
                    audit_id = business.record_supervision(
                        db, token, payload["target"], int(payload["record_id"]),
                        bool(payload["accepted"]), payload["notes"],
                    )
                    return response("200 OK", {"audit_id": audit_id})

                if method == "POST" and path == "/api/security/probe":
                    payload = read_json(environ)
                    case = payload.get("case")
                    if case == "read_device_view":
                        rows = business.list_business_view(db, token, "v_dev_health_monitor", limit=5)
                        return response("200 OK", {"allowed": True, "summary": f"当前角色有权读取 v_dev_health_monitor（返回 {len(rows)} 行）"})
                    if case == "ranger_cross_region":
                        business.list_open_alerts(db, token, region_id="REG-F03")
                        return response("200 OK", {"allowed": True, "summary": "当前角色具有全域视角，允许查看 REG-F03 预警"})
                    if case == "dirty_humidity_150":
                        business.ingest_env_and_evaluate_alert(
                            db, token, "SEN-002", datetime.now(), "HUMIDITY", Decimal("150.00"),
                        )
                        return response("200 OK", {"allowed": True, "summary": "入库成功"})
                    raise ValueError("不支持的探针场景")

                return response("404 Not Found", {"error": "接口不存在"})
        except AuthError as error:
            return response("401 Unauthorized", {"error": str(error)})
        except PermissionDeniedError as error:
            return response("403 Forbidden", {"error": str(error)})
        except FileNotFoundError as error:
            return response("404 Not Found", {"error": str(error)})
        except (KeyError, ValueError, AttributeError, TypeError, InvalidOperation) as error:
            return response("400 Bad Request", {"error": str(error) or "请求字段、时间或取值有误"})
        except IntegrityError:
            return response("422 Unprocessable Entity", {"error": "数据未通过完整性校验（唯一键/外键约束）"})
        except DBAPIError as error:
            details = getattr(error.orig, "args", ())
            if details and details[0] in (1264, 1406, 1644, 3819):
                msg = str(details[1]) if len(details) > 1 else "数据未通过完整性校验"
                return response("422 Unprocessable Entity", {"error": f"MySQL 约束拦截 (Error {details[0]})：{msg}"})
            LOGGER.error("数据库操作失败")
            return response("503 Service Unavailable", {"error": "数据库暂不可用"})
        except SQLAlchemyError:
            LOGGER.error("数据库操作失败")
            return response("503 Service Unavailable", {"error": "数据库暂不可用"})

    return app


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--port", type=int, default=8765)
    args = parser.parse_args()
    with make_server("127.0.0.1", args.port, create_app(), server_class=ThreadingWSGIServer) as server:
        print(f"智慧林草系统 Web 控制台 http://127.0.0.1:{server.server_port}", flush=True)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
