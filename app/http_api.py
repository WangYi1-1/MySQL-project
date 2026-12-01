"""Loopback API for telemetry uploads and authenticated report downloads."""
import argparse
import json
import logging
import re
from datetime import datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from wsgiref.simple_server import make_server

from sqlalchemy.exc import DBAPIError, IntegrityError, SQLAlchemyError

from app.config import SessionLocal
from app.dao import AuthorizedForestryService
from app.reports import ReportService
from app.security import AuthError, PermissionDeniedError, SecurityService


LOGGER = logging.getLogger(__name__)
MAX_BODY = 16 * 1024


def read_json(environ) -> dict:
    size = int(environ.get("CONTENT_LENGTH") or "0")
    if not 0 < size <= MAX_BODY:
        raise ValueError("请求须包含不超过 16 KB 的 JSON")
    value = json.loads(environ["wsgi.input"].read(size))
    if not isinstance(value, dict):
        raise ValueError("JSON 须为对象")
    return value


def local_collection_time(value: str) -> datetime:
    parsed = datetime.fromisoformat(value)
    if parsed.tzinfo is not None:
        return parsed.astimezone(timezone(timedelta(hours=8))).replace(tzinfo=None)
    return parsed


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

        method = environ["REQUEST_METHOD"]
        path = environ["PATH_INFO"]
        download = re.fullmatch(r"/reports/([1-9][0-9]{0,17})/download", path)
        try:
            with session_factory() as db:
                if method == "POST" and path == "/session":
                    payload = read_json(environ)
                    session = security.login(db, payload["username"], payload["password"])
                    return response("200 OK", {"token": session.token, "role": session.role_code})

                auth_header = environ.get("HTTP_AUTHORIZATION", "").split()
                if len(auth_header) != 2 or auth_header[0].lower() != "bearer":
                    raise AuthError("请使用登录后获得的 Bearer 会话令牌")
                token = auth_header[1]
                if method == "DELETE" and path == "/session":
                    security.logout(token)
                    return response("200 OK", {"logged_out": True})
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
                    metric = payload.get("metric_value")
                    if metric is not None:
                        metric = Decimal(str(metric))
                        if not metric.is_finite():
                            raise ValueError("监测值须为有限数字")
                    result = business.ingest_env_and_evaluate_alert(
                        db, token, payload["sensor_id"], local_collection_time(payload["collect_at"]),
                        payload["monitor_type"], metric, payload.get("image_path"),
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
                return response("404 Not Found", {"error": "接口不存在"})
        except AuthError as error:
            return response("401 Unauthorized", {"error": str(error)})
        except PermissionDeniedError as error:
            return response("403 Forbidden", {"error": str(error)})
        except FileNotFoundError as error:
            return response("404 Not Found", {"error": str(error)})
        except (KeyError, ValueError, AttributeError, TypeError, InvalidOperation):
            return response("400 Bad Request", {"error": "请求字段、时间或取值有误"})
        except IntegrityError:
            return response("422 Unprocessable Entity", {"error": "数据未通过完整性校验"})
        except DBAPIError as error:
            details = getattr(error.orig, "args", ())
            if details and details[0] in (1264, 1406, 1644, 3819):
                return response("422 Unprocessable Entity", {"error": "数据未通过完整性校验"})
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
    with make_server("127.0.0.1", args.port, create_app()) as server:
        print(f"智慧林草接口 http://127.0.0.1:{server.server_port}", flush=True)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
