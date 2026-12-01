"""Generate, publish, and download forestry statistics from saved templates."""

import argparse
import csv
import io
import re
import time
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from uuid import uuid4

from sqlalchemy import text
from sqlalchemy.orm import Session

from app.config import PROJECT_ROOT, SessionLocal
from app.models import GeneratedReport, ReportTemplate, SysAuditLog, SysUser
from app.security import PermissionDeniedError, SecurityService


@dataclass(frozen=True)
class Source:
    tables: str
    timestamp: str | None
    description: str


SOURCES = {
    "monitor": Source(
        "env_monitor_data d JOIN sensor s ON s.sensor_id=d.sensor_id "
        "JOIN forest_region r ON r.region_id=s.region_id",
        "d.collect_at", "监测样本",
    ),
    "alert": Source(
        "alert_record a JOIN alert_rule rule ON rule.rule_id=a.rule_id "
        "JOIN forest_region r ON r.region_id=a.region_id",
        "a.triggered_at", "预警记录与规则",
    ),
    "resource": Source(
        "forestry_resource f JOIN forest_region r ON r.region_id=f.region_id",
        None, "生成时的资源台账快照",
    ),
    "changes": Source(
        "resource_change_log ch JOIN forestry_resource f ON f.resource_id=ch.resource_id "
        "JOIN forest_region r ON r.region_id=f.region_id",
        "ch.changed_at", "资源变动记录",
    ),
    "status": Source(
        "device_status_data ds JOIN device_archive d ON d.device_id=ds.device_id "
        "JOIN forest_region r ON r.region_id=d.region_id",
        "ds.collect_at", "设备小时采样",
    ),
    "maintenance": Source(
        "device_maintenance m JOIN device_archive d ON d.device_id=m.device_id "
        "JOIN forest_region r ON r.region_id=d.region_id",
        "m.maintained_at", "设备维护记录",
    ),
}


@dataclass(frozen=True)
class Metric:
    source: str
    label: str
    value: str
    unit: str
    filter_sql: str = "1=1"


_ONTIME = "a.handle_status='CLOSED' AND TIMESTAMPDIFF(SECOND, a.triggered_at, a.handled_at) <= rule.response_limit_hours * 3600"
_VALID = "d.data_status='VALID' AND d.metric_value IS NOT NULL"
_GRASS = "r.region_type='GRASSLAND'"
_HIGH_FIRE = (
    "EXISTS (SELECT 1 FROM alert_record fire "
    "JOIN alert_rule frule ON frule.rule_id=fire.rule_id "
    "WHERE fire.region_id=r.region_id AND frule.alert_type='FIRE' "
    "AND frule.alert_level IN ('SEVERE','CRITICAL') "
    "AND fire.triggered_at>=:start_at AND fire.triggered_at<:end_at)"
)

METRICS = {
    "TEMP_AVG": Metric("monitor", "平均温度", "ROUND(AVG(d.metric_value),2)", "℃", f"{_VALID} AND d.monitor_type='TEMP'"),
    "HUM_AVG": Metric("monitor", "平均湿度", "ROUND(AVG(d.metric_value),2)", "%", f"{_VALID} AND d.monitor_type='HUMIDITY'"),
    "VALID_RATE": Metric("monitor", "已入库样本有效率", "ROUND(100*AVG(d.data_status='VALID'),2)", "%"),
    "ALERT_CNT": Metric("alert", "预警总数", "COUNT(*)", "条"),
    "ONTIME": Metric("alert", "按时结案率（占预警总数）", f"ROUND(100*AVG(CASE WHEN {_ONTIME} THEN 1 ELSE 0 END),2)", "%"),
    "CLOSE_AVG": Metric("alert", "已结案平均处理时间", "ROUND(AVG(TIMESTAMPDIFF(SECOND,a.triggered_at,a.handled_at))/3600,2)", "小时", "a.handle_status='CLOSED'"),
    "TREES": Metric("resource", "树木株数（当前快照）", "SUM(f.quantity_or_area)", "株", "f.resource_type='TREE'"),
    "GRASS": Metric("resource", "草地面积（当前快照）", "SUM(f.quantity_or_area)", "公顷", "f.resource_type='GRASSLAND'"),
    "CHANGES": Metric("changes", "资源变动次数", "COUNT(*)", "次"),
    "ONLINE": Metric("status", "设备在线采样率", "ROUND(100*AVG(ds.run_status<>'OFFLINE'),2)", "%"),
    "FAULTS": Metric("status", "故障采样次数", "SUM(ds.run_status='FAULT')", "次"),
    "OFF_HOURS": Metric("status", "离线采样时长（每样本一小时）", "SUM(ds.run_status='OFFLINE')", "设备小时"),
    "INSPECTS": Metric("maintenance", "巡检次数", "SUM(m.maintenance_type='INSPECT')", "次"),
    "REPAIRS": Metric("maintenance", "维修次数", "SUM(m.maintenance_type='REPAIR')", "次"),
    "COST": Metric("maintenance", "总运维费用", "SUM(m.maintenance_cost)", "元"),
    "FIRE_TEMP": Metric("monitor", "高火险区域最高温度", "MAX(d.metric_value)", "℃", f"{_VALID} AND d.monitor_type='TEMP' AND {_HIGH_FIRE}"),
    "FIRE_HUM": Metric("monitor", "高火险区域最低湿度", "MIN(d.metric_value)", "%", f"{_VALID} AND d.monitor_type='HUMIDITY' AND {_HIGH_FIRE}"),
    "FIRE_SMOKE": Metric("monitor", "高火险区域烟雾峰值", "MAX(d.metric_value)", "监测单位", f"{_VALID} AND d.monitor_type='SMOKE' AND {_HIGH_FIRE}"),
    "GRASS_HUM": Metric("monitor", "草地平均湿度", "ROUND(AVG(d.metric_value),2)", "%", f"{_VALID} AND d.monitor_type='HUMIDITY' AND {_GRASS}"),
    "DROUGHTS": Metric("alert", "旱情预警次数", "COUNT(*)", "次", "rule.alert_type='DROUGHT'"),
    "CLOSED": Metric("alert", "预警处置量", "SUM(a.handle_status='CLOSED')", "条"),
    "MAINT_CNT": Metric("maintenance", "设备维护量", "COUNT(*)", "次"),
}

# Compatibility with the textual metric definitions in the baseline templates.
LEGACY_METRICS = {
    "日均温度/日均湿度/有效率": ("TEMP_AVG", "HUM_AVG", "VALID_RATE"),
    "预警总数/按时结案率/平均耗时": ("ALERT_CNT", "ONTIME", "CLOSE_AVG"),
    "树木株数/草地公顷数/变动次数": ("TREES", "GRASS", "CHANGES"),
    "在线率/故障次数/离线时长": ("ONLINE", "FAULTS", "OFF_HOURS"),
    "巡检次数/维修次数/总运维费用": ("INSPECTS", "REPAIRS", "COST"),
    "最高温度/最低湿度/烟雾峰值": ("FIRE_TEMP", "FIRE_HUM", "FIRE_SMOKE"),
    "草地平均湿度/旱情预警次数": ("GRASS_HUM", "DROUGHTS"),
    "公开资源总量/景区环境质量": ("TREES", "GRASS", "TEMP_AVG", "HUM_AVG"),
    "预警处置量/设备维护量/达标率": ("CLOSED", "MAINT_CNT", "ONTIME"),
}
DIMENSIONS = {"REGION", "TIME", "TYPE"}
CYCLES = {"DAILY", "WEEKLY", "MONTHLY"}
REPORT_MANAGERS = {"ADMIN", "DATA_ADMIN", "REPORT_OPERATOR", "SUPERVISOR"}
FILE_NAME = re.compile(r"report-[a-f0-9]{32}\.csv\Z")


def _metric_codes(specification: str, dimension: str) -> tuple[str, ...]:
    codes = LEGACY_METRICS.get(specification)
    if codes is None:
        codes = tuple(part.strip().upper() for part in specification.split(","))
    if any(code not in METRICS for code in codes):
        raise ValueError("报表含不支持的统计指标，请从内置指标列表中选择")
    if len(codes) != len(set(codes)):
        raise ValueError("同一模板不能重复选择统计指标")
    if dimension == "TIME" and any(SOURCES[METRICS[code].source].timestamp is None for code in codes):
        raise ValueError("资源台账当前快照不支持按历史日期分组")
    return codes


def period_bounds(cycle: str, period: str) -> tuple[date, date]:
    if cycle == "DAILY" and re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", period):
        start = date.fromisoformat(period)
        return start, start + timedelta(days=1)
    if cycle == "WEEKLY" and re.fullmatch(r"[0-9]{4}-W[0-9]{2}", period):
        start = date.fromisocalendar(int(period[:4]), int(period[6:]), 1)
        return start, start + timedelta(days=7)
    if cycle == "MONTHLY" and re.fullmatch(r"[0-9]{4}-[0-9]{2}", period):
        year, month = map(int, period.split("-"))
        return date(year, month, 1), date(year + (month == 12), month % 12 + 1, 1)
    raise ValueError("周期格式无效，日报使用 YYYY-MM-DD，周报使用 YYYY-Www，月报使用 YYYY-MM")


def latest_completed_period(cycle: str, today: date) -> str:
    if cycle == "DAILY":
        return (today - timedelta(days=1)).isoformat()
    if cycle == "WEEKLY":
        iso = (today - timedelta(days=today.weekday() + 1)).isocalendar()
        return f"{iso.year:04d}-W{iso.week:02d}"
    if cycle == "MONTHLY":
        return (today.replace(day=1) - timedelta(days=1)).isoformat()[:7]
    raise ValueError("未知报表生成周期")


def _csv_cell(value):
    if isinstance(value, str) and value.lstrip().startswith(("=", "+", "-", "@")):
        return "'" + value
    return value


def _report_csv(db: Session, template: ReportTemplate, period: str) -> tuple[bytes, str]:
    dimension = template.stat_dimension
    codes = _metric_codes(template.stat_metric, dimension)
    start_at, end_at = period_bounds(template.generate_cycle, period)
    output = io.StringIO(newline="")
    writer = csv.writer(output)
    dimension_header = {"REGION": "region_id", "TIME": "stat_date", "TYPE": "region_type"}[dimension]
    writer.writerow([dimension_header, "分组名称", "统计指标", "指标值", "单位", "统计周期"])
    descriptions = []
    for code in codes:
        metric = METRICS[code]
        source = SOURCES[metric.source]
        if source.description not in descriptions:
            descriptions.append(source.description)
        if dimension == "REGION":
            group_key, group_name = "r.region_id", "r.region_name"
        elif dimension == "TYPE":
            group_key = group_name = "r.region_type"
        else:
            group_key = group_name = f"DATE({source.timestamp})"

        predicates = [metric.filter_sql]
        if source.timestamp is not None:
            predicates.append(f"{source.timestamp}>=:start_at AND {source.timestamp}<:end_at")
        statement = text(
            f"SELECT {group_key} AS group_key, {group_name} AS group_name, {metric.value} AS metric_value "
            f"FROM {source.tables} WHERE {' AND '.join(predicates)} "
            f"GROUP BY {group_key}, {group_name} ORDER BY group_key"
        )
        for key, name, value in db.execute(statement, {"start_at": start_at, "end_at": end_at}):
            writer.writerow([_csv_cell(key), _csv_cell(name), metric.label, value, metric.unit, period])
    return output.getvalue().encode("utf-8-sig"), "、".join(descriptions)


class ReportService:
    """Access-controlled operations used by the application and local scheduler."""

    def __init__(self, security: SecurityService, report_dir: Path | None = None):
        self.security = security
        self.report_dir = (report_dir or PROJECT_ROOT / "report_files").resolve()

    def _managed_file(self, file_path: str) -> Path | None:
        if not FILE_NAME.fullmatch(file_path):
            return None
        path = (self.report_dir / file_path).resolve()
        if path.parent != self.report_dir or not path.is_file():
            return None
        return path

    def list_templates(self, db: Session, token: str, now: datetime | None = None) -> list[ReportTemplate]:
        self.security.authorize(db, token, "report_template", "R", now=now)
        return db.query(ReportTemplate).order_by(ReportTemplate.template_id).all()

    def create_template(
        self, db: Session, token: str, template_id: str, report_name: str,
        stat_dimension: str, stat_metric: str, generate_cycle: str, now: datetime | None = None,
    ) -> dict:
        actor = self.security.authorize(db, token, "report_template", "C", now=now)
        template_id, report_name = template_id.strip(), report_name.strip()
        dimension, cycle = stat_dimension.strip().upper(), generate_cycle.strip().upper()
        if not template_id or not report_name or len(template_id) > 32 or len(report_name) > 100:
            raise ValueError("模板编号和报表名称必须填写，长度上限分别为 32 与 100")
        if dimension not in DIMENSIONS or cycle not in CYCLES:
            raise ValueError("无效的统计维度或生成周期")
        codes = ",".join(_metric_codes(stat_metric, dimension))
        if len(codes) > 64:
            raise ValueError("所选指标超过模板字段容量，请拆分为两份模板")
        try:
            db.add(ReportTemplate(template_id=template_id, report_name=report_name,
                                  stat_dimension=dimension, stat_metric=codes, generate_cycle=cycle))
            db.add(SysAuditLog(user_id=actor.user_id, action_type="REPORT_TEMPLATE_CREATE",
                               target_table="report_template", target_pk=template_id, detail="创建待审核报表模板"))
            db.commit()
        except Exception:
            db.rollback()
            raise
        return {"template_id": template_id, "is_approved": False}

    def approve_template(self, db: Session, token: str, template_id: str, now: datetime | None = None) -> dict:
        actor = self.security.authorize(db, token, "report_template", "U", now=now)
        try:
            template = db.get(ReportTemplate, template_id, with_for_update=True, populate_existing=True)
            if template is None:
                raise ValueError("统计报表模板不存在")
            _metric_codes(template.stat_metric, template.stat_dimension)
            if not template.is_approved:
                template.is_approved = 1
                template.approver_user_id = actor.user_id
                db.add(SysAuditLog(user_id=actor.user_id, action_type="REPORT_TEMPLATE_APPROVE",
                                   target_table="report_template", target_pk=template_id, detail="审核通过报表模板"))
            db.commit()
        except Exception:
            db.rollback()
            raise
        return {"template_id": template_id, "is_approved": True}

    def generate(
        self, db: Session, token: str, template_id: str, stat_period: str, now: datetime | None = None,
    ) -> dict:
        actor = self.security.authorize(db, token, "generated_report", "C", now=now)
        return self._generate(db, actor.user_id, template_id, stat_period, now or datetime.now())

    def _generate(
        self, db: Session, actor_id: int, template_id: str, stat_period: str, now: datetime,
    ) -> dict:
        file: Path | None = None
        try:
            template = db.get(ReportTemplate, template_id, with_for_update=True, populate_existing=True)
            if template is None or not template.is_approved:
                raise ValueError("只能依据已审核的报表模板生成报表")
            start_at, _ = period_bounds(template.generate_cycle, stat_period)
            if start_at > now.date():
                raise ValueError("统计周期尚未开始")
            report = (
                db.query(GeneratedReport).filter_by(template_id=template_id, stat_period=stat_period)
                .with_for_update().populate_existing().first()
            )
            if report and self._managed_file(report.file_path):
                result = {"report_id": report.report_id, "created": False, "published": report.published_at is not None}
                db.commit()
                return result

            content, description = _report_csv(db, template, stat_period)
            name = f"report-{uuid4().hex}.csv"
            self.report_dir.mkdir(parents=True, exist_ok=True)
            candidate = self.report_dir / name
            with candidate.open("xb") as output:
                file = candidate
                output.write(content)
            if report is None:
                report = GeneratedReport(template_id=template_id, stat_period=stat_period)
                db.add(report)
            report.file_path = name
            report.generator_user_id = actor_id
            report.generated_at = now
            report.published_at = None
            report.data_source_desc = description
            db.flush()
            result = {"report_id": report.report_id, "created": True, "published": False}
            db.add(SysAuditLog(user_id=actor_id, action_type="REPORT_GENERATE", target_table="generated_report",
                               target_pk=str(report.report_id), detail=f"生成报表 {template_id} / {stat_period}"))
            db.commit()
            return result
        except Exception:
            db.rollback()
            if file is not None:
                file.unlink(missing_ok=True)
            raise

    def publish(self, db: Session, token: str, report_id: int, now: datetime | None = None) -> dict:
        actor = self.security.authorize(db, token, "generated_report", "U", now=now)
        try:
            report = db.get(GeneratedReport, report_id, with_for_update=True, populate_existing=True)
            if report is None or self._managed_file(report.file_path) is None:
                raise FileNotFoundError("没有可发布的报表文件，请先生成")
            if report.published_at is None:
                report.published_at = now or datetime.now()
                db.add(SysAuditLog(user_id=actor.user_id, action_type="REPORT_PUBLISH", target_table="generated_report",
                                   target_pk=str(report_id), detail="发布统计报表"))
            published = report.published_at
            db.commit()
        except Exception:
            db.rollback()
            raise
        return {"report_id": report_id, "published_at": published}

    def list_reports(self, db: Session, token: str, now: datetime | None = None) -> list[dict]:
        actor = self.security.authorize(db, token, "generated_report", "R", now=now)
        query = db.query(GeneratedReport, ReportTemplate).join(ReportTemplate)
        if actor.role_code not in REPORT_MANAGERS:
            query = query.filter(GeneratedReport.published_at.is_not(None))
        if actor.role_code == "RANGER":
            if not self.security.get_managed_region_ids(db, actor.user_id):
                return []
            query = query.filter(ReportTemplate.stat_dimension == "REGION")
        return [{
            "report_id": report.report_id, "report_name": template.report_name,
            "template_id": template.template_id, "stat_period": report.stat_period,
            "generated_at": report.generated_at, "published_at": report.published_at,
            "stat_dimension": template.stat_dimension, "data_source_desc": report.data_source_desc,
            "has_file": self._managed_file(report.file_path) is not None,
        } for report, template in query.order_by(GeneratedReport.generated_at.desc(), GeneratedReport.report_id.desc())]

    def download(self, db: Session, token: str, report_id: int, now: datetime | None = None) -> tuple[str, bytes]:
        actor = self.security.authorize(db, token, "generated_report", "R", now=now)
        row = (
            db.query(GeneratedReport, ReportTemplate).join(ReportTemplate)
            .filter(GeneratedReport.report_id == report_id).first()
        )
        if row is None:
            raise FileNotFoundError("指定的报表不存在")
        report, template = row
        if report.published_at is None and actor.role_code not in REPORT_MANAGERS:
            raise PermissionDeniedError("只能下载已发布的报表")
        if actor.role_code == "RANGER" and template.stat_dimension != "REGION":
            raise PermissionDeniedError("护林员只能下载按辖区过滤的区域报表")
        file = self._managed_file(report.file_path)
        if file is None:
            raise FileNotFoundError("报表文件不存在，请由管理员重新生成")
        data = file.read_bytes()
        if actor.role_code == "RANGER":
            allowed = set(self.security.get_managed_region_ids(db, actor.user_id))
            rows = csv.reader(io.StringIO(data.decode("utf-8-sig")))
            header = next(rows, [])
            if not allowed or not header or header[0] != "region_id":
                raise PermissionDeniedError("无法按辖区过滤该报表")
            output = io.StringIO(newline="")
            writer = csv.writer(output)
            writer.writerow(header)
            writer.writerows(line for line in rows if line and line[0] in allowed)
            data = output.getvalue().encode("utf-8-sig")
        return f"forestry-report-{report_id}.csv", data

    def generate_due(self, db: Session, actor_id: int, now: datetime | None = None) -> list[dict]:
        """Trusted local job. Generate the latest completed daily, weekly, and monthly periods."""
        snapshot = now or datetime.now()
        actor = db.get(SysUser, actor_id)
        if actor is None or not actor.is_active or actor.role.role_code != "DATA_ADMIN":
            raise PermissionDeniedError("周期报表任务须由启用的数据管理员账户负责")
        templates = db.query(ReportTemplate.template_id, ReportTemplate.generate_cycle).filter_by(is_approved=1).all()
        db.rollback()
        results = []
        for template_id, cycle in templates:
            period = latest_completed_period(cycle, snapshot.date())
            try:
                result = self._generate(db, actor_id, template_id, period, snapshot)
            except (ValueError, OSError) as error:
                result = {"error": str(error)}
            results.append({"template_id": template_id, "stat_period": period, **result})
        return results


def main() -> int:
    parser = argparse.ArgumentParser(description="生成已审核模板的周期报表草稿")
    parser.add_argument("--operator-id", type=int, required=True, help="负责生成报表的启用数据管理员 ID")
    parser.add_argument("--watch", action="store_true", help="保持运行并每分钟检查一次")
    args = parser.parse_args()
    service = ReportService(SecurityService())
    try:
        while True:
            with SessionLocal() as db:
                results = service.generate_due(db, args.operator_id)
            for result in results:
                if result.get("created") or result.get("error") or not args.watch:
                    print(result, flush=True)
            if not args.watch:
                return int(any("error" in item for item in results))
            time.sleep(60)
    except KeyboardInterrupt:
        return 0


if __name__ == "__main__":
    raise SystemExit(main())
