# -*- coding: utf-8 -*-
"""
SQLAlchemy 2.x ORM Entity Models for Smart Forestry System (18 Tables).
Note: Authoritative schema DDL (including CHECK constraints, FK cascades, indexes, views,
stored procedures, and triggers) lives in sql/01_schema.sql and sql/02_index_view.sql.
"""
from datetime import datetime, date
from decimal import Decimal
from sqlalchemy import (
    BigInteger, Integer, SmallInteger, String, DateTime, Date,
    Numeric, ForeignKey, UniqueConstraint, text
)
from sqlalchemy.orm import Mapped, mapped_column, relationship
from app.config import Base


class SysRole(Base):
    __tablename__ = "sys_role"
    role_id: Mapped[int] = mapped_column(BigInteger, primary_key=True, autoincrement=True)
    role_code: Mapped[str] = mapped_column(String(32), nullable=False, unique=True)
    role_name: Mapped[str] = mapped_column(String(50), nullable=False, unique=True)
    description: Mapped[str | None] = mapped_column(String(200))
    created_at: Mapped[datetime] = mapped_column(DateTime, nullable=False, server_default=text("CURRENT_TIMESTAMP"))


class SysUser(Base):
    __tablename__ = "sys_user"
    user_id: Mapped[int] = mapped_column(BigInteger, primary_key=True, autoincrement=True)
    username: Mapped[str] = mapped_column(String(50), nullable=False, unique=True)
    real_name: Mapped[str] = mapped_column(String(50), nullable=False)
    phone: Mapped[str] = mapped_column(String(20), nullable=False, unique=True)
    email: Mapped[str | None] = mapped_column(String(100))
    password_salt: Mapped[str] = mapped_column(String(64), nullable=False)
    password_hash: Mapped[str] = mapped_column(String(128), nullable=False)
    role_id: Mapped[int] = mapped_column(BigInteger, ForeignKey("sys_role.role_id"), nullable=False)
    failed_login_count: Mapped[int] = mapped_column(Integer, nullable=False, default=0, server_default=text("0"))
    locked_until_at: Mapped[datetime | None] = mapped_column(DateTime)
    is_active: Mapped[int] = mapped_column(SmallInteger, nullable=False, default=1, server_default=text("1"))
    last_login_at: Mapped[datetime | None] = mapped_column(DateTime)
    created_at: Mapped[datetime] = mapped_column(DateTime, nullable=False, server_default=text("CURRENT_TIMESTAMP"))

    role: Mapped["SysRole"] = relationship("SysRole")


class SysAuditLog(Base):
    __tablename__ = "sys_audit_log"
    audit_id: Mapped[int] = mapped_column(BigInteger, primary_key=True, autoincrement=True)
    user_id: Mapped[int | None] = mapped_column(BigInteger, ForeignKey("sys_user.user_id"))
    action_type: Mapped[str] = mapped_column(String(32), nullable=False)
    target_table: Mapped[str | None] = mapped_column(String(64))
    target_pk: Mapped[str | None] = mapped_column(String(64))
    detail: Mapped[str] = mapped_column(String(500), nullable=False)
    created_at: Mapped[datetime] = mapped_column(DateTime, nullable=False, server_default=text("CURRENT_TIMESTAMP"))


class ForestRegion(Base):
    __tablename__ = "forest_region"
    region_id: Mapped[str] = mapped_column(String(32), primary_key=True)
    region_name: Mapped[str] = mapped_column(String(100), nullable=False, unique=True)
    region_type: Mapped[str] = mapped_column(String(16), nullable=False)
    longitude: Mapped[Decimal] = mapped_column(Numeric(10, 6), nullable=False)
    latitude: Mapped[Decimal] = mapped_column(Numeric(10, 6), nullable=False)
    area_hectares: Mapped[Decimal] = mapped_column(Numeric(10, 2), nullable=False)
    manager_user_id: Mapped[int] = mapped_column(BigInteger, ForeignKey("sys_user.user_id"), nullable=False)
    is_public_env: Mapped[int] = mapped_column(SmallInteger, nullable=False, server_default=text("0"))
    created_at: Mapped[datetime] = mapped_column(DateTime, nullable=False, server_default=text("CURRENT_TIMESTAMP"))


class RegionManagerTenure(Base):
    __tablename__ = "region_manager_tenure"
    __table_args__ = (
        UniqueConstraint("region_id", "user_id", "start_date", name="uk_tenure_region_user_start"),
    )
    tenure_id: Mapped[int] = mapped_column(BigInteger, primary_key=True, autoincrement=True)
    region_id: Mapped[str] = mapped_column(String(32), ForeignKey("forest_region.region_id"), nullable=False)
    user_id: Mapped[int] = mapped_column(BigInteger, ForeignKey("sys_user.user_id"), nullable=False)
    start_date: Mapped[date] = mapped_column(Date, nullable=False)
    end_date: Mapped[date | None] = mapped_column(Date)
    is_current: Mapped[int] = mapped_column(SmallInteger, nullable=False, default=1, server_default=text("1"))


class DeviceArchive(Base):
    __tablename__ = "device_archive"
    device_id: Mapped[str] = mapped_column(String(32), primary_key=True)
    device_name: Mapped[str] = mapped_column(String(100), nullable=False)
    device_type: Mapped[str] = mapped_column(String(16), nullable=False)
    model_spec: Mapped[str] = mapped_column(String(64), nullable=False)
    purchased_date: Mapped[date] = mapped_column(Date, nullable=False)
    region_id: Mapped[str] = mapped_column(String(32), ForeignKey("forest_region.region_id"), nullable=False)
    installer_user_id: Mapped[int] = mapped_column(BigInteger, ForeignKey("sys_user.user_id"), nullable=False)
    warranty_months: Mapped[int] = mapped_column(Integer, nullable=False)
    is_mobile: Mapped[int] = mapped_column(SmallInteger, nullable=False, default=0, server_default=text("0"))
    current_status: Mapped[str] = mapped_column(String(16), nullable=False, default="NORMAL", server_default=text("'NORMAL'"))
    status_updated_at: Mapped[datetime | None] = mapped_column(DateTime)


class Sensor(Base):
    __tablename__ = "sensor"
    sensor_id: Mapped[str] = mapped_column(String(32), primary_key=True)
    device_id: Mapped[str] = mapped_column(String(32), ForeignKey("device_archive.device_id"), nullable=False, unique=True)
    region_id: Mapped[str] = mapped_column(String(32), ForeignKey("forest_region.region_id"), nullable=False)
    device_model: Mapped[str] = mapped_column(String(64), nullable=False)
    monitor_type: Mapped[str] = mapped_column(String(16), nullable=False)
    installed_at: Mapped[datetime] = mapped_column(DateTime, nullable=False)
    comm_protocol: Mapped[str] = mapped_column(String(32), nullable=False)
    is_enabled: Mapped[int] = mapped_column(SmallInteger, nullable=False, default=1, server_default=text("1"))


class EnvMonitorData(Base):
    __tablename__ = "env_monitor_data"
    __table_args__ = (UniqueConstraint("sensor_id", "collect_at", name="uk_env_sensor_time"),)
    data_id: Mapped[int] = mapped_column(BigInteger, primary_key=True, autoincrement=True)
    sensor_id: Mapped[str] = mapped_column(String(32), ForeignKey("sensor.sensor_id"), nullable=False)
    collect_at: Mapped[datetime] = mapped_column(DateTime, nullable=False)
    monitor_type: Mapped[str] = mapped_column(String(16), nullable=False)
    metric_value: Mapped[Decimal | None] = mapped_column(Numeric(10, 2))
    image_path: Mapped[str | None] = mapped_column(String(255))
    data_status: Mapped[str] = mapped_column(String(16), nullable=False, default="VALID", server_default=text("'VALID'"))


class AlertRule(Base):
    __tablename__ = "alert_rule"
    rule_id: Mapped[str] = mapped_column(String(32), primary_key=True)
    alert_type: Mapped[str] = mapped_column(String(16), nullable=False)
    monitor_type: Mapped[str] = mapped_column(String(16), nullable=False)
    operator: Mapped[str] = mapped_column(String(8), nullable=False)
    threshold_value: Mapped[Decimal] = mapped_column(Numeric(10, 2), nullable=False)
    secondary_monitor_type: Mapped[str | None] = mapped_column(String(16))
    secondary_operator: Mapped[str | None] = mapped_column(String(8))
    secondary_threshold_value: Mapped[Decimal | None] = mapped_column(Numeric(10, 2))
    condition_expr: Mapped[str] = mapped_column(String(200), nullable=False)
    alert_level: Mapped[str] = mapped_column(String(16), nullable=False)
    response_limit_hours: Mapped[int] = mapped_column(Integer, nullable=False)
    is_enabled: Mapped[int] = mapped_column(SmallInteger, nullable=False, default=1, server_default=text("1"))
    created_at: Mapped[datetime] = mapped_column(DateTime, nullable=False, server_default=text("CURRENT_TIMESTAMP"))


class AlertRecord(Base):
    __tablename__ = "alert_record"
    __table_args__ = (UniqueConstraint("rule_id", "region_id", "dedup_window", name="uk_alert_dedup"),)
    alert_id: Mapped[int] = mapped_column(BigInteger, primary_key=True, autoincrement=True)
    rule_id: Mapped[str] = mapped_column(String(32), ForeignKey("alert_rule.rule_id"), nullable=False)
    region_id: Mapped[str] = mapped_column(String(32), ForeignKey("forest_region.region_id"), nullable=False)
    parent_alert_id: Mapped[int | None] = mapped_column(BigInteger, ForeignKey("alert_record.alert_id"))
    upgrade_seq: Mapped[int] = mapped_column(Integer, nullable=False, default=0, server_default=text("0"))
    triggered_at: Mapped[datetime] = mapped_column(DateTime, nullable=False)
    dedup_window: Mapped[str] = mapped_column(String(16), nullable=False)
    alert_content: Mapped[str] = mapped_column(String(500), nullable=False)
    handle_status: Mapped[str] = mapped_column(String(16), nullable=False, default="PENDING", server_default=text("'PENDING'"))
    handler_user_id: Mapped[int | None] = mapped_column(BigInteger, ForeignKey("sys_user.user_id"))
    handled_at: Mapped[datetime | None] = mapped_column(DateTime)
    handle_result: Mapped[str | None] = mapped_column(String(500))


class AlertNotification(Base):
    __tablename__ = "alert_notification"
    notify_id: Mapped[int] = mapped_column(BigInteger, primary_key=True, autoincrement=True)
    alert_id: Mapped[int] = mapped_column(BigInteger, ForeignKey("alert_record.alert_id"), nullable=False)
    receiver_user_id: Mapped[int] = mapped_column(BigInteger, ForeignKey("sys_user.user_id"), nullable=False)
    notify_channel: Mapped[str] = mapped_column(String(16), nullable=False)
    sent_at: Mapped[datetime] = mapped_column(DateTime, nullable=False, server_default=text("CURRENT_TIMESTAMP"))
    receive_status: Mapped[str] = mapped_column(String(16), nullable=False, default="SENT", server_default=text("'SENT'"))
    confirmed_at: Mapped[datetime | None] = mapped_column(DateTime)


class ForestryResource(Base):
    __tablename__ = "forestry_resource"
    resource_id: Mapped[str] = mapped_column(String(32), primary_key=True)
    resource_type: Mapped[str] = mapped_column(String(16), nullable=False)
    region_id: Mapped[str] = mapped_column(String(32), ForeignKey("forest_region.region_id"), nullable=False)
    species_name: Mapped[str] = mapped_column(String(80), nullable=False)
    quantity_or_area: Mapped[Decimal] = mapped_column(Numeric(12, 2), nullable=False)
    measure_unit: Mapped[str] = mapped_column(String(16), nullable=False)
    growth_stage: Mapped[str] = mapped_column(String(16), nullable=False)
    planted_date: Mapped[date] = mapped_column(Date, nullable=False)
    updated_at: Mapped[datetime] = mapped_column(DateTime, nullable=False, server_default=text("CURRENT_TIMESTAMP"))


class ResourceChangeLog(Base):
    __tablename__ = "resource_change_log"
    change_id: Mapped[int] = mapped_column(BigInteger, primary_key=True, autoincrement=True)
    resource_id: Mapped[str] = mapped_column(String(32), ForeignKey("forestry_resource.resource_id"), nullable=False)
    change_type: Mapped[str] = mapped_column(String(16), nullable=False)
    before_value: Mapped[Decimal | None] = mapped_column(Numeric(12, 2))
    after_value: Mapped[Decimal | None] = mapped_column(Numeric(12, 2))
    before_stage: Mapped[str | None] = mapped_column(String(16))
    after_stage: Mapped[str | None] = mapped_column(String(16))
    change_reason: Mapped[str] = mapped_column(String(300), nullable=False)
    changed_at: Mapped[datetime] = mapped_column(DateTime, nullable=False, server_default=text("CURRENT_TIMESTAMP"))
    operator_user_id: Mapped[int] = mapped_column(BigInteger, ForeignKey("sys_user.user_id"), nullable=False)


class DeviceStatusData(Base):
    __tablename__ = "device_status_data"
    __table_args__ = (UniqueConstraint("device_id", "collect_at", name="uk_dev_status_time"),)
    status_id: Mapped[int] = mapped_column(BigInteger, primary_key=True, autoincrement=True)
    device_id: Mapped[str] = mapped_column(String(32), ForeignKey("device_archive.device_id"), nullable=False)
    collect_at: Mapped[datetime] = mapped_column(DateTime, nullable=False)
    run_status: Mapped[str] = mapped_column(String(16), nullable=False)
    battery_pct: Mapped[int | None] = mapped_column(SmallInteger)
    signal_strength: Mapped[int] = mapped_column(SmallInteger, nullable=False)


class DeviceMaintenance(Base):
    __tablename__ = "device_maintenance"
    maintenance_id: Mapped[int] = mapped_column(BigInteger, primary_key=True, autoincrement=True)
    device_id: Mapped[str] = mapped_column(String(32), ForeignKey("device_archive.device_id"), nullable=False)
    maintenance_type: Mapped[str] = mapped_column(String(16), nullable=False)
    dispatched_at: Mapped[datetime] = mapped_column(DateTime, nullable=False)
    maintained_at: Mapped[datetime] = mapped_column(DateTime, nullable=False)
    maintainer_user_id: Mapped[int] = mapped_column(BigInteger, ForeignKey("sys_user.user_id"), nullable=False)
    before_status: Mapped[str] = mapped_column(String(16), nullable=False)
    after_status: Mapped[str] = mapped_column(String(16), nullable=False)
    maintenance_cost: Mapped[Decimal] = mapped_column(Numeric(10, 2), nullable=False, default=Decimal("0.00"), server_default=text("0.00"))
    maintenance_content: Mapped[str] = mapped_column(String(500), nullable=False)
    maintenance_result: Mapped[str] = mapped_column(String(200), nullable=False)


class PublicFeedback(Base):
    __tablename__ = "public_feedback"
    feedback_id: Mapped[int] = mapped_column(BigInteger, primary_key=True, autoincrement=True)
    reporter_user_id: Mapped[int] = mapped_column(BigInteger, ForeignKey("sys_user.user_id"), nullable=False)
    region_id: Mapped[str] = mapped_column(String(32), ForeignKey("forest_region.region_id"), nullable=False)
    feedback_type: Mapped[str] = mapped_column(String(16), nullable=False)
    description: Mapped[str] = mapped_column(String(500), nullable=False)
    submitted_at: Mapped[datetime] = mapped_column(DateTime, nullable=False, server_default=text("CURRENT_TIMESTAMP"))
    handle_status: Mapped[str] = mapped_column(String(16), nullable=False, default="PENDING", server_default=text("'PENDING'"))
    reply_content: Mapped[str | None] = mapped_column(String(500))


class ReportTemplate(Base):
    __tablename__ = "report_template"
    template_id: Mapped[str] = mapped_column(String(32), primary_key=True)
    report_name: Mapped[str] = mapped_column(String(100), nullable=False, unique=True)
    stat_dimension: Mapped[str] = mapped_column(String(32), nullable=False)
    stat_metric: Mapped[str] = mapped_column(String(64), nullable=False)
    generate_cycle: Mapped[str] = mapped_column(String(16), nullable=False)
    is_approved: Mapped[int] = mapped_column(SmallInteger, nullable=False, default=0, server_default=text("0"))
    approver_user_id: Mapped[int | None] = mapped_column(BigInteger, ForeignKey("sys_user.user_id"))
    created_at: Mapped[datetime] = mapped_column(DateTime, nullable=False, server_default=text("CURRENT_TIMESTAMP"))


class GeneratedReport(Base):
    __tablename__ = "generated_report"
    __table_args__ = (UniqueConstraint("template_id", "stat_period", name="uk_report_tpl_period"),)
    report_id: Mapped[int] = mapped_column(BigInteger, primary_key=True, autoincrement=True)
    template_id: Mapped[str] = mapped_column(String(32), ForeignKey("report_template.template_id"), nullable=False)
    stat_period: Mapped[str] = mapped_column(String(32), nullable=False)
    generated_at: Mapped[datetime] = mapped_column(DateTime, nullable=False, server_default=text("CURRENT_TIMESTAMP"))
    published_at: Mapped[datetime | None] = mapped_column(DateTime)
    generator_user_id: Mapped[int] = mapped_column(BigInteger, ForeignKey("sys_user.user_id"), nullable=False)
    file_path: Mapped[str] = mapped_column(String(255), nullable=False)
    data_source_desc: Mapped[str] = mapped_column(String(300), nullable=False)
