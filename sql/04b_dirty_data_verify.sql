-- ============================================================================
-- 智慧林草系统（Smart Forestry System）
-- 脚本 04b_dirty_data_verify.sql：7 组脏数据约束有效性验证参考脚本
-- 预期结果：以下 7 条语句均应被 MySQL 8.0 约束或触发器明确拒绝！
-- 注：批量自动化逐例验证与精确错误码/约束名断言请运行 scripts/verify_dirty_data.py
-- ============================================================================

USE smart_forestry;

-- 场景1（CHECK约束）：监测值超出量程（湿度 150.00% > 100%）
-- 期望被 ck_env_metric_range (errno=3819) 拒绝
INSERT INTO env_monitor_data (sensor_id, collect_at, monitor_type, metric_value, data_status)
VALUES ('SEN-002', '2026-11-26 10:00:00', 'HUMIDITY', 150.00, 'VALID');

-- 场景2（外键约束）：预警记录引用不存在的规则编号 RULE-999
-- 期望被 fk_alert_rule (errno=1452) 拒绝
INSERT INTO alert_record (rule_id, region_id, triggered_at, dedup_window, alert_content)
VALUES ('RULE-999', 'REG-F01', '2026-11-26 10:00:00', '2026-11-26 10', '非法规则测试预警');

-- 场景3（CHECK约束）：维护完成时间早于派单时间
-- 期望被 ck_dm_time (errno=3819) 拒绝
INSERT INTO device_maintenance
    (device_id, maintenance_type, dispatched_at, maintained_at, maintainer_user_id,
     before_status, after_status, maintenance_cost, maintenance_content, maintenance_result)
VALUES
    ('DEV-001', 'REPAIR', '2026-11-26 14:00:00', '2026-11-26 12:00:00', 5,
     'FAULT', 'NORMAL', 100.00, '时间倒置脏数据测试', '测试');

-- 场景4（CHECK约束）：树木资源错误使用“公顷”计量单位
-- 期望被 ck_res_unit (errno=3819) 拒绝
INSERT INTO forestry_resource
    (resource_id, resource_type, region_id, species_name, quantity_or_area, measure_unit, growth_stage, planted_date)
VALUES
    ('RES-BAD1', 'TREE', 'REG-F01', '测试油松', 500.00, '公顷', 'SEEDLING', '2026-04-01');

-- 场景5（触发器 TRG3）：尝试删除林草资源变动留痕记录
-- 期望被 trg_resource_log_prevent_delete (errno=1644) 拒绝
DELETE FROM resource_change_log WHERE change_id = 1;

-- 场景6（触发器 TRG5）：尝试基于未审核模板 TPL-010 生成报表
-- 期望被 trg_report_prevent_unapproved (errno=1644) 拒绝
INSERT INTO generated_report (template_id, stat_period, generator_user_id, file_path, data_source_desc)
VALUES ('TPL-010', '2026-11', 3, '/reports/2026/11/illegal.pdf', '未审核模板测试');

-- 场景7（CHECK约束防NULL三值逻辑绕过）：数值型 HUMIDITY 传入 metric_value = NULL
-- 期望被 ck_env_metric_range (errno=3819) 拒绝
INSERT INTO env_monitor_data (sensor_id, collect_at, monitor_type, metric_value, image_path, data_status)
VALUES ('SEN-002', '2026-11-26 10:05:00', 'HUMIDITY', NULL, NULL, 'VALID');
