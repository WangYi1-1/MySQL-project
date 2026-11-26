-- ============================================================================
-- 智慧林草系统（Smart Forestry System）
-- 脚本 02_index_view.sql：核心复合索引（6个）、业务视图（15个，每业务线3个）、
--                         存储过程（5个，每业务线1个）、触发器（5个，每业务线1个）
-- 运行环境：MySQL 8.0.46
-- ============================================================================

USE smart_forestry;

-- ============================================================================
-- 一、核心复合索引设计（6个，遵循最左前缀原则与高频范围/连接优化）
-- ============================================================================

-- I1：环境监测单传感器时序覆盖索引（支撑按传感器查询近N天明细）
CREATE INDEX idx_env_sensor_status_time
    ON env_monitor_data (sensor_id, data_status, collect_at, metric_value);

-- I2：环境监测按类型+状态+时间窗口覆盖索引（配合预聚合重写，实现 type=range + Using index 零回表）
CREATE INDEX idx_env_type_status_time_val
    ON env_monitor_data (monitor_type, data_status, collect_at, sensor_id, metric_value);

-- I3：灾害预警按区域+处理状态+触发时间查询索引
CREATE INDEX idx_alert_region_status_time
    ON alert_record (region_id, handle_status, triggered_at);

-- I4：林草资源按区域+类型+生长阶段联合统计索引
CREATE INDEX idx_res_region_type_stage
    ON forestry_resource (region_id, resource_type, growth_stage);

-- I5：设备状态按运行状态+采集时间故障扫描索引
CREATE INDEX idx_dev_status_run_time
    ON device_status_data (run_status, collect_at, device_id);

-- I6：设备维护按设备+维护时间统计维护频次与成本索引
CREATE INDEX idx_dm_device_time_cost
    ON device_maintenance (device_id, maintained_at, maintenance_cost);

-- ============================================================================
-- 二、业务视图设计（共15个：每条业务线3个，遵循最小权限原则与关键视图脱敏）
-- ============================================================================

-- ---------- 业务线 1：环境监测（3个视图）----------

-- V1-1：区域监测日均值视图（面向区域护林员、监管人员）
CREATE OR REPLACE VIEW v_env_region_daily_avg AS
SELECT
    r.region_id,
    r.region_name,
    r.region_type,
    d.monitor_type,
    DATE(d.collect_at)            AS stat_date,
    COUNT(*)                      AS valid_sample_cnt,
    ROUND(AVG(d.metric_value), 2) AS avg_value,
    MIN(d.metric_value)           AS min_value,
    MAX(d.metric_value)           AS max_value
FROM env_monitor_data d
INNER JOIN sensor s        ON d.sensor_id = s.sensor_id
INNER JOIN forest_region r ON s.region_id = r.region_id
WHERE d.data_status = 'VALID'
  AND d.metric_value IS NOT NULL
GROUP BY r.region_id, r.region_name, r.region_type, d.monitor_type, DATE(d.collect_at);

-- V1-2：监测异常数据视图（面向数据管理员审核异常值，统一异常口径并保留图像路径）
CREATE OR REPLACE VIEW v_env_abnormal_data AS
SELECT
    d.data_id,
    d.sensor_id,
    r.region_id,
    r.region_name,
    d.monitor_type,
    d.collect_at,
    d.metric_value,
    d.image_path,
    d.data_status
FROM env_monitor_data d
INNER JOIN sensor s        ON d.sensor_id = s.sensor_id
INNER JOIN forest_region r ON s.region_id = r.region_id
WHERE d.data_status = 'INVALID'
   OR (d.monitor_type = 'TEMP'     AND d.metric_value >= 38.00)
   OR (d.monitor_type = 'HUMIDITY' AND d.metric_value <= 20.00);

-- V1-3：传感器数据汇总视图（面向内部运维与管理：坐标保留2位小数，手机号按长度安全脱敏）
CREATE OR REPLACE VIEW v_env_sensor_summary AS
SELECT
    s.sensor_id,
    r.region_name,
    ROUND(r.longitude, 2) AS approx_lon,
    ROUND(r.latitude, 2)  AS approx_lat,
    s.monitor_type,
    s.comm_protocol,
    u.real_name AS manager_name,
    CASE
        WHEN CHAR_LENGTH(u.phone) >= 7
        THEN CONCAT(LEFT(u.phone, 3), '****', RIGHT(u.phone, 4))
        ELSE '****'
    END AS masked_phone,
    COUNT(d.data_id)  AS total_records,
    MAX(d.collect_at) AS latest_collect_at
FROM sensor s
INNER JOIN forest_region r    ON s.region_id = r.region_id
INNER JOIN sys_user u         ON r.manager_user_id = u.user_id
LEFT  JOIN env_monitor_data d ON s.sensor_id = d.sensor_id
GROUP BY s.sensor_id, r.region_name, ROUND(r.longitude, 2), ROUND(r.latitude, 2),
         s.monitor_type, s.comm_protocol, u.real_name, u.phone;

-- ---------- 业务线 2：灾害预警（3个视图）----------

-- V2-1：预警处理时效视图（按秒级精度判定是否超过规则响应时限）
CREATE OR REPLACE VIEW v_alert_handle_sla AS
SELECT
    a.alert_id,
    r.region_name,
    rl.alert_type,
    rl.alert_level,
    rl.response_limit_hours,
    a.triggered_at,
    a.handled_at,
    a.handle_status,
    ROUND(TIMESTAMPDIFF(SECOND, a.triggered_at, COALESCE(a.handled_at, NOW())) / 3600.0, 2) AS elapsed_hours,
    CASE
        WHEN TIMESTAMPDIFF(SECOND, a.triggered_at, COALESCE(a.handled_at, NOW())) > rl.response_limit_hours * 3600
        THEN 1 ELSE 0
    END AS is_overdue
FROM alert_record a
INNER JOIN alert_rule rl   ON a.rule_id = rl.rule_id
INNER JOIN forest_region r ON a.region_id = r.region_id;

-- V2-2：待处理预警派单视图（面向区域护林员，需配合服务层辖区过滤）
CREATE OR REPLACE VIEW v_alert_pending_dispatch AS
SELECT
    a.alert_id,
    a.region_id,
    r.region_name,
    rl.alert_type,
    rl.alert_level,
    a.triggered_at,
    a.alert_content,
    a.handle_status,
    u.real_name AS region_manager
FROM alert_record a
INNER JOIN alert_rule rl   ON a.rule_id = rl.rule_id
INNER JOIN forest_region r ON a.region_id = r.region_id
INNER JOIN sys_user u      ON r.manager_user_id = u.user_id
WHERE a.handle_status IN ('PENDING', 'PROCESSING');

-- V2-3：预警通知送达追踪视图（面向系统管理员与监管人员，接收人手机号按长度安全脱敏）
CREATE OR REPLACE VIEW v_alert_notify_tracking AS
SELECT
    n.notify_id,
    n.alert_id,
    r.region_name,
    u.real_name AS receiver_name,
    CASE
        WHEN CHAR_LENGTH(u.phone) >= 7
        THEN CONCAT(LEFT(u.phone, 3), '****', RIGHT(u.phone, 4))
        ELSE '****'
    END AS masked_phone,
    n.notify_channel,
    n.sent_at,
    n.receive_status,
    n.confirmed_at
FROM alert_notification n
INNER JOIN alert_record a  ON n.alert_id = a.alert_id
INNER JOIN forest_region r ON a.region_id = r.region_id
INNER JOIN sys_user u      ON n.receiver_user_id = u.user_id;

-- ---------- 业务线 3：资源管理（3个视图）----------

-- V3-1：区域林草资源汇总视图（树木按株、草地按公顷分类统计）
CREATE OR REPLACE VIEW v_res_region_summary AS
SELECT
    r.region_id,
    r.region_name,
    fr.resource_type,
    fr.measure_unit,
    COUNT(fr.resource_id)    AS species_batch_cnt,
    SUM(fr.quantity_or_area) AS total_amount
FROM forestry_resource fr
INNER JOIN forest_region r ON fr.region_id = r.region_id
GROUP BY r.region_id, r.region_name, fr.resource_type, fr.measure_unit;

-- V3-2：林草生长状态分布视图（面向数据管理员与护林员）
CREATE OR REPLACE VIEW v_res_growth_distribution AS
SELECT
    fr.resource_type,
    fr.growth_stage,
    fr.measure_unit,
    COUNT(*)                 AS record_cnt,
    SUM(fr.quantity_or_area) AS stage_total_amount
FROM forestry_resource fr
GROUP BY fr.resource_type, fr.growth_stage, fr.measure_unit;

-- V3-3：资源变动审计追溯视图（面向监管人员审核真实性）
CREATE OR REPLACE VIEW v_res_change_audit AS
SELECT
    cl.change_id,
    cl.resource_id,
    fr.species_name,
    r.region_name,
    cl.change_type,
    cl.before_value,
    cl.after_value,
    cl.change_reason,
    cl.changed_at,
    u.real_name AS operator_name
FROM resource_change_log cl
INNER JOIN forestry_resource fr ON cl.resource_id = fr.resource_id
INNER JOIN forest_region r      ON fr.region_id = r.region_id
INNER JOIN sys_user u           ON cl.operator_user_id = u.user_id;

-- ---------- 业务线 4：设备管理（3个视图）----------

-- V4-1：设备在线与历史健康监控视图（面向运维护林员与管理员）
CREATE OR REPLACE VIEW v_dev_health_monitor AS
SELECT
    da.device_id,
    da.device_name,
    da.device_type,
    r.region_name,
    da.current_status,
    da.status_updated_at,
    da.is_mobile,
    MAX(ds.collect_at)      AS latest_heartbeat_at,
    MIN(ds.battery_pct)     AS hist_min_battery_pct,
    AVG(ds.signal_strength) AS hist_avg_signal_dbm
FROM device_archive da
INNER JOIN forest_region r       ON da.region_id = r.region_id
LEFT  JOIN device_status_data ds ON da.device_id = ds.device_id
GROUP BY da.device_id, da.device_name, da.device_type, r.region_name,
         da.current_status, da.status_updated_at, da.is_mobile;

-- V4-2：设备维护频次与成本汇总视图（含巡检/维修/更换全部维护工单）
CREATE OR REPLACE VIEW v_dev_maintenance_cost AS
SELECT
    r.region_id,
    r.region_name,
    da.device_type,
    COUNT(dm.maintenance_id)                 AS maintenance_cnt,
    COALESCE(SUM(dm.maintenance_cost), 0.00) AS total_cost,
    ROUND(AVG(TIMESTAMPDIFF(MINUTE, dm.dispatched_at, dm.maintained_at)) / 60.0, 2) AS avg_maint_hours
FROM device_archive da
INNER JOIN forest_region r       ON da.region_id = r.region_id
LEFT  JOIN device_maintenance dm ON da.device_id = dm.device_id
GROUP BY r.region_id, r.region_name, da.device_type;

-- V4-3：设备质保到期预警视图（面向系统管理员资产采购决策）
CREATE OR REPLACE VIEW v_dev_warranty_alert AS
SELECT
    da.device_id,
    da.device_name,
    da.model_spec,
    r.region_name,
    da.purchased_date,
    DATE_ADD(da.purchased_date, INTERVAL da.warranty_months MONTH) AS warranty_expire_date,
    DATEDIFF(DATE_ADD(da.purchased_date, INTERVAL da.warranty_months MONTH), CURDATE()) AS days_remaining
FROM device_archive da
INNER JOIN forest_region r ON da.region_id = r.region_id;

-- ---------- 业务线 5：统计分析（3个视图）----------

-- V5-1：公众公开林草生态概览视图（严格最小权限，不暴露任何个人信息与精准坐标）
CREATE OR REPLACE VIEW v_stat_public_overview AS
SELECT
    r.region_name,
    r.region_type,
    r.area_hectares,
    COALESCE(SUM(CASE WHEN fr.resource_type = 'TREE'      THEN fr.quantity_or_area ELSE 0 END), 0) AS tree_count,
    COALESCE(SUM(CASE WHEN fr.resource_type = 'GRASSLAND' THEN fr.quantity_or_area ELSE 0 END), 0) AS grass_hectares
FROM forest_region r
LEFT JOIN forestry_resource fr ON r.region_id = fr.region_id
GROUP BY r.region_id, r.region_name, r.region_type, r.area_hectares;

-- V5-2：历史统计报表目录视图（面向授权用户下载）
CREATE OR REPLACE VIEW v_stat_report_catalog AS
SELECT
    gr.report_id,
    rt.template_id,
    rt.report_name,
    rt.stat_dimension,
    rt.generate_cycle,
    gr.stat_period,
    gr.generated_at,
    u.real_name AS generator_name,
    gr.file_path
FROM generated_report gr
INNER JOIN report_template rt ON gr.template_id = rt.template_id
INNER JOIN sys_user u         ON gr.generator_user_id = u.user_id;

-- V5-3：林草区域综合运维KPI看板视图（累计口径，面向监管人员与高层决策）
CREATE OR REPLACE VIEW v_stat_region_kpi AS
SELECT
    r.region_id,
    r.region_name,
    (SELECT COUNT(*) FROM sensor s WHERE s.region_id = r.region_id) AS sensor_cnt,
    (SELECT COUNT(*) FROM device_archive da WHERE da.region_id = r.region_id AND da.current_status <> 'NORMAL') AS abnormal_device_cnt,
    (SELECT COUNT(*) FROM alert_record a WHERE a.region_id = r.region_id) AS total_alert_cnt,
    (SELECT COUNT(*) FROM alert_record a WHERE a.region_id = r.region_id AND a.handle_status <> 'CLOSED') AS open_alert_cnt
FROM forest_region r;

-- ============================================================================
-- 三、存储过程（共5个：每条业务线1个，独立事务边界、精确1062幂等与严格入参校验）
-- ============================================================================

DELIMITER $$

-- SP1（环境监测）：校验传感器启用态与监测类型后幂等入库（统一大写类型/状态，仅对唯一键1062去重，不吞FK/CHECK异常）
CREATE PROCEDURE sp_ingest_env_data(
    IN p_sensor_id    VARCHAR(32),
    IN p_collect_at   DATETIME,
    IN p_monitor_type VARCHAR(16),
    IN p_metric_value DECIMAL(10,2),
    IN p_image_path   VARCHAR(255),
    IN p_data_status  VARCHAR(16)
)
MODIFIES SQL DATA
BEGIN
    DECLARE v_sensor_type VARCHAR(16) DEFAULT NULL;
    DECLARE v_is_enabled  TINYINT(1)  DEFAULT NULL;
    DECLARE v_mtype       VARCHAR(16);
    DECLARE v_status      VARCHAR(16);
    DECLARE v_dup         TINYINT(1)  DEFAULT 0;

    DECLARE CONTINUE HANDLER FOR 1062 SET v_dup = 1;
    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        RESIGNAL;
    END;

    SET v_mtype  = UPPER(TRIM(p_monitor_type));
    SET v_status = UPPER(TRIM(p_data_status));

    START TRANSACTION;
    SELECT monitor_type, is_enabled
      INTO v_sensor_type, v_is_enabled
    FROM sensor
    WHERE sensor_id = p_sensor_id;

    IF v_sensor_type IS NULL THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = '传感器不存在，拒绝监测数据入库';
    END IF;
    IF v_is_enabled <> 1 THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = '传感器处于停用状态，拒绝监测数据入库';
    END IF;
    IF v_mtype IS NULL OR UPPER(v_sensor_type) <> v_mtype THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = '监测类型与传感器注册类型不匹配，拒绝入库';
    END IF;

    INSERT INTO env_monitor_data
        (sensor_id, collect_at, monitor_type, metric_value, image_path, data_status)
    VALUES
        (p_sensor_id, p_collect_at, v_mtype, p_metric_value, p_image_path, v_status);
    COMMIT;
END$$

-- SP2（灾害预警）：校验传感器、类型非空匹配及物理量程后逐条匹配生效规则，仅对唯一键1062幂等跳过，单条重复不阻断其他规则触发
CREATE PROCEDURE sp_evaluate_and_trigger_alert(
    IN  p_sensor_id    VARCHAR(32),
    IN  p_monitor_type VARCHAR(16),
    IN  p_metric_value DECIMAL(10,2),
    IN  p_collect_at   DATETIME,
    OUT p_created_cnt  INT
)
MODIFIES SQL DATA
BEGIN
    DECLARE v_region_id      VARCHAR(32) DEFAULT NULL;
    DECLARE v_sensor_type    VARCHAR(16) DEFAULT NULL;
    DECLARE v_is_enabled     TINYINT(1)  DEFAULT NULL;
    DECLARE v_mtype          VARCHAR(16);
    DECLARE v_dedup_window   VARCHAR(16);
    DECLARE v_rule_id        VARCHAR(32);
    DECLARE v_condition_expr VARCHAR(200);
    DECLARE v_done           TINYINT(1)  DEFAULT 0;
    DECLARE v_dup            TINYINT(1)  DEFAULT 0;

    DECLARE cur_rules CURSOR FOR
        SELECT rl.rule_id, rl.condition_expr
        FROM alert_rule rl
        WHERE rl.is_enabled = 1
          AND UPPER(rl.monitor_type) = v_mtype
          AND (
              (rl.operator = '>=' AND p_metric_value >= rl.threshold_value) OR
              (rl.operator = '>'  AND p_metric_value >  rl.threshold_value) OR
              (rl.operator = '<=' AND p_metric_value <= rl.threshold_value) OR
              (rl.operator = '<'  AND p_metric_value <  rl.threshold_value)
          );

    DECLARE CONTINUE HANDLER FOR NOT FOUND SET v_done = 1;
    DECLARE CONTINUE HANDLER FOR 1062 SET v_dup = 1;
    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        RESIGNAL;
    END;

    SET p_created_cnt = 0;
    SET v_mtype = UPPER(TRIM(p_monitor_type));

    START TRANSACTION;
    SELECT region_id, monitor_type, is_enabled
      INTO v_region_id, v_sensor_type, v_is_enabled
    FROM sensor
    WHERE sensor_id = p_sensor_id;

    IF v_region_id IS NULL THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = '传感器不存在，无法评估预警规则';
    END IF;
    IF v_is_enabled <> 1 THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = '传感器已停用，禁止触发预警规则';
    END IF;
    IF v_mtype IS NULL OR UPPER(v_sensor_type) <> v_mtype THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = '监测类型为空或与传感器注册类型不匹配，禁止触发预警';
    END IF;
    IF p_metric_value IS NULL THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = '监测数值为空，无法参与阈值比对';
    END IF;
    IF v_mtype = 'IMAGE' THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = '图像类型不参与数值阈值预警评估';
    END IF;
    IF (v_mtype = 'HUMIDITY' AND (p_metric_value < 0.00 OR p_metric_value > 100.00))
       OR (v_mtype = 'TEMP' AND (p_metric_value < -50.00 OR p_metric_value > 80.00))
       OR (v_mtype IN ('SMOKE', 'WIND') AND p_metric_value < 0.00) THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = '监测数值超出物理量程，禁止参与预警评估';
    END IF;

    SET v_dedup_window = DATE_FORMAT(p_collect_at, '%Y-%m-%d %H');
    SET v_done = 0;

    OPEN cur_rules;
    rule_loop: LOOP
        FETCH cur_rules INTO v_rule_id, v_condition_expr;
        IF v_done = 1 THEN
            LEAVE rule_loop;
        END IF;

        SET v_dup = 0;
        INSERT INTO alert_record
            (rule_id, region_id, triggered_at, dedup_window, alert_content, handle_status)
        VALUES
            (v_rule_id, v_region_id, p_collect_at, v_dedup_window,
             CONCAT('传感器[', p_sensor_id, ']监测到', v_condition_expr, '，实测值=', p_metric_value),
             'PENDING');

        IF v_dup = 0 THEN
            SET p_created_cnt = p_created_cnt + 1;
        END IF;
    END LOOP;
    CLOSE cur_rules;

    COMMIT;
END$$

-- SP3（资源管理）：基于增量(p_delta_amount)与行锁原子更新资源规模/状态，防止旧值覆盖并强校验变动方向
CREATE PROCEDURE sp_update_resource_with_log(
    IN p_resource_id      VARCHAR(32),
    IN p_delta_amount     DECIMAL(12,2),
    IN p_new_stage        VARCHAR(16),
    IN p_change_type      VARCHAR(16),
    IN p_change_reason    VARCHAR(300),
    IN p_operator_user_id BIGINT
)
MODIFIES SQL DATA
BEGIN
    DECLARE v_old_amount DECIMAL(12,2) DEFAULT NULL;
    DECLARE v_new_amount DECIMAL(12,2);

    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        RESIGNAL;
    END;

    IF p_delta_amount IS NULL THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = '变动增量不能为空';
    END IF;
    IF p_change_type = 'ADD' AND p_delta_amount <= 0 THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'ADD类型变动增量必须大于0';
    END IF;
    IF p_change_type = 'REDUCE' AND p_delta_amount >= 0 THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'REDUCE类型变动增量必须小于0';
    END IF;
    IF p_change_type = 'STAGE_UPDATE' AND p_delta_amount <> 0 THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'STAGE_UPDATE类型变动增量必须为0';
    END IF;

    START TRANSACTION;
    SELECT quantity_or_area INTO v_old_amount
    FROM forestry_resource
    WHERE resource_id = p_resource_id
    FOR UPDATE;

    IF v_old_amount IS NULL THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = '指定的林草资源编号不存在';
    END IF;

    SET v_new_amount = v_old_amount + p_delta_amount;
    IF v_new_amount < 0 THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = '林草资源核减后余量不能小于0';
    END IF;

    UPDATE forestry_resource
    SET quantity_or_area = v_new_amount,
        growth_stage     = p_new_stage
    WHERE resource_id = p_resource_id;

    INSERT INTO resource_change_log
        (resource_id, change_type, before_value, after_value, change_reason, operator_user_id)
    VALUES
        (p_resource_id, p_change_type, v_old_amount, v_new_amount, p_change_reason, p_operator_user_id);

    COMMIT;
END$$

-- SP4（设备管理）：登记设备维护记录，并在维护时间不早于现有状态时间时同步更新设备档案状态与生效时间
CREATE PROCEDURE sp_record_device_maintenance(
    IN p_device_id        VARCHAR(32),
    IN p_maintenance_type VARCHAR(16),
    IN p_dispatched_at    DATETIME,
    IN p_maintained_at    DATETIME,
    IN p_maintainer_id    BIGINT,
    IN p_after_status     VARCHAR(16),
    IN p_cost             DECIMAL(10,2),
    IN p_content          VARCHAR(500),
    IN p_result           VARCHAR(200)
)
MODIFIES SQL DATA
BEGIN
    DECLARE v_before_status VARCHAR(16) DEFAULT NULL;
    DECLARE v_last_ts       DATETIME    DEFAULT NULL;

    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        RESIGNAL;
    END;

    START TRANSACTION;
    SELECT current_status, status_updated_at
      INTO v_before_status, v_last_ts
    FROM device_archive
    WHERE device_id = p_device_id
    FOR UPDATE;

    IF v_before_status IS NULL THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = '设备编号不存在';
    END IF;

    INSERT INTO device_maintenance
        (device_id, maintenance_type, dispatched_at, maintained_at, maintainer_user_id,
         before_status, after_status, maintenance_cost, maintenance_content, maintenance_result)
    VALUES
        (p_device_id, p_maintenance_type, p_dispatched_at, p_maintained_at, p_maintainer_id,
         v_before_status, p_after_status, p_cost, p_content, p_result);

    IF v_last_ts IS NULL OR p_maintained_at >= v_last_ts THEN
        UPDATE device_archive
        SET current_status    = p_after_status,
            status_updated_at = p_maintained_at
        WHERE device_id = p_device_id;
    END IF;

    COMMIT;
END$$

-- SP5（统计分析）：幂等登记周期统计报表归档记录（仅对uk_report_tpl_period唯一键1062跳过，未审核模板/外键错仍抛异常）
CREATE PROCEDURE sp_generate_periodic_report(
    IN p_template_id       VARCHAR(32),
    IN p_stat_period       VARCHAR(32),
    IN p_generator_user_id BIGINT,
    IN p_file_path         VARCHAR(255),
    IN p_data_source_desc  VARCHAR(300)
)
MODIFIES SQL DATA
BEGIN
    DECLARE v_dup TINYINT(1) DEFAULT 0;

    DECLARE CONTINUE HANDLER FOR 1062 SET v_dup = 1;
    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        RESIGNAL;
    END;

    START TRANSACTION;
    INSERT INTO generated_report
        (template_id, stat_period, generator_user_id, file_path, data_source_desc)
    VALUES
        (p_template_id, p_stat_period, p_generator_user_id, p_file_path, p_data_source_desc);
    COMMIT;
END$$

-- ============================================================================
-- 四、触发器（共5个：每条业务线1个，严格禁止自表修改，杜绝递归触发）
-- ============================================================================

-- TRG1（环境监测）：监测数据入库标记为 INVALID 时自动记入安全审计日志，提醒数据管理员核查
CREATE TRIGGER trg_env_data_after_insert
AFTER INSERT ON env_monitor_data
FOR EACH ROW
BEGIN
    IF NEW.data_status = 'INVALID' THEN
        INSERT INTO sys_audit_log (user_id, action_type, target_table, target_pk, detail)
        VALUES (
            NULL,
            'INVALID_DATA',
            'env_monitor_data',
            CAST(NEW.data_id AS CHAR),
            CONCAT('传感器 ', NEW.sensor_id, ' 在 ', DATE_FORMAT(NEW.collect_at, '%Y-%m-%d %H:%i:%s'), ' 上报无效数据')
        );
    END IF;
END$$

-- TRG2（灾害预警）：预警记录插入后自动向所属区域负责人登记预警通知记录
CREATE TRIGGER trg_alert_after_insert_notify
AFTER INSERT ON alert_record
FOR EACH ROW
BEGIN
    DECLARE v_mgr_id BIGINT;
    SELECT manager_user_id INTO v_mgr_id
    FROM forest_region
    WHERE region_id = NEW.region_id;

    IF v_mgr_id IS NOT NULL THEN
        INSERT INTO alert_notification (alert_id, receiver_user_id, notify_channel, receive_status)
        VALUES (NEW.alert_id, v_mgr_id, 'SMS', 'SENT');
    END IF;
END$$

-- TRG3（资源管理）：强制留痕，禁止删除任何林草资源变动记录
CREATE TRIGGER trg_resource_log_prevent_delete
BEFORE DELETE ON resource_change_log
FOR EACH ROW
BEGIN
    SIGNAL SQLSTATE '45000'
        SET MESSAGE_TEXT = '林草资源变动记录需永久留痕，禁止执行删除操作！';
END$$

-- TRG4（设备管理）：以当前读条件 UPDATE 单调刷新设备档案状态（彻底消除 InnoDB 旧快照竞态，支持 NORMAL 自动恢复，异常记审计）
CREATE TRIGGER trg_device_status_fault_alert
AFTER INSERT ON device_status_data
FOR EACH ROW
BEGIN
    UPDATE device_archive
    SET current_status    = NEW.run_status,
        status_updated_at = NEW.collect_at
    WHERE device_id = NEW.device_id
      AND (status_updated_at IS NULL OR NEW.collect_at >= status_updated_at);

    IF ROW_COUNT() > 0 AND NEW.run_status IN ('FAULT', 'OFFLINE') THEN
        INSERT INTO sys_audit_log (user_id, action_type, target_table, target_pk, detail)
        VALUES (
            NULL,
            'FAULT_ALERT',
            'device_status_data',
            CAST(NEW.status_id AS CHAR),
            CONCAT('设备 ', NEW.device_id, ' 状态异常：', NEW.run_status, '，请及时派单维护')
        );
    END IF;
END$$

-- TRG5（统计分析）：禁止基于未通过审核的报表模板登记统计报表
CREATE TRIGGER trg_report_prevent_unapproved
BEFORE INSERT ON generated_report
FOR EACH ROW
BEGIN
    DECLARE v_approved TINYINT(1);
    SELECT is_approved INTO v_approved
    FROM report_template
    WHERE template_id = NEW.template_id;

    IF v_approved IS NULL OR v_approved = 0 THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = '该报表模板尚未经系统管理员审核通过，禁止生成报表！';
    END IF;
END$$

DELIMITER ;
