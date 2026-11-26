-- ============================================================================
-- 智慧林草系统（Smart Forestry System）
-- 脚本 05_queries.sql：5 条业务线 × 每线 3 条关键业务 SQL（共 15 组，每组 A/B 两种等价实现）
-- 全面覆盖：3表以上JOIN、聚合分组、窗口函数、CTE/递归CTE、子查询/EXISTS/UNION、排序分页、COALESCE与DISTINCT
-- 契约保证：每组 A 与 B 拥有完全一致的输出列、过滤口径与确定性排序，由 run_sql_pipeline.py 逐组校验结果集完全一致
-- ============================================================================

USE smart_forestry;

-- ============================================================================
-- 业务线 1：环境监测（3条关键SQL，每条2种等价实现）
-- ============================================================================

-- Q1-1：查询各区域指定7天窗口（2026-11-19~11-25）有效温度监测的均值、峰值、样本数及峰值排名
-- 实现A（CTE + RANK窗口函数）
WITH region_temp AS (
    SELECT r.region_id, r.region_name,
           ROUND(AVG(d.metric_value), 2) AS avg_temp,
           MAX(d.metric_value)           AS max_temp,
           COUNT(*)                      AS sample_cnt
    FROM env_monitor_data d
    INNER JOIN sensor s        ON d.sensor_id = s.sensor_id
    INNER JOIN forest_region r ON s.region_id = r.region_id
    WHERE d.monitor_type = 'TEMP'
      AND d.data_status  = 'VALID'
      AND d.collect_at  >= '2026-11-19 00:00:00'
      AND d.collect_at  <  '2026-11-26 00:00:00'
    GROUP BY r.region_id, r.region_name
)
SELECT region_id, region_name, avg_temp, max_temp, sample_cnt,
       RANK() OVER (ORDER BY max_temp DESC) AS temp_rank
FROM region_temp
ORDER BY temp_rank ASC, region_id ASC;

-- 实现B（衍生表聚合 + 相关子查询计算并列排名，不使用窗口函数）
SELECT t.region_id, t.region_name, t.avg_temp, t.max_temp, t.sample_cnt,
       1 + (
           SELECT COUNT(*)
           FROM (
               SELECT r2.region_id, MAX(d2.metric_value) AS max_temp
               FROM forest_region r2
               INNER JOIN sensor s2           ON r2.region_id = s2.region_id
               INNER JOIN env_monitor_data d2 ON s2.sensor_id = d2.sensor_id
               WHERE d2.monitor_type = 'TEMP'
                 AND d2.data_status  = 'VALID'
                 AND d2.collect_at  >= '2026-11-19 00:00:00'
                 AND d2.collect_at  <  '2026-11-26 00:00:00'
               GROUP BY r2.region_id
           ) t2
           WHERE t2.max_temp > t.max_temp
       ) AS temp_rank
FROM (
    SELECT r.region_id, r.region_name,
           ROUND(AVG(d.metric_value), 2) AS avg_temp,
           MAX(d.metric_value)           AS max_temp,
           COUNT(*)                      AS sample_cnt
    FROM forest_region r
    INNER JOIN sensor s           ON r.region_id = s.region_id
    INNER JOIN env_monitor_data d ON s.sensor_id = d.sensor_id
    WHERE d.monitor_type = 'TEMP'
      AND d.data_status  = 'VALID'
      AND d.collect_at  >= '2026-11-19 00:00:00'
      AND d.collect_at  <  '2026-11-26 00:00:00'
    GROUP BY r.region_id, r.region_name
) t
ORDER BY temp_rank ASC, t.region_id ASC;

-- Q1-2：分页查询所有异常/无效监测记录（无效/高温>=38℃/低湿<=20%）及对应区域负责人姓名（4表连接 + 确定性分页）
-- 实现A（基表4表 INNER JOIN + COALESCE + LIMIT/OFFSET）
SELECT d.data_id, r.region_name, s.sensor_id, d.monitor_type, d.collect_at,
       COALESCE(CAST(d.metric_value AS CHAR), d.image_path) AS value_or_img,
       d.data_status, u.real_name AS manager_name
FROM env_monitor_data d
INNER JOIN sensor s        ON d.sensor_id = s.sensor_id
INNER JOIN forest_region r ON s.region_id = r.region_id
INNER JOIN sys_user u      ON r.manager_user_id = u.user_id
WHERE d.data_status = 'INVALID'
   OR (d.monitor_type = 'TEMP'     AND d.metric_value >= 38.00)
   OR (d.monitor_type = 'HUMIDITY' AND d.metric_value <= 20.00)
ORDER BY d.collect_at DESC, d.data_id DESC
LIMIT 10 OFFSET 0;

-- 实现B（复用异常视图 v_env_abnormal_data 关联负责人）
SELECT v.data_id, v.region_name, v.sensor_id, v.monitor_type, v.collect_at,
       COALESCE(CAST(v.metric_value AS CHAR), v.image_path) AS value_or_img,
       v.data_status, u.real_name AS manager_name
FROM v_env_abnormal_data v
INNER JOIN forest_region r ON v.region_id = r.region_id
INNER JOIN sys_user u      ON r.manager_user_id = u.user_id
ORDER BY v.collect_at DESC, v.data_id DESC
LIMIT 10 OFFSET 0;

-- Q1-3：统计每个传感器的数据总数、有效数、有效率(%)及最近一次采集时间（LEFT JOIN + 条件聚合 + 空值处理）
-- 实现A（LEFT JOIN + CASE WHEN 条件聚合）
SELECT s.sensor_id, r.region_name, s.monitor_type,
       COUNT(d.data_id) AS total_cnt,
       SUM(CASE WHEN d.data_status = 'VALID' THEN 1 ELSE 0 END) AS valid_cnt,
       COALESCE(ROUND(100.0 * SUM(CASE WHEN d.data_status = 'VALID' THEN 1 ELSE 0 END) / NULLIF(COUNT(d.data_id), 0), 2), 0.00) AS valid_rate_pct,
       MAX(d.collect_at) AS latest_collect_at
FROM sensor s
INNER JOIN forest_region r    ON s.region_id = r.region_id
LEFT  JOIN env_monitor_data d ON s.sensor_id = d.sensor_id
GROUP BY s.sensor_id, r.region_name, s.monitor_type
ORDER BY valid_rate_pct ASC, s.sensor_id ASC;

-- 实现B（相关标量子查询 + 外层统一计算有效率与排序）
SELECT sub.sensor_id, sub.region_name, sub.monitor_type,
       sub.total_cnt, sub.valid_cnt,
       COALESCE(ROUND(100.0 * sub.valid_cnt / NULLIF(sub.total_cnt, 0), 2), 0.00) AS valid_rate_pct,
       sub.latest_collect_at
FROM (
    SELECT s.sensor_id, r.region_name, s.monitor_type,
           (SELECT COUNT(*) FROM env_monitor_data d WHERE d.sensor_id = s.sensor_id) AS total_cnt,
           (SELECT COUNT(*) FROM env_monitor_data d WHERE d.sensor_id = s.sensor_id AND d.data_status = 'VALID') AS valid_cnt,
           (SELECT MAX(d.collect_at) FROM env_monitor_data d WHERE d.sensor_id = s.sensor_id) AS latest_collect_at
    FROM sensor s
    INNER JOIN forest_region r ON s.region_id = r.region_id
) sub
ORDER BY valid_rate_pct ASC, sub.sensor_id ASC;

-- ============================================================================
-- 业务线 2：灾害预警（3条关键SQL，每条2种等价实现）
-- ============================================================================

-- Q2-1：查询指定7天窗口火灾类预警、处理人、处理时效（按截止时间2026-11-26 12:00:00秒级核算）及是否超时
-- 实现A（4表直接连接 + 秒级时效与超时判定）
SELECT a.alert_id, r.region_name, rl.alert_level, rl.response_limit_hours,
       a.triggered_at, a.handled_at, a.handle_status,
       COALESCE(u.real_name, '待指派') AS handler_name,
       ROUND(TIMESTAMPDIFF(SECOND, a.triggered_at, COALESCE(a.handled_at, '2026-11-26 12:00:00')) / 3600.0, 2) AS elapsed_hours,
       CASE
           WHEN TIMESTAMPDIFF(SECOND, a.triggered_at, COALESCE(a.handled_at, '2026-11-26 12:00:00')) > rl.response_limit_hours * 3600
           THEN 1 ELSE 0
       END AS is_overdue
FROM alert_record a
INNER JOIN alert_rule rl   ON a.rule_id         = rl.rule_id
INNER JOIN forest_region r ON a.region_id       = r.region_id
LEFT  JOIN sys_user u      ON a.handler_user_id = u.user_id
WHERE rl.alert_type = 'FIRE'
  AND a.triggered_at >= '2026-11-19 00:00:00'
  AND a.triggered_at <  '2026-11-26 00:00:00'
ORDER BY a.triggered_at DESC, a.alert_id DESC;

-- 实现B（EXISTS 半连接先行筛出火灾预警，再关联维度表投影完全一致字段）
WITH fire_alerts AS (
    SELECT a.alert_id, a.rule_id, a.region_id, a.triggered_at, a.handled_at, a.handle_status, a.handler_user_id
    FROM alert_record a
    WHERE a.triggered_at >= '2026-11-19 00:00:00'
      AND a.triggered_at <  '2026-11-26 00:00:00'
      AND EXISTS (
          SELECT 1 FROM alert_rule rl2
          WHERE rl2.rule_id = a.rule_id AND rl2.alert_type = 'FIRE'
      )
)
SELECT fa.alert_id, r.region_name, rl.alert_level, rl.response_limit_hours,
       fa.triggered_at, fa.handled_at, fa.handle_status,
       COALESCE(u.real_name, '待指派') AS handler_name,
       ROUND(TIMESTAMPDIFF(SECOND, fa.triggered_at, COALESCE(fa.handled_at, '2026-11-26 12:00:00')) / 3600.0, 2) AS elapsed_hours,
       CASE
           WHEN TIMESTAMPDIFF(SECOND, fa.triggered_at, COALESCE(fa.handled_at, '2026-11-26 12:00:00')) > rl.response_limit_hours * 3600
           THEN 1 ELSE 0
       END AS is_overdue
FROM fire_alerts fa
INNER JOIN alert_rule rl   ON fa.rule_id         = rl.rule_id
INNER JOIN forest_region r ON fa.region_id       = r.region_id
LEFT  JOIN sys_user u      ON fa.handler_user_id = u.user_id
ORDER BY fa.triggered_at DESC, fa.alert_id DESC;

-- Q2-2：统计各区域的预警总数、未结案数、通知总数及通知已读率（防多通知JOIN放大）
-- 实现A（CTE 先按 alert_id 预聚合通知，再关联区域）
WITH notify_agg AS (
    SELECT alert_id,
           COUNT(*) AS notify_cnt,
           SUM(CASE WHEN receive_status = 'READ' THEN 1 ELSE 0 END) AS read_cnt
    FROM alert_notification
    GROUP BY alert_id
)
SELECT r.region_id, r.region_name,
       COUNT(a.alert_id) AS total_alerts,
       SUM(CASE WHEN a.handle_status <> 'CLOSED' THEN 1 ELSE 0 END) AS open_alerts,
       COALESCE(SUM(na.notify_cnt), 0) AS total_notifies,
       COALESCE(ROUND(100.0 * SUM(na.read_cnt) / NULLIF(SUM(na.notify_cnt), 0), 2), 0.00) AS read_rate_pct
FROM forest_region r
LEFT JOIN alert_record a ON r.region_id = a.region_id
LEFT JOIN notify_agg na  ON a.alert_id  = na.alert_id
GROUP BY r.region_id, r.region_name
ORDER BY total_alerts DESC, r.region_id ASC;

-- 实现B（3表直接 LEFT JOIN + COUNT DISTINCT 去重计数 + 条件统计已读率）
SELECT r.region_id, r.region_name,
       COUNT(DISTINCT a.alert_id) AS total_alerts,
       COUNT(DISTINCT CASE WHEN a.handle_status <> 'CLOSED' THEN a.alert_id END) AS open_alerts,
       COUNT(n.notify_id) AS total_notifies,
       COALESCE(ROUND(100.0 * SUM(CASE WHEN n.receive_status = 'READ' THEN 1 ELSE 0 END) / NULLIF(COUNT(n.notify_id), 0), 2), 0.00) AS read_rate_pct
FROM forest_region r
LEFT JOIN alert_record a       ON r.region_id = a.region_id
LEFT JOIN alert_notification n ON a.alert_id  = n.alert_id
GROUP BY r.region_id, r.region_name
ORDER BY total_alerts DESC, r.region_id ASC;

-- Q2-3：追踪所有发生过级别升级的直接父子升级关系（任意深度树结构下 A/B 严格等价）
-- 实现A（直接自连接：按 parent_alert_id 关联父预警与升级后预警的级别与时间）
SELECT p.alert_id       AS parent_alert_id,
       c.alert_id       AS upgraded_id,
       r.region_name,
       rl_p.alert_level AS parent_level,
       rl_c.alert_level AS upgraded_level,
       c.upgrade_seq,
       p.triggered_at   AS parent_time,
       c.triggered_at   AS upgraded_time
FROM alert_record c
INNER JOIN alert_record p   ON c.parent_alert_id = p.alert_id
INNER JOIN forest_region r  ON c.region_id       = r.region_id
INNER JOIN alert_rule rl_p  ON p.rule_id         = rl_p.rule_id
INNER JOIN alert_rule rl_c  ON c.rule_id         = rl_c.rule_id
ORDER BY c.triggered_at DESC, c.alert_id DESC;

-- 实现B（递归CTE自根向下遍历任意深度升级链，输出全部直接父子升级边）
WITH RECURSIVE alert_chain AS (
    SELECT alert_id, parent_alert_id, region_id, rule_id, upgrade_seq, triggered_at
    FROM alert_record
    WHERE parent_alert_id IS NULL
    UNION ALL
    SELECT a.alert_id, a.parent_alert_id, a.region_id, a.rule_id, a.upgrade_seq, a.triggered_at
    FROM alert_record a
    INNER JOIN alert_chain ac ON a.parent_alert_id = ac.alert_id
)
SELECT p.alert_id       AS parent_alert_id,
       ac.alert_id      AS upgraded_id,
       r.region_name,
       rl_p.alert_level AS parent_level,
       rl_c.alert_level AS upgraded_level,
       ac.upgrade_seq,
       p.triggered_at   AS parent_time,
       ac.triggered_at  AS upgraded_time
FROM alert_chain ac
INNER JOIN alert_record p  ON ac.parent_alert_id = p.alert_id
INNER JOIN forest_region r ON ac.region_id       = r.region_id
INNER JOIN alert_rule rl_p ON p.rule_id          = rl_p.rule_id
INNER JOIN alert_rule rl_c ON ac.rule_id         = rl_c.rule_id
WHERE ac.parent_alert_id IS NOT NULL
ORDER BY ac.triggered_at DESC, ac.alert_id DESC;

-- ============================================================================
-- 业务线 3：资源管理（3条关键SQL，每条2种等价实现）
-- ============================================================================

-- Q3-1：按区域、资源类型、生长状态汇总林草资源规模及占全库同类资源总量比例
-- 实现A（窗口函数 SUM OVER 计算全库同类占比）
SELECT r.region_name, fr.resource_type, fr.growth_stage, fr.measure_unit,
       SUM(fr.quantity_or_area) AS amount_sum,
       ROUND(100.0 * SUM(fr.quantity_or_area) /
             SUM(SUM(fr.quantity_or_area)) OVER (PARTITION BY fr.resource_type), 2) AS type_share_pct
FROM forestry_resource fr
INNER JOIN forest_region r ON fr.region_id = r.region_id
GROUP BY r.region_name, fr.resource_type, fr.growth_stage, fr.measure_unit
ORDER BY fr.resource_type ASC, amount_sum DESC, r.region_name ASC, fr.growth_stage ASC;

-- 实现B（派生子查询汇总全库同类总量再关联求占比）
SELECT r.region_name, fr.resource_type, fr.growth_stage, fr.measure_unit,
       SUM(fr.quantity_or_area) AS amount_sum,
       ROUND(100.0 * SUM(fr.quantity_or_area) / tot.type_total, 2) AS type_share_pct
FROM forestry_resource fr
INNER JOIN forest_region r ON fr.region_id = r.region_id
INNER JOIN (
    SELECT resource_type, SUM(quantity_or_area) AS type_total
    FROM forestry_resource
    GROUP BY resource_type
) tot ON fr.resource_type = tot.resource_type
GROUP BY r.region_name, fr.resource_type, fr.growth_stage, fr.measure_unit, tot.type_total
ORDER BY fr.resource_type ASC, amount_sum DESC, r.region_name ASC, fr.growth_stage ASC;

-- Q3-2：查询每种林草资源的最新一次变动记录及操作人（保留无日志资源，按(changed_at, change_id)唯一定位最新记录）
-- 实现A（ROW_NUMBER 窗口函数 + LEFT JOIN）
WITH ranked_log AS (
    SELECT cl.*,
           ROW_NUMBER() OVER (PARTITION BY cl.resource_id ORDER BY cl.changed_at DESC, cl.change_id DESC) AS rn
    FROM resource_change_log cl
)
SELECT fr.resource_id, fr.species_name, r.region_name, rl.change_type,
       rl.before_value, rl.after_value, rl.change_reason, rl.changed_at, u.real_name AS operator_name
FROM forestry_resource fr
INNER JOIN forest_region r ON fr.region_id       = r.region_id
LEFT  JOIN ranked_log rl   ON fr.resource_id     = rl.resource_id AND rl.rn = 1
LEFT  JOIN sys_user u      ON rl.operator_user_id = u.user_id
ORDER BY rl.changed_at DESC, fr.resource_id ASC;

-- 实现B（NOT EXISTS 反连接定位每项资源唯一最新日志 + LEFT JOIN，不使用窗口函数）
SELECT fr.resource_id, fr.species_name, r.region_name, cl.change_type,
       cl.before_value, cl.after_value, cl.change_reason, cl.changed_at, u.real_name AS operator_name
FROM forestry_resource fr
INNER JOIN forest_region r ON fr.region_id = r.region_id
LEFT  JOIN resource_change_log cl
       ON fr.resource_id = cl.resource_id
      AND NOT EXISTS (
          SELECT 1
          FROM resource_change_log cl2
          WHERE cl2.resource_id = cl.resource_id
            AND (
                cl2.changed_at > cl.changed_at
                OR (cl2.changed_at = cl.changed_at AND cl2.change_id > cl.change_id)
            )
      )
LEFT  JOIN sys_user u ON cl.operator_user_id = u.user_id
ORDER BY cl.changed_at DESC, fr.resource_id ASC;

-- Q3-3：统计净增长量为正的资源及其变动频次（HAVING vs 外层 WHERE）
-- 实现A（GROUP BY + HAVING）
SELECT fr.resource_id, fr.species_name, fr.measure_unit,
       COUNT(cl.change_id) AS change_cnt,
       SUM(COALESCE(cl.after_value, 0) - COALESCE(cl.before_value, 0)) AS net_delta
FROM forestry_resource fr
INNER JOIN resource_change_log cl ON fr.resource_id = cl.resource_id
GROUP BY fr.resource_id, fr.species_name, fr.measure_unit
HAVING net_delta > 0
ORDER BY net_delta DESC, fr.resource_id ASC;

-- 实现B（子查询聚合 + 外层 WHERE 过滤）
SELECT sub.resource_id, sub.species_name, sub.measure_unit, sub.change_cnt, sub.net_delta
FROM (
    SELECT fr.resource_id, fr.species_name, fr.measure_unit,
           COUNT(cl.change_id) AS change_cnt,
           SUM(COALESCE(cl.after_value, 0) - COALESCE(cl.before_value, 0)) AS net_delta
    FROM forestry_resource fr
    INNER JOIN resource_change_log cl ON fr.resource_id = cl.resource_id
    GROUP BY fr.resource_id, fr.species_name, fr.measure_unit
) sub
WHERE sub.net_delta > 0
ORDER BY sub.net_delta DESC, sub.resource_id ASC;

-- ============================================================================
-- 业务线 4：设备管理（3条关键SQL，每条2种等价实现）
-- ============================================================================

-- Q4-1：统计全区（保留无设备区域）设备数、异常心跳条数、维护工单数、维护总成本与工单加权平均维护耗时
-- 实现A（设备粒度CTE预聚合防笛卡尔积放大 + 工单总分钟数加权求平均时长）
WITH fault_agg AS (
    SELECT device_id, COUNT(*) AS abnormal_hb_cnt
    FROM device_status_data
    WHERE run_status IN ('FAULT', 'OFFLINE')
    GROUP BY device_id
),
maint_agg AS (
    SELECT device_id,
           COUNT(*) AS maint_cnt,
           SUM(maintenance_cost) AS maint_cost,
           SUM(TIMESTAMPDIFF(MINUTE, dispatched_at, maintained_at)) AS total_maint_mins
    FROM device_maintenance
    GROUP BY device_id
)
SELECT r.region_id, r.region_name,
       COUNT(da.device_id)                    AS device_cnt,
       COALESCE(SUM(fa.abnormal_hb_cnt), 0)   AS abnormal_heartbeat_cnt,
       COALESCE(SUM(ma.maint_cnt), 0)         AS total_maint_cnt,
       COALESCE(SUM(ma.maint_cost), 0.00)     AS total_maint_cost,
       ROUND(COALESCE(SUM(ma.total_maint_mins) / NULLIF(SUM(ma.maint_cnt), 0) / 60.0, 0.00), 2) AS avg_maint_hours
FROM forest_region r
LEFT JOIN device_archive da ON r.region_id  = da.region_id
LEFT JOIN fault_agg fa      ON da.device_id = fa.device_id
LEFT JOIN maint_agg ma      ON da.device_id = ma.device_id
GROUP BY r.region_id, r.region_name
ORDER BY total_maint_cost DESC, r.region_id ASC;

-- 实现B（区域粒度独立派生子查询汇总 + 与视图 v_dev_maintenance_cost 同源指标核对）
SELECT r.region_id, r.region_name,
       COALESCE(dev_r.device_cnt, 0)             AS device_cnt,
       COALESCE(hb_r.abnormal_heartbeat_cnt, 0)  AS abnormal_heartbeat_cnt,
       COALESCE(mt_r.total_maint_cnt, 0)         AS total_maint_cnt,
       COALESCE(mt_r.total_maint_cost, 0.00)     AS total_maint_cost,
       COALESCE(mt_r.avg_maint_hours, 0.00)      AS avg_maint_hours
FROM forest_region r
LEFT JOIN (
    SELECT region_id, COUNT(*) AS device_cnt
    FROM device_archive
    GROUP BY region_id
) dev_r ON r.region_id = dev_r.region_id
LEFT JOIN (
    SELECT da.region_id, COUNT(*) AS abnormal_heartbeat_cnt
    FROM device_status_data ds
    INNER JOIN device_archive da ON ds.device_id = da.device_id
    WHERE ds.run_status IN ('FAULT', 'OFFLINE')
    GROUP BY da.region_id
) hb_r ON r.region_id = hb_r.region_id
LEFT JOIN (
    SELECT da.region_id,
           COUNT(dm.maintenance_id)                 AS total_maint_cnt,
           COALESCE(SUM(dm.maintenance_cost), 0.00) AS total_maint_cost,
           ROUND(COALESCE(SUM(TIMESTAMPDIFF(MINUTE, dm.dispatched_at, dm.maintained_at)) / NULLIF(COUNT(dm.maintenance_id), 0) / 60.0, 0.00), 2) AS avg_maint_hours
    FROM device_maintenance dm
    INNER JOIN device_archive da ON dm.device_id = da.device_id
    GROUP BY da.region_id
) mt_r ON r.region_id = mt_r.region_id
ORDER BY total_maint_cost DESC, r.region_id ASC;

-- Q4-2：查找当前存在故障/离线，或移动设备最新一次心跳电量低于20%的待维保设备（每台设备仅输出1行）
-- 实现A（ROW_NUMBER 取每台设备最新心跳 + 单表多条件过滤）
WITH latest_ds AS (
    SELECT ds.device_id, ds.battery_pct, ds.signal_strength,
           ROW_NUMBER() OVER (PARTITION BY ds.device_id ORDER BY ds.collect_at DESC, ds.status_id DESC) AS rn
    FROM device_status_data ds
)
SELECT da.device_id, da.device_name, r.region_name, da.current_status,
       lds.battery_pct     AS latest_battery_pct,
       lds.signal_strength AS latest_signal_dbm,
       u.real_name         AS installer_name
FROM device_archive da
INNER JOIN forest_region r ON da.region_id         = r.region_id
INNER JOIN sys_user u      ON da.installer_user_id = u.user_id
LEFT  JOIN latest_ds lds   ON da.device_id         = lds.device_id AND lds.rn = 1
WHERE da.current_status IN ('FAULT', 'OFFLINE')
   OR (da.is_mobile = 1 AND lds.battery_pct < 20)
ORDER BY da.device_id ASC;

-- 实现B（UNION 拆分两个独立条件分支 + NOT EXISTS 定位最新心跳，自动去重）
SELECT *
FROM (
    SELECT da.device_id, da.device_name, r.region_name, da.current_status,
           ds.battery_pct     AS latest_battery_pct,
           ds.signal_strength AS latest_signal_dbm,
           u.real_name        AS installer_name
    FROM device_archive da
    INNER JOIN forest_region r ON da.region_id         = r.region_id
    INNER JOIN sys_user u      ON da.installer_user_id = u.user_id
    LEFT  JOIN device_status_data ds
           ON da.device_id = ds.device_id
          AND NOT EXISTS (
              SELECT 1 FROM device_status_data ds2
              WHERE ds2.device_id = ds.device_id
                AND (ds2.collect_at > ds.collect_at OR (ds2.collect_at = ds.collect_at AND ds2.status_id > ds.status_id))
          )
    WHERE da.current_status IN ('FAULT', 'OFFLINE')
    UNION
    SELECT da.device_id, da.device_name, r.region_name, da.current_status,
           ds.battery_pct     AS latest_battery_pct,
           ds.signal_strength AS latest_signal_dbm,
           u.real_name        AS installer_name
    FROM device_archive da
    INNER JOIN forest_region r ON da.region_id         = r.region_id
    INNER JOIN sys_user u      ON da.installer_user_id = u.user_id
    INNER JOIN device_status_data ds
           ON da.device_id = ds.device_id
          AND NOT EXISTS (
              SELECT 1 FROM device_status_data ds2
              WHERE ds2.device_id = ds.device_id
                AND (ds2.collect_at > ds.collect_at OR (ds2.collect_at = ds.collect_at AND ds2.status_id > ds.status_id))
          )
    WHERE da.is_mobile = 1 AND ds.battery_pct < 20
) u_res
ORDER BY u_res.device_id ASC;

-- Q4-3：查询累计维护费用排名前5名（含并列排名）的设备及其维护次数与费用
-- 实现A（DENSE_RANK 窗口函数 + 外层取前5名）
WITH dev_cost AS (
    SELECT da.device_id, da.device_name, da.device_type, r.region_name,
           COUNT(dm.maintenance_id)                 AS maint_cnt,
           COALESCE(SUM(dm.maintenance_cost), 0.00) AS total_cost,
           DENSE_RANK() OVER (ORDER BY COALESCE(SUM(dm.maintenance_cost), 0.00) DESC) AS cost_rank
    FROM device_archive da
    INNER JOIN forest_region r       ON da.region_id = r.region_id
    LEFT  JOIN device_maintenance dm ON da.device_id = dm.device_id
    GROUP BY da.device_id, da.device_name, da.device_type, r.region_name
)
SELECT device_id, device_name, device_type, region_name, maint_cnt, total_cost, cost_rank
FROM dev_cost
WHERE cost_rank <= 5
ORDER BY cost_rank ASC, device_id ASC;

-- 实现B（衍生表聚合 + COUNT DISTINCT 相关子查询计算密集排名并筛选前5名）
SELECT ranked.device_id, ranked.device_name, ranked.device_type, ranked.region_name,
       ranked.maint_cnt, ranked.total_cost, ranked.cost_rank
FROM (
    SELECT d1.device_id, d1.device_name, d1.device_type, d1.region_name,
           d1.maint_cnt, d1.total_cost,
           1 + (
               SELECT COUNT(DISTINCT d2.total_cost)
               FROM (
                   SELECT da2.device_id, COALESCE(SUM(dm2.maintenance_cost), 0.00) AS total_cost
                   FROM device_archive da2
                   LEFT JOIN device_maintenance dm2 ON da2.device_id = dm2.device_id
                   GROUP BY da2.device_id
               ) d2
               WHERE d2.total_cost > d1.total_cost
           ) AS cost_rank
    FROM (
        SELECT da.device_id, da.device_name, da.device_type, r.region_name,
               COUNT(dm.maintenance_id)                 AS maint_cnt,
               COALESCE(SUM(dm.maintenance_cost), 0.00) AS total_cost
        FROM device_archive da
        INNER JOIN forest_region r       ON da.region_id = r.region_id
        LEFT  JOIN device_maintenance dm ON da.device_id = dm.device_id
        GROUP BY da.device_id, da.device_name, da.device_type, r.region_name
    ) d1
) ranked
WHERE ranked.cost_rank <= 5
ORDER BY ranked.cost_rank ASC, ranked.device_id ASC;

-- ============================================================================
-- 业务线 5：统计分析（3条关键SQL，每条2种等价实现）
-- ============================================================================

-- Q5-1：统计各报表模板的审核状态、历史生成次数、最近生成时间及最近生成人（按(generated_at, report_id)确定最新记录）
-- 实现A（ROW_NUMBER 窗口函数 CTE + LEFT JOIN）
WITH latest_rep AS (
    SELECT gr.template_id, gr.generator_user_id,
           ROW_NUMBER() OVER (PARTITION BY gr.template_id ORDER BY gr.generated_at DESC, gr.report_id DESC) AS rn
    FROM generated_report gr
)
SELECT rt.template_id, rt.report_name, rt.generate_cycle, rt.is_approved,
       COUNT(gr.report_id)              AS generated_cnt,
       MAX(gr.generated_at)             AS latest_generated_at,
       COALESCE(u.real_name, '尚未生成') AS latest_generator
FROM report_template rt
LEFT JOIN generated_report gr ON rt.template_id = gr.template_id
LEFT JOIN latest_rep lr       ON rt.template_id = lr.template_id AND lr.rn = 1
LEFT JOIN sys_user u          ON lr.generator_user_id = u.user_id
GROUP BY rt.template_id, rt.report_name, rt.generate_cycle, rt.is_approved, u.real_name
ORDER BY generated_cnt DESC, rt.template_id ASC;

-- 实现B（相关标量子查询统计生成次数与最近生成人）
SELECT rt.template_id, rt.report_name, rt.generate_cycle, rt.is_approved,
       (SELECT COUNT(*) FROM generated_report gr WHERE gr.template_id = rt.template_id) AS generated_cnt,
       (SELECT MAX(gr.generated_at) FROM generated_report gr WHERE gr.template_id = rt.template_id) AS latest_generated_at,
       COALESCE((
           SELECT u.real_name
           FROM generated_report gr2
           INNER JOIN sys_user u ON gr2.generator_user_id = u.user_id
           WHERE gr2.template_id = rt.template_id
           ORDER BY gr2.generated_at DESC, gr2.report_id DESC
           LIMIT 1
       ), '尚未生成') AS latest_generator
FROM report_template rt
ORDER BY generated_cnt DESC, rt.template_id ASC;

-- Q5-2：跨全部业务线的区域综合运营累计看板（含传感、设备、异常设备、累计预警、未结案预警及公众反馈）
-- 实现A（多域预聚合CTE + 主表LEFT JOIN）
WITH sensor_c AS (
    SELECT region_id, COUNT(*) AS sensor_cnt
    FROM sensor GROUP BY region_id
),
dev_c AS (
    SELECT region_id,
           COUNT(*) AS dev_cnt,
           SUM(CASE WHEN current_status <> 'NORMAL' THEN 1 ELSE 0 END) AS abnormal_dev_cnt
    FROM device_archive GROUP BY region_id
),
alert_c AS (
    SELECT region_id,
           COUNT(*) AS alert_cnt,
           SUM(CASE WHEN handle_status <> 'CLOSED' THEN 1 ELSE 0 END) AS open_cnt
    FROM alert_record GROUP BY region_id
),
fb_c AS (
    SELECT region_id, COUNT(*) AS feedback_cnt
    FROM public_feedback GROUP BY region_id
)
SELECT r.region_id, r.region_name, r.region_type, u.real_name AS manager_name,
       COALESCE(sc.sensor_cnt, 0)       AS sensor_cnt,
       COALESCE(dc.dev_cnt, 0)          AS device_cnt,
       COALESCE(dc.abnormal_dev_cnt, 0) AS abnormal_device_cnt,
       COALESCE(ac.alert_cnt, 0)        AS total_alert_cnt,
       COALESCE(ac.open_cnt, 0)         AS open_alert_cnt,
       COALESCE(fc.feedback_cnt, 0)     AS public_feedback_cnt
FROM forest_region r
INNER JOIN sys_user u  ON r.manager_user_id = u.user_id
LEFT  JOIN sensor_c sc ON r.region_id = sc.region_id
LEFT  JOIN dev_c dc    ON r.region_id = dc.region_id
LEFT  JOIN alert_c ac  ON r.region_id = ac.region_id
LEFT  JOIN fb_c fc     ON r.region_id = fc.region_id
ORDER BY total_alert_cnt DESC, r.region_id ASC;

-- 实现B（复用综合KPI视图 v_stat_region_kpi 并补充基础信息、设备总数与公众反馈计数）
SELECT k.region_id, k.region_name, r.region_type, u.real_name AS manager_name,
       k.sensor_cnt,
       (SELECT COUNT(*) FROM device_archive da WHERE da.region_id = k.region_id) AS device_cnt,
       k.abnormal_device_cnt,
       k.total_alert_cnt,
       k.open_alert_cnt,
       (SELECT COUNT(*) FROM public_feedback fb WHERE fb.region_id = k.region_id) AS public_feedback_cnt
FROM v_stat_region_kpi k
INNER JOIN forest_region r ON k.region_id       = r.region_id
INNER JOIN sys_user u      ON r.manager_user_id = u.user_id
ORDER BY k.total_alert_cnt DESC, k.region_id ASC;

-- Q5-3：按护林员统计其当前辖区内处理的预警数、结案数、预警结案率(%)、设备维护次数与维护总成本（绩效考核）
-- 实现A（分域CTE按当前辖区 manager_user_id 关联过滤 + 结案率计算）
WITH alert_perf AS (
    SELECT a.handler_user_id AS uid,
           COUNT(*) AS handled_alerts,
           SUM(CASE WHEN a.handle_status = 'CLOSED' THEN 1 ELSE 0 END) AS closed_alerts
    FROM alert_record a
    INNER JOIN forest_region r ON a.region_id = r.region_id
    WHERE a.handler_user_id IS NOT NULL
      AND r.manager_user_id = a.handler_user_id
    GROUP BY a.handler_user_id
),
maint_perf AS (
    SELECT dm.maintainer_user_id AS uid,
           COUNT(*) AS maint_tasks,
           SUM(dm.maintenance_cost) AS maint_cost
    FROM device_maintenance dm
    INNER JOIN device_archive da ON dm.device_id = da.device_id
    INNER JOIN forest_region r   ON da.region_id = r.region_id
    WHERE r.manager_user_id = dm.maintainer_user_id
    GROUP BY dm.maintainer_user_id
)
SELECT u.user_id, u.real_name,
       COALESCE(ap.handled_alerts, 0) AS handled_alerts,
       COALESCE(ap.closed_alerts, 0)  AS closed_alerts,
       COALESCE(ROUND(100.0 * ap.closed_alerts / NULLIF(ap.handled_alerts, 0), 2), 0.00) AS closed_rate_pct,
       COALESCE(mp.maint_tasks, 0)    AS maint_tasks,
       COALESCE(mp.maint_cost, 0.00)  AS total_maint_cost
FROM sys_user u
INNER JOIN sys_role sr    ON u.role_id = sr.role_id
LEFT  JOIN alert_perf ap  ON u.user_id = ap.uid
LEFT  JOIN maint_perf mp  ON u.user_id = mp.uid
WHERE sr.role_code = 'RANGER'
ORDER BY handled_alerts DESC, maint_tasks DESC, u.user_id ASC;

-- 实现B（相关标量子查询按当前辖区过滤 + 外层统一计算结案率与确定性排序）
SELECT sub.user_id, sub.real_name,
       sub.handled_alerts, sub.closed_alerts,
       COALESCE(ROUND(100.0 * sub.closed_alerts / NULLIF(sub.handled_alerts, 0), 2), 0.00) AS closed_rate_pct,
       sub.maint_tasks, sub.total_maint_cost
FROM (
    SELECT u.user_id, u.real_name,
           (SELECT COUNT(*)
            FROM alert_record a
            INNER JOIN forest_region r ON a.region_id = r.region_id
            WHERE a.handler_user_id = u.user_id AND r.manager_user_id = u.user_id) AS handled_alerts,
           (SELECT COUNT(*)
            FROM alert_record a
            INNER JOIN forest_region r ON a.region_id = r.region_id
            WHERE a.handler_user_id = u.user_id AND r.manager_user_id = u.user_id AND a.handle_status = 'CLOSED') AS closed_alerts,
           (SELECT COUNT(*)
            FROM device_maintenance dm
            INNER JOIN device_archive da ON dm.device_id = da.device_id
            INNER JOIN forest_region r   ON da.region_id = r.region_id
            WHERE dm.maintainer_user_id = u.user_id AND r.manager_user_id = u.user_id) AS maint_tasks,
           COALESCE((
               SELECT SUM(dm.maintenance_cost)
               FROM device_maintenance dm
               INNER JOIN device_archive da ON dm.device_id = da.device_id
               INNER JOIN forest_region r   ON da.region_id = r.region_id
               WHERE dm.maintainer_user_id = u.user_id AND r.manager_user_id = u.user_id
           ), 0.00) AS total_maint_cost
    FROM sys_user u
    INNER JOIN sys_role sr ON u.role_id = sr.role_id
    WHERE sr.role_code = 'RANGER'
) sub
ORDER BY sub.handled_alerts DESC, sub.maint_tasks DESC, sub.user_id ASC;
