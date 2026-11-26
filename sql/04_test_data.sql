-- ============================================================================
-- 智慧林草系统（Smart Forestry System）
-- 脚本 04_test_data.sql：覆盖全部业务表的测试数据（每表均 >= 10 条真实业务记录）
--                        含正常值、边界值（如38.00℃、20.00%、100.00%、无风0.00m/s）与INVALID异常值
-- 注：插入 alert_record 会自动激活 TRG2 写入 alert_notification；
--     插入 INVALID 监测数据会激活 TRG1 写入 sys_audit_log；
--     插入 FAULT/OFFLINE 设备状态会激活 TRG4 写入 sys_audit_log。
-- ============================================================================

USE smart_forestry;

-- 1. 实时环境监测数据（20条，覆盖正常、高温/低湿边界、0.00m/s与100%边界、图像路径、INVALID异常）
INSERT INTO env_monitor_data (sensor_id, collect_at, monitor_type, metric_value, image_path, data_status) VALUES
('SEN-001', '2026-11-20 08:00:00', 'TEMP',     16.50, NULL, 'VALID'),
('SEN-001', '2026-11-20 14:00:00', 'TEMP',     38.00, NULL, 'VALID'),   -- 边界值：正好触发 RULE-F02 (>=38℃)
('SEN-001', '2026-11-21 14:00:00', 'TEMP',     42.50, NULL, 'VALID'),   -- 严重高温触发 RULE-F03 (>=42℃)
('SEN-001', '2026-11-22 10:00:00', 'TEMP',     -5.20, NULL, 'INVALID'), -- 低温漂移标记无效（触发TRG1审计）
('SEN-002', '2026-11-20 08:00:00', 'HUMIDITY', 54.20, NULL, 'VALID'),
('SEN-002', '2026-11-20 14:00:00', 'HUMIDITY', 20.00, NULL, 'VALID'),   -- 边界值：正好触发 RULE-D02 (<=20%)
('SEN-002', '2026-11-21 14:00:00', 'HUMIDITY', 11.50, NULL, 'VALID'),   -- 严重低湿触发 RULE-D03 (<=12%)
('SEN-002', '2026-11-22 06:00:00', 'HUMIDITY', 100.00,NULL, 'VALID'),   -- 上边界：雨雾饱和 100%
('SEN-003', '2026-11-20 14:05:00', 'SMOKE',    12.40, NULL, 'VALID'),
('SEN-003', '2026-11-21 15:10:00', 'SMOKE',    95.60, NULL, 'VALID'),   -- 烟雾超标触发 RULE-F04 (>=80ppm)
('SEN-004', '2026-11-20 13:00:00', 'TEMP',     36.20, NULL, 'VALID'),
('SEN-004', '2026-11-23 13:00:00', 'TEMP',     39.40, NULL, 'VALID'),
('SEN-005', '2026-11-20 13:00:00', 'HUMIDITY', 18.80, NULL, 'VALID'),
('SEN-006', '2026-11-22 16:00:00', 'WIND',     15.80, NULL, 'VALID'),
('SEN-006', '2026-11-23 17:00:00', 'WIND',     22.30, NULL, 'VALID'),
('SEN-007', '2026-11-21 09:00:00', 'IMAGE',    NULL,  '/archive/img/2026/11/21/reg_f05_0900.jpg', 'VALID'),
('SEN-007', '2026-11-22 09:00:00', 'IMAGE',    NULL,  '/archive/img/2026/11/22/reg_f05_0900.jpg', 'INVALID'),
('SEN-008', '2026-11-24 12:00:00', 'TEMP',     14.20, NULL, 'VALID'),
('SEN-009', '2026-11-24 13:00:00', 'HUMIDITY', 19.50, NULL, 'VALID'),
('SEN-011', '2026-11-25 11:00:00', 'WIND',     0.00,  NULL, 'VALID');   -- 下边界：无风 0.00m/s

-- 2. 灾害预警记录（12条，包含已结案/处理中/未处理、含3条预警升级边；每插入1条将由TRG2自动生成通知记录）
INSERT INTO alert_record
    (alert_id, rule_id, region_id, parent_alert_id, upgrade_seq, triggered_at, dedup_window, alert_content, handle_status, handler_user_id, handled_at, handle_result)
VALUES
(1,  'RULE-F02', 'REG-F01', NULL, 0, '2026-11-20 14:00:00', '2026-11-20 14', '鹫峰东坡油松区温度达38.0℃触发较重火险预警',     'CLOSED',     5, '2026-11-20 16:20:00', '已巡查周边林缘，无明火隐患'),
(2,  'RULE-F03', 'REG-F01', 1,    1, '2026-11-21 14:00:00', '2026-11-21 14', '鹫峰东坡油松区持续高温42.5℃，由预警#1升级为严重', 'CLOSED',     5, '2026-11-21 15:30:00', '启动林区封山防火巡逻与喷淋降温'),
(3,  'RULE-D02', 'REG-F01', NULL, 0, '2026-11-20 14:01:00', '2026-11-20 14', '鹫峰东坡油松区空气湿度降至20.0%触发旱情预警',     'CLOSED',     5, '2026-11-20 17:10:00', '完成局部灌溉补水'),
(4,  'RULE-D03', 'REG-F01', 3,    1, '2026-11-21 14:02:00', '2026-11-21 14', '鹫峰东坡湿度降至11.5%，升级为严重旱情预警',       'PROCESSING', 5, NULL,                  '正在调配移动洒水车作业'),
(5,  'RULE-F04', 'REG-F02', NULL, 0, '2026-11-21 15:10:00', '2026-11-21 15', '西沟侧柏区烟雾浓度95.6ppm，疑似林下火点',         'CLOSED',     5, '2026-11-21 16:05:00', '现场扑灭村民违规焚烧枯枝火点并宣教'),
(6,  'RULE-F01', 'REG-F03', NULL, 0, '2026-11-20 13:00:00', '2026-11-20 13', '塞罕坝落叶松一区温度36.2℃触发一般火险预警',       'CLOSED',     6, '2026-11-20 15:40:00', '护林员复核正常，加强午后巡查'),
(7,  'RULE-F02', 'REG-F03', NULL, 0, '2026-11-23 13:00:00', '2026-11-23 13', '塞罕坝落叶松一区温度39.4℃触发较重火险预警',       'CLOSED',     6, '2026-11-23 18:10:00', '超时处置：道路积雪抢通后完成排查'),
(8,  'RULE-D02', 'REG-F03', NULL, 0, '2026-11-20 13:05:00', '2026-11-20 13', '塞罕坝落叶松一区湿度18.8%触发中度旱情预警',       'CLOSED',     6, '2026-11-20 16:00:00', '已纳入本周防旱简报'),
(9,  'RULE-S01', 'REG-F04', NULL, 0, '2026-11-22 16:00:00', '2026-11-22 16', '塞罕坝樟子松二区瞬时风速15.8m/s触发大风预警',     'CLOSED',     6, '2026-11-22 19:00:00', '检查林道倒伏枝条并清理'),
(10, 'RULE-S02', 'REG-F04', 9,    1, '2026-11-23 17:00:00', '2026-11-23 17', '塞罕坝樟子松二区瞬时风速22.3m/s触发严重大风预警', 'PROCESSING', 6, NULL,                  '已暂停高空监测作业，人员避险'),
(11, 'RULE-D02', 'REG-G01', NULL, 0, '2026-11-24 13:00:00', '2026-11-24 13', '丰宁天然草甸区土壤湿度19.5%触发中度旱情预警',     'PENDING',    NULL, NULL,               NULL),
(12, 'RULE-F01', 'REG-G02', NULL, 0, '2026-11-25 14:00:00', '2026-11-25 14', '锡林郭勒羊草草原温度35.8℃触发一般火险预警',       'PENDING',    NULL, NULL,               NULL);

-- 更新部分由TRG2自动生成的通知记录状态为已读/已送达，体现真实通知回执追踪
UPDATE alert_notification SET receive_status = 'READ',      confirmed_at = DATE_ADD(sent_at, INTERVAL 5 MINUTE) WHERE alert_id IN (1,2,3,5,6,7,8,9);
UPDATE alert_notification SET receive_status = 'DELIVERED', confirmed_at = DATE_ADD(sent_at, INTERVAL 2 MINUTE) WHERE alert_id IN (4,10);
-- 额外为严重预警追加系统站内信通知（共14条通知记录）
INSERT INTO alert_notification (alert_id, receiver_user_id, notify_channel, receive_status, confirmed_at) VALUES
(2,  11, 'SYSTEM_MSG', 'READ', NOW()),
(5,  11, 'SYSTEM_MSG', 'READ', NOW());

-- 3. 林草资源信息（12条：7条树木按株统计，5条草地按公顷统计，覆盖幼苗/成长期/成熟期）
INSERT INTO forestry_resource
    (resource_id, resource_type, region_id, species_name, quantity_or_area, measure_unit, growth_stage, planted_date)
VALUES
('RES-T001', 'TREE',      'REG-F01', '华北油松',     18500.00, '株',   'MATURE',   '2012-04-12'),
('RES-T002', 'TREE',      'REG-F01', '栓皮栎',        6200.00, '株',   'GROWING',  '2019-03-25'),
('RES-T003', 'TREE',      'REG-F02', '北京侧柏',     14300.00, '株',   'MATURE',   '2010-04-08'),
('RES-T004', 'TREE',      'REG-F03', '华北落叶松',   46800.00, '株',   'MATURE',   '2008-05-01'),
('RES-T005', 'TREE',      'REG-F04', '樟子松',       32500.00, '株',   'GROWING',  '2018-04-20'),
('RES-T006', 'TREE',      'REG-F05', '蒙古栎与白桦', 21400.00, '株',   'SEEDLING', '2024-04-15'),
('RES-T007', 'TREE',      'REG-F06', '兴安落叶松',   54000.00, '株',   'MATURE',   '2005-05-10'),
('RES-G001', 'GRASSLAND', 'REG-G01', '冷蒿与披碱草',  1280.50, '公顷', 'GROWING',  '2020-05-12'),
('RES-G002', 'GRASSLAND', 'REG-G01', '紫花苜蓿人工草', 460.00, '公顷', 'SEEDLING', '2025-04-18'),
('RES-G003', 'GRASSLAND', 'REG-G02', '克氏针茅羊草',  2950.00, '公顷', 'MATURE',   '2015-05-01'),
('RES-G004', 'GRASSLAND', 'REG-G03', '贝加尔针茅草甸',2410.00, '公顷', 'MATURE',   '2014-05-20'),
('RES-G005', 'GRASSLAND', 'REG-G04', '沙打旺护坡草地', 890.20, '公顷', 'GROWING',  '2022-04-28');

-- 4. 林草资源变动留痕记录（12条，覆盖新增/减少/状态更新）
INSERT INTO resource_change_log
    (resource_id, change_type, before_value, after_value, change_reason, changed_at, operator_user_id)
VALUES
('RES-T001', 'ADD',          18000.00, 18500.00, '春季补植500株油松成活验收',         '2026-04-20 10:00:00', 3),
('RES-T002', 'STAGE_UPDATE',  6200.00,  6200.00, '年度普查由幼苗期晋升为成长期',       '2026-05-15 11:20:00', 5),
('RES-T003', 'REDUCE',       14420.00, 14300.00, '清理风倒枯死侧柏120株',             '2026-06-10 14:00:00', 5),
('RES-T004', 'ADD',          45800.00, 46800.00, '塞罕坝一区抚育补栽落叶松1000株',     '2026-05-22 09:30:00', 6),
('RES-T005', 'REDUCE',       32650.00, 32500.00, '松毛虫局部受灾伐除病木150株',        '2026-07-18 16:15:00', 6),
('RES-T006', 'ADD',          19400.00, 21400.00, '雾灵山生态修复项目新植2000株幼苗',   '2026-04-30 15:00:00', 7),
('RES-T007', 'STAGE_UPDATE', 54000.00, 54000.00, '完成秋季林木成熟度复核归档',         '2026-09-12 10:40:00', 3),
('RES-G001', 'ADD',           1200.50,  1280.50, '丰宁草甸围栏封育新增有效草地80公顷', '2026-06-25 09:00:00', 8),
('RES-G002', 'ADD',            360.00,   460.00, '人工补播紫花苜蓿100公顷',           '2026-05-10 13:45:00', 4),
('RES-G003', 'REDUCE',        3010.00,  2950.00, '轻度沙化退化核减60公顷',             '2026-08-20 11:10:00', 8),
('RES-G004', 'STAGE_UPDATE',  2410.00,  2410.00, '秋季打草期生态评估确认成熟稳定',     '2026-09-05 15:30:00', 4),
('RES-G005', 'ADD',            820.20,   890.20, '张北退耕还草二期新增70公顷',         '2026-07-02 10:20:00', 5);

-- 5. 设备运行状态小时级数据（14条，含正常/故障/离线，移动设备带电量，固定设备电量为NULL；故障/离线将激活TRG4）
INSERT INTO device_status_data (device_id, collect_at, run_status, battery_pct, signal_strength) VALUES
('DEV-001', '2026-11-25 08:00:00', 'NORMAL',  NULL, -62),
('DEV-001', '2026-11-25 09:00:00', 'NORMAL',  NULL, -64),
('DEV-002', '2026-11-25 08:00:00', 'NORMAL',  NULL, -66),
('DEV-003', '2026-11-25 08:00:00', 'NORMAL',  NULL, -71),
('DEV-004', '2026-11-25 08:00:00', 'NORMAL',  NULL, -68),
('DEV-005', '2026-11-25 08:00:00', 'FAULT',   NULL, -95),
('DEV-005', '2026-11-25 09:00:00', 'FAULT',   NULL, -98),
('DEV-006', '2026-11-25 08:00:00', 'NORMAL',  NULL, -70),
('DEV-007', '2026-11-25 08:00:00', 'NORMAL',  NULL, -58),
('DEV-008', '2026-11-25 08:00:00', 'NORMAL',  86,   -74),
('DEV-009', '2026-11-25 08:00:00', 'NORMAL',  72,   -79),
('DEV-010', '2026-11-25 08:00:00', 'OFFLINE', 5,    -115),
('DEV-011', '2026-11-25 08:00:00', 'NORMAL',  91,   -69),
('DEV-012', '2026-11-25 08:00:00', 'NORMAL',  64,   -73);

-- 6. 设备维护记录（12条，涵盖巡检/维修/更换，维护时间均 >= 派单时间）
INSERT INTO device_maintenance
    (device_id, maintenance_type, dispatched_at, maintained_at, maintainer_user_id, before_status, after_status, maintenance_cost, maintenance_content, maintenance_result)
VALUES
('DEV-001', 'INSPECT', '2026-09-01 08:00:00', '2026-09-01 10:30:00', 5, 'NORMAL',  'NORMAL',  120.00, '季度例行防雷与温敏探头校准',     '校准偏差<0.1℃，正常'),
('DEV-002', 'INSPECT', '2026-09-01 10:30:00', '2026-09-01 12:00:00', 5, 'NORMAL',  'NORMAL',  100.00, '清理湿度滤膜灰尘并检查接线',     '运行正常'),
('DEV-003', 'REPAIR',  '2026-09-15 09:00:00', '2026-09-15 15:20:00', 5, 'FAULT',   'NORMAL',  480.00, '更换烟雾光学检测腔与防水胶圈',   '复测报警灵敏度达标'),
('DEV-004', 'INSPECT', '2026-10-05 08:30:00', '2026-10-05 11:00:00', 6, 'NORMAL',  'NORMAL',  150.00, '入冬前低温防护壳巡检',           '密封良好'),
('DEV-005', 'REPAIR',  '2026-10-12 09:00:00', '2026-10-12 16:40:00', 6, 'FAULT',   'NORMAL',  620.00, '更换受损信号放大板',             '恢复上传，建议后续重点观察'),
('DEV-005', 'REPAIR',  '2026-11-25 10:00:00', '2026-11-25 15:00:00', 6, 'FAULT',   'FAULT',   200.00, '现场排查确认主板击穿，待换整机', '已申请备件更换'),
('DEV-006', 'INSPECT', '2026-10-18 13:00:00', '2026-10-18 14:30:00', 6, 'NORMAL',  'NORMAL',  110.00, '紧固风杯支架螺栓并涂防锈漆',     '运行平稳'),
('DEV-007', 'REPAIR',  '2026-10-22 08:00:00', '2026-10-22 14:15:00', 7, 'OFFLINE', 'NORMAL',  550.00, '更换4G物联网SIM卡并重启网关',    '图像回传恢复'),
('DEV-008', 'REPLACE', '2026-11-01 09:00:00', '2026-11-01 13:30:00', 7, 'OFFLINE', 'NORMAL',  890.00, '更换低温锂电池组与太阳能板',     '电量恢复100%'),
('DEV-009', 'INSPECT', '2026-11-05 09:00:00', '2026-11-05 11:20:00', 8, 'NORMAL',  'NORMAL',  130.00, '校验草地土壤探针深度与防水层',   '状态良好'),
('DEV-010', 'REPLACE', '2026-11-10 08:00:00', '2026-11-10 17:00:00', 8, 'FAULT',   'NORMAL', 1150.00, '整体更换被牲畜撞损的采集终端',   '重新上线正常'),
('DEV-013', 'INSPECT', '2026-11-15 09:00:00', '2026-11-15 11:30:00', 5, 'NORMAL',  'NORMAL',  260.00, '清洁红外热成像镜头并测试云台',   '夜视成像清晰');

-- 同步维护记录中晚于心跳时间的设备状态生效时间（例如 DEV-005 15:00 维护晚于 09:00 心跳）
UPDATE device_archive da
INNER JOIN (
    SELECT device_id, MAX(maintained_at) AS max_mt
    FROM device_maintenance
    GROUP BY device_id
) m ON da.device_id = m.device_id
SET da.status_updated_at = m.max_mt
WHERE da.status_updated_at IS NULL OR m.max_mt > da.status_updated_at;

-- 7. 公众异常反馈记录（10条）
INSERT INTO public_feedback
    (reporter_user_id, region_id, feedback_type, description, submitted_at, handle_status, reply_content)
VALUES
(9,  'REG-F01', 'FIRE_CLUE', '登山步道北侧闻到焦糊味，疑似有人丢弃烟头',     '2026-11-10 14:20:00', 'RESOLVED', '护林员已到场扑灭隐患，感谢反馈'),
(10, 'REG-F02', 'PEST_CLUE', '西沟入口多株侧柏枝叶泛黄并出现虫网',           '2026-11-12 10:05:00', 'VERIFIED', '已安排森防人员取样鉴定'),
(9,  'REG-G01', 'DAMAGE',    '草甸东侧木质围栏被大风吹倒约10米',             '2026-11-14 16:30:00', 'RESOLVED', '运维班组已完成围栏加固修复'),
(10, 'REG-F03', 'OTHER',     '观景台附近传感器警示牌字迹模糊',               '2026-11-16 09:40:00', 'RESOLVED', '已更换新反光警示牌'),
(9,  'REG-F05', 'PEST_CLUE', '混交林步道旁发现少量树皮蛀孔',                 '2026-11-18 11:15:00', 'VERIFIED', '已登记并纳入重点排查区域'),
(10, 'REG-G02', 'DAMAGE',    '草原监测桩倾倒，线缆裸露',                     '2026-11-19 15:00:00', 'RESOLVED', '技术人员已扶正并做好套管防护'),
(9,  'REG-F04', 'FIRE_CLUE', '林缘发现野炊痕迹及未燃尽炭灰',                 '2026-11-20 17:10:00', 'RESOLVED', '已彻底浇灭并加强入口值守'),
(10, 'REG-G03', 'OTHER',     '建议增加草原核心区生态科普二维码牌',           '2026-11-22 13:25:00', 'PENDING',  NULL),
(9,  'REG-G04', 'DAMAGE',    '退耕还草示范区滴灌管道接口漏水',               '2026-11-24 08:50:00', 'VERIFIED', '已派单维修人员前往处置'),
(10, 'REG-F01', 'PEST_CLUE', '油松林局部出现针叶发红现象',                   '2026-11-25 16:00:00', 'PENDING',  NULL);

-- 8. 生成统计报表记录（12条，全部关联已审核通过的 TPL-001 ~ TPL-009）
INSERT INTO generated_report
    (template_id, stat_period, generated_at, generator_user_id, file_path, data_source_desc)
VALUES
('TPL-001', '2026-11-20', '2026-11-21 08:00:00', 3, '/reports/2026/11/env_daily_20261120.pdf',   '汇总env_monitor_data有效监测样本'),
('TPL-001', '2026-11-21', '2026-11-22 08:00:00', 3, '/reports/2026/11/env_daily_20261121.pdf',   '汇总env_monitor_data有效监测样本'),
('TPL-001', '2026-11-22', '2026-11-23 08:00:00', 4, '/reports/2026/11/env_daily_20261122.pdf',   '汇总env_monitor_data有效监测样本'),
('TPL-002', '2026-W46',   '2026-11-16 08:30:00', 3, '/reports/2026/11/alert_weekly_W46.xlsx',    '来源alert_record与alert_rule时效视图'),
('TPL-002', '2026-W47',   '2026-11-23 08:30:00', 3, '/reports/2026/11/alert_weekly_W47.xlsx',    '来源alert_record与alert_rule时效视图'),
('TPL-003', '2026-09',    '2026-10-01 08:00:00', 4, '/reports/2026/09/resource_monthly_09.pdf',  '来源forestry_resource与resource_change_log'),
('TPL-003', '2026-10',    '2026-11-01 08:00:00', 4, '/reports/2026/10/resource_monthly_10.pdf',  '来源forestry_resource与resource_change_log'),
('TPL-004', '2026-W47',   '2026-11-23 09:00:00', 3, '/reports/2026/11/device_online_W47.xlsx',   '来源device_archive与device_status_data'),
('TPL-005', '2026-10',    '2026-11-01 09:00:00', 4, '/reports/2026/10/maint_cost_10.xlsx',       '来源device_maintenance运维费用统计'),
('TPL-006', '2026-11-21', '2026-11-22 08:10:00', 3, '/reports/2026/11/fire_zone_20261121.pdf',   '高火险区域专项峰值监测'),
('TPL-008', '2026-10',    '2026-11-02 10:00:00', 4, '/reports/2026/10/public_eco_202610.pdf',    '来源v_stat_public_overview脱敏统计视图'),
('TPL-009', '2026-10',    '2026-11-02 10:30:00', 3, '/reports/2026/10/ranger_kpi_202610.xlsx',   '汇总护林员预警结案与巡检达标率');

-- 9. 补充常规操作审计日志（与触发器自动生成的日志合并后 > 10 条）
INSERT INTO sys_audit_log (user_id, action_type, target_table, target_pk, detail) VALUES
(1, 'LOGIN_SUCCESS', 'sys_user',         '1',        '管理员 admin_zhu 登录成功'),
(3, 'LOGIN_SUCCESS', 'sys_user',         '3',        '数据管理员 data_zhan（詹孜晨）登录成功'),
(5, 'LOGIN_SUCCESS', 'sys_user',         '5',        '护林员 ranger_chen（陈奕夫）登录成功'),
(1, 'DML_CHANGE',    'alert_rule',       'RULE-P01', '禁用春季旧版病虫害预警规则'),
(3, 'DML_CHANGE',    'generated_report', '11',       '发布2026年10月公众林草生态公开月报'),
(1, 'BACKUP',        'smart_forestry',   'ALL',      '完成周度全量逻辑备份与记录数校验');
