-- ============================================================================
-- 智慧林草系统（Smart Forestry System）
-- 脚本 03_init_data.sql：初始化基础字典、5类RBAC角色、12个测试用户、10个林草区域、
--                        12条区域负责人任期、14台设备档案、12个传感器、10条预警规则、10个报表模板
-- 注：用户密码均采用 PBKDF2-HMAC-SHA256 (100,000次迭代 + 16字节独立随机盐) 存储
-- ============================================================================

USE smart_forestry;

-- 1. 5类系统角色（与任务书3.2节完全对应）
INSERT INTO sys_role (role_id, role_code, role_name, description) VALUES
(1, 'ADMIN',      '系统管理员', '维护账号权限、设备档案、预警规则与报表模板审核'),
(2, 'DATA_ADMIN', '数据管理员', '录入校验林草资源、处理异常监测数据、生成发布统计报表'),
(3, 'RANGER',     '区域护林员', '查看负责区域监测数据、处置灾害预警、设备巡检与资源更新'),
(4, 'PUBLIC',     '公众用户',   '查看公开林草统计与非涉密环境信息、提交异常线索反馈'),
(5, 'SUPERVISOR', '监管人员',   '查看全系统数据与审计记录、督办预警时效、审核变更真实性'),
(6, 'MONITOR_OPERATOR', '监测数据专员', '录入与复核监测数据'),
(7, 'REPORT_OPERATOR', '统计报表专员', '配置报表模板、生成与发布报表'),
(8, 'DEVICE_OPERATOR', '设备采集专员', '查询设备与录入运行状态'),
(9, 'RESOURCE_AUDITOR', '资源查阅专员', '只读查询资源和变动留痕'),
(10, 'PUBLIC_VIEWER', '公众只读访客', '仅可浏览公开统计和非涉密环境信息');

-- 2. 12个系统用户（注意 admin_zhu 与 admin_sys 明文均为 Forest@2026，因盐值不同密文完全不同）
INSERT INTO sys_user
    (username, real_name, phone, email, password_salt, password_hash, role_id, failed_login_count, locked_until_at, is_active)
VALUES
('admin_zhu', '朱家纬', '13810010001', 'zhu@bjfu-forest.cn', 'a1b2c3d4e5f60718293a4b5c6d7e8f01', '2cbfaa7be8330220049582ba470a8c8d63b291c1c699887dcf34df515836bff8', 1, 0, NULL, 1),
('admin_sys', '张伟', '13810010002', 'zhangw@bjfu-forest.cn', 'b2c3d4e5f60718293a4b5c6d7e8f0102', '2b3398f32ac6f08563c9977bc452fb13565a1bc5986f3e5a90ae021b3e28da86', 1, 0, NULL, 1),
('data_zhan', '詹孜晨', '13810010003', 'zhan@bjfu-forest.cn', 'c3d4e5f60718293a4b5c6d7e8f010203', '886e501244c7820a8e816d1c0a521945babdad67b16a42da451c4b2e7a403d24', 2, 0, NULL, 1),
('data_li', '李晓敏', '13810010004', 'lixm@bjfu-forest.cn', 'd4e5f60718293a4b5c6d7e8f01020304', '736487e5ff07b584024fc7213628ec1efcaf8bfc6d9be655035270ae178a5f3a', 2, 0, NULL, 1),
('ranger_chen', '陈奕夫', '13810010005', 'chenyf@bjfu-forest.cn', 'e5f60718293a4b5c6d7e8f0102030405', '218802feb9f87cf39aca969cc9a429d0b113025a85efdd4e6bb2b1385c214e44', 3, 0, NULL, 1),
('ranger_wang', '王建国', '13810010006', 'wangjg@bjfu-forest.cn', 'f60718293a4b5c6d7e8f010203040506', '01bace7e44a66f08940271c22bd27b4ec5494e9dfdd4a8a330d3997513e33b21', 3, 0, NULL, 1),
('ranger_zhao', '赵海峰', '13810010007', 'zhaohf@bjfu-forest.cn', '0718293a4b5c6d7e8f01020304050607', '14e3e5f988d6406f3dc5f0510cd1cdda36ac3aa852453de10e0dd71672075a2f', 3, 0, NULL, 1),
('ranger_sun', '孙志强', '13810010008', 'sunzq@bjfu-forest.cn', '18293a4b5c6d7e8f0102030405060708', '143438ca94cab977cb8de3efe65f6060708a45f41ee4df22a41297f9146ddaae', 3, 0, NULL, 1),
('pub_zhou', '周婷婷', '13810010009', 'zhoutt@example.com', '293a4b5c6d7e8f010203040506070809', '6a224f24982e9222e11c13ec1fa93d962354218da79129ce26389ac149c16600', 4, 0, NULL, 1),
('pub_wu', '吴明宇', '13810010010', 'wumy@example.com', '3a4b5c6d7e8f0102030405060708090a', '592f2b717a0b9f1dd66395e84831758c0f13e4778fbae8559bb4ff380d3c56f6', 4, 0, NULL, 1),
('sup_zheng', '郑督察', '13810010011', 'zheng@bjfu-forest.cn', '4b5c6d7e8f0102030405060708090a0b', '4c32add907a53e12e6365394b7d4fce906b9e8653d45ce3812f4684ab262840d', 5, 0, NULL, 1),
('sup_huang', '黄丽华', '13810010012', 'huang@bjfu-forest.cn', '5c6d7e8f0102030405060708090a0b0c', '4b849f240ac140cf570f9aa88651737d3e8c0de7624d062406bcf8faae2070e7', 5, 0, NULL, 1);

-- 3. 10个林草区域（涵盖森林与草地两类，覆盖塞罕坝/鹫峰/呼伦贝尔/大兴安岭等真实林草生态场景）
INSERT INTO forest_region (region_id, region_name, region_type, longitude, latitude, area_hectares, manager_user_id) VALUES
('REG-F01', '鹫峰实验林场东坡油松区', 'FOREST',    116.098520, 40.062310,  420.50, 5),
('REG-F02', '鹫峰实验林场西沟侧柏区', 'FOREST',    116.085410, 40.058920,  365.00, 5),
('REG-F03', '塞罕坝机械林场落叶松一区', 'FOREST',  117.345210, 42.389120, 1280.00, 6),
('REG-F04', '塞罕坝机械林场樟子松二区', 'FOREST',  117.372650, 42.412540,  980.40, 6),
('REG-F05', '雾灵山自然保护区混交林区', 'FOREST',  117.482310, 40.601250,  860.80, 7),
('REG-F06', '大兴安岭南麓白桦生态林区', 'FOREST',  122.415200, 49.218500, 1520.00, 7),
('REG-G01', '坝上高原丰宁天然草甸区',   'GRASSLAND', 116.652400, 41.215800, 2150.00, 8),
('REG-G02', '锡林郭勒典型羊草草原一区', 'GRASSLAND', 116.071200, 43.932100, 3420.50, 8),
('REG-G03', '呼伦贝尔陈巴尔虎草场二区', 'GRASSLAND', 119.425600, 49.328100, 2890.00, 6),
('REG-G04', '张北高原退耕还草示范区',   'GRASSLAND', 114.716500, 41.158200, 1140.20, 5);

-- 教学数据中仅公开两个示范区域的温湿度日汇总。旧业务库通过管理员审核后另行开启。
UPDATE forest_region SET is_public_env = 1 WHERE region_id IN ('REG-F01', 'REG-G04');

-- 4. 12条区域负责人任期历史记录（含2条历史换防记录，支撑极端场景追溯）
INSERT INTO region_manager_tenure (region_id, user_id, start_date, end_date, is_current) VALUES
('REG-F01', 6, '2024-01-01', '2025-06-30', 0),
('REG-F01', 5, '2025-07-01', NULL,         1),
('REG-F02', 5, '2025-01-01', NULL,         1),
('REG-F03', 7, '2023-06-01', '2024-12-31', 0),
('REG-F03', 6, '2025-01-01', NULL,         1),
('REG-F04', 6, '2025-01-01', NULL,         1),
('REG-F05', 7, '2025-03-01', NULL,         1),
('REG-F06', 7, '2025-03-01', NULL,         1),
('REG-G01', 8, '2025-01-01', NULL,         1),
('REG-G02', 8, '2025-01-01', NULL,         1),
('REG-G03', 6, '2025-05-01', NULL,         1),
('REG-G04', 5, '2025-06-01', NULL,         1);

-- 5. 14台设备档案（包含传感器、红外摄像头、声光预警器三类，覆盖固定与移动设备）
INSERT INTO device_archive
    (device_id, device_name, device_type, model_spec, purchased_date, region_id, installer_user_id, warranty_months, is_mobile, current_status)
VALUES
('DEV-001', '东坡1号森林温度传感器',     'SENSOR', 'SF-TEMP-200',  '2025-03-10', 'REG-F01', 5, 36, 0, 'NORMAL'),
('DEV-002', '东坡2号森林湿度传感器',     'SENSOR', 'SF-HUMI-200',  '2025-03-10', 'REG-F01', 5, 36, 0, 'NORMAL'),
('DEV-003', '西沟1号林下烟雾传感器',     'SENSOR', 'SF-SMK-300',   '2025-04-12', 'REG-F02', 5, 24, 0, 'NORMAL'),
('DEV-004', '塞罕坝1号低温温度传感器',   'SENSOR', 'SF-TEMP-PRO',  '2024-08-20', 'REG-F03', 6, 36, 0, 'NORMAL'),
('DEV-005', '塞罕坝2号空气湿度传感器',   'SENSOR', 'SF-HUMI-PRO',  '2024-08-20', 'REG-F03', 6, 36, 0, 'FAULT'),
('DEV-006', '塞罕坝3号林冠风速传感器',   'SENSOR', 'SF-WIND-150',  '2024-09-05', 'REG-F04', 6, 24, 0, 'NORMAL'),
('DEV-007', '雾灵山1号多光谱图像传感器', 'SENSOR', 'SF-IMG-4K',    '2025-01-15', 'REG-F05', 7, 36, 0, 'NORMAL'),
('DEV-008', '大兴安岭1号温湿度监测节点', 'SENSOR', 'SF-TEMP-200',  '2025-02-18', 'REG-F06', 7, 36, 1, 'NORMAL'),
('DEV-009', '丰宁草甸1号土壤湿度传感器', 'SENSOR', 'SF-HUMI-G10',  '2025-05-01', 'REG-G01', 8, 24, 1, 'NORMAL'),
('DEV-010', '锡林郭勒1号草原温度传感器', 'SENSOR', 'SF-TEMP-G10',  '2025-05-05', 'REG-G02', 8, 24, 1, 'OFFLINE'),
('DEV-011', '呼伦贝尔1号草原风速传感器', 'SENSOR', 'SF-WIND-G20',  '2025-06-10', 'REG-G03', 6, 24, 1, 'NORMAL'),
('DEV-012', '张北草场1号移动巡检传感器', 'SENSOR', 'SF-HUMI-M50',  '2025-07-01', 'REG-G04', 5, 18, 1, 'NORMAL'),
('DEV-013', '鹫峰制高点红外防火摄像头',  'CAMERA', 'HK-FIRE-800',  '2024-11-12', 'REG-F01', 5, 36, 0, 'NORMAL'),
('DEV-014', '塞罕坝入口声光火灾预警器',  'ALARM',  'AL-SOUND-500', '2024-10-01', 'REG-F03', 6, 24, 0, 'NORMAL');

-- 6. 12个传感器基础信息（与 device_archive 中 SENSOR 类设备 1:1 关联）
INSERT INTO sensor (sensor_id, device_id, region_id, device_model, monitor_type, installed_at, comm_protocol, is_enabled) VALUES
('SEN-001', 'DEV-001', 'REG-F01', 'SF-TEMP-200', 'TEMP',     '2025-03-15 09:00:00', 'LoRa',   1),
('SEN-002', 'DEV-002', 'REG-F01', 'SF-HUMI-200', 'HUMIDITY', '2025-03-15 09:30:00', 'LoRa',   1),
('SEN-003', 'DEV-003', 'REG-F02', 'SF-SMK-300',  'SMOKE',    '2025-04-16 10:00:00', 'NB-IoT', 1),
('SEN-004', 'DEV-004', 'REG-F03', 'SF-TEMP-PRO', 'TEMP',     '2024-08-25 14:00:00', 'MQTT',   1),
('SEN-005', 'DEV-005', 'REG-F03', 'SF-HUMI-PRO', 'HUMIDITY', '2024-08-25 14:30:00', 'MQTT',   1),
('SEN-006', 'DEV-006', 'REG-F04', 'SF-WIND-150', 'WIND',     '2024-09-10 11:00:00', 'LoRa',   1),
('SEN-007', 'DEV-007', 'REG-F05', 'SF-IMG-4K',   'IMAGE',    '2025-01-20 15:00:00', '4G',     1),
('SEN-008', 'DEV-008', 'REG-F06', 'SF-TEMP-200', 'TEMP',     '2025-02-22 10:20:00', 'NB-IoT', 1),
('SEN-009', 'DEV-009', 'REG-G01', 'SF-HUMI-G10', 'HUMIDITY', '2025-05-06 08:40:00', 'NB-IoT', 1),
('SEN-010', 'DEV-010', 'REG-G02', 'SF-TEMP-G10', 'TEMP',     '2025-05-08 09:15:00', '4G',     1),
('SEN-011', 'DEV-011', 'REG-G03', 'SF-WIND-G20', 'WIND',     '2025-06-12 13:30:00', '4G',     1),
('SEN-012', 'DEV-012', 'REG-G04', 'SF-HUMI-M50', 'HUMIDITY', '2025-07-05 16:00:00', 'MQTT',   1);

-- 7. 10条梯度灾害预警规则（涵盖火灾/旱情/病虫害/大风，含启用与禁用态）
INSERT INTO alert_rule
    (rule_id, alert_type, monitor_type, operator, threshold_value, condition_expr, alert_level, response_limit_hours, is_enabled)
VALUES
('RULE-F01', 'FIRE',    'TEMP',     '>=', 35.00, '林区温度>=35.0℃（高温火险一般预警）',     'GENERAL',  4, 1),
('RULE-F02', 'FIRE',    'TEMP',     '>=', 38.00, '林区温度>=38.0℃（高温火险较重预警）',     'MODERATE', 4, 1),
('RULE-F03', 'FIRE',    'TEMP',     '>=', 42.00, '林区温度>=42.0℃（极端高温严重预警）',     'SEVERE',   2, 1),
('RULE-F04', 'FIRE',    'SMOKE',    '>=', 80.00, '林下烟雾浓度>=80ppm（疑似火点特别严重）', 'CRITICAL', 2, 1),
('RULE-D01', 'DROUGHT', 'HUMIDITY', '<=', 25.00, '草地/林区湿度<=25%（轻度旱情一般预警）',  'GENERAL',  4, 1),
('RULE-D02', 'DROUGHT', 'HUMIDITY', '<=', 20.00, '草地/林区湿度<=20%（中度旱情较重预警）',  'MODERATE', 4, 1),
('RULE-D03', 'DROUGHT', 'HUMIDITY', '<=', 12.00, '草地/林区湿度<=12%（重度旱情严重预警）',  'SEVERE',   2, 1),
('RULE-S01', 'STORM',   'WIND',     '>=', 14.00, '瞬时风速>=14m/s（7级大风一般预警）',      'GENERAL',  4, 1),
('RULE-S02', 'STORM',   'WIND',     '>=', 20.00, '瞬时风速>=20m/s（8级以上大风严重预警）',  'SEVERE',   2, 1),
('RULE-P01', 'PEST',    'TEMP',     '>=', 28.00, '春季持续高温>=28℃（松材线虫高发期旧规则）','GENERAL', 4, 0);

-- 8. 10个统计报表模板（前9个经管理员审核通过，第10个未审核用于测试触发器TRG5拦截）
INSERT INTO report_template
    (template_id, report_name, stat_dimension, stat_metric, generate_cycle, is_approved, approver_user_id)
VALUES
('TPL-001', '林区温湿度监测日报',       'REGION', '日均温度/日均湿度/有效率',     'DAILY',   1, 1),
('TPL-002', '全域灾害预警响应时效周报', 'TIME',   '预警总数/按时结案率/平均耗时', 'WEEKLY',  1, 1),
('TPL-003', '林草资源总量与增长月报',   'TYPE',   '树木株数/草地公顷数/变动次数', 'MONTHLY', 1, 1),
('TPL-004', '物联网设备在线率周报',     'REGION', '在线率/故障次数/离线时长',     'WEEKLY',  1, 2),
('TPL-005', '设备运维费用统计月报',     'REGION', '巡检次数/维修次数/总运维费用', 'MONTHLY', 1, 2),
('TPL-006', '高火险区域专项监测日报',   'REGION', '最高温度/最低湿度/烟雾峰值',   'DAILY',   1, 1),
('TPL-007', '草地旱情评估趋势周报',     'TIME',   '草地平均湿度/旱情预警次数',    'WEEKLY',  1, 1),
('TPL-008', '公众林草生态公开月报',     'TYPE',   '公开资源总量/景区环境质量',    'MONTHLY', 1, 2),
('TPL-009', '护林员巡检与处置绩效月报', 'REGION', '预警处置量/设备维护量/达标率', 'MONTHLY', 1, 1),
('TPL-010', '待审核-年度碳汇估算草稿模板','TYPE', '林木碳汇估算值',               'MONTHLY', 0, NULL);
