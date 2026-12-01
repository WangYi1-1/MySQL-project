-- ============================================================================
-- 智慧林草系统（Smart Forestry System）
-- 脚本 01_schema.sql：建库、建表（18张表，满足3NF，完整PK/FK/UK/CHECK约束）
-- 运行环境：MySQL 8.0.46 / InnoDB / utf8mb4 / utf8mb4_0900_ai_ci
-- 支持幂等重复执行（DROP DATABASE / CREATE DATABASE）
-- ============================================================================

DROP DATABASE IF EXISTS smart_forestry;
CREATE DATABASE smart_forestry
    DEFAULT CHARACTER SET utf8mb4
    DEFAULT COLLATE utf8mb4_0900_ai_ci;

USE smart_forestry;

-- ============================================================================
-- 一、系统公共与安全管理模块（3张表：支持RBAC、登录锁定、安全审计）
-- ============================================================================

CREATE TABLE sys_role (
    role_id     BIGINT       NOT NULL AUTO_INCREMENT COMMENT '角色编号（代理主键）',
    role_code   VARCHAR(32)  NOT NULL COMMENT '角色编码：ADMIN/DATA_ADMIN/RANGER/PUBLIC/SUPERVISOR',
    role_name   VARCHAR(50)  NOT NULL COMMENT '角色中文名称',
    description VARCHAR(200) DEFAULT NULL COMMENT '角色职责描述',
    created_at  DATETIME     NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '创建时间',
    PRIMARY KEY (role_id),
    UNIQUE KEY uk_role_code (role_code),
    UNIQUE KEY uk_role_name (role_name)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='系统角色表';

CREATE TABLE sys_user (
    user_id            BIGINT       NOT NULL AUTO_INCREMENT COMMENT '用户编号',
    username           VARCHAR(50)  NOT NULL COMMENT '登录账号',
    real_name          VARCHAR(50)  NOT NULL COMMENT '真实姓名',
    phone              VARCHAR(20)  NOT NULL COMMENT '联系电话',
    email              VARCHAR(100) DEFAULT NULL COMMENT '电子邮箱',
    password_salt      VARCHAR(64)  NOT NULL COMMENT '随机盐值（Hex）',
    password_hash      VARCHAR(128) NOT NULL COMMENT 'PBKDF2-HMAC-SHA256加盐哈希',
    role_id            BIGINT       NOT NULL COMMENT '所属角色编号（外码）',
    failed_login_count INT          NOT NULL DEFAULT 0 COMMENT '连续登录失败次数',
    locked_until_at    DATETIME     DEFAULT NULL COMMENT '账号锁定截止时间',
    is_active          TINYINT(1)   NOT NULL DEFAULT 1 COMMENT '账号是否启用：1启用/0停用',
    last_login_at      DATETIME     DEFAULT NULL COMMENT '最近登录时间',
    created_at         DATETIME     NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '创建时间',
    PRIMARY KEY (user_id),
    UNIQUE KEY uk_user_username (username),
    UNIQUE KEY uk_user_phone (phone),
    CONSTRAINT ck_user_fail_cnt CHECK (failed_login_count >= 0),
    CONSTRAINT ck_user_active   CHECK (is_active IN (0, 1)),
    CONSTRAINT fk_user_role     FOREIGN KEY (role_id) REFERENCES sys_role (role_id)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='系统用户表';

CREATE TABLE sys_audit_log (
    audit_id     BIGINT       NOT NULL AUTO_INCREMENT COMMENT '审计日志编号',
    user_id      BIGINT       DEFAULT NULL COMMENT '操作人编号（系统任务可空）',
    action_type  VARCHAR(32)  NOT NULL COMMENT '事件类型：LOGIN_SUCCESS/LOGIN_FAIL/LOCKED/ACCESS_DENIED/DML_CHANGE/FAULT_ALERT/INVALID_DATA/BACKUP',
    target_table VARCHAR(64)  DEFAULT NULL COMMENT '涉及数据表名',
    target_pk    VARCHAR(64)  DEFAULT NULL COMMENT '涉及记录主键值',
    detail       VARCHAR(500) NOT NULL COMMENT '审计事件详情',
    created_at   DATETIME     NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '记录时间',
    PRIMARY KEY (audit_id),
    CONSTRAINT fk_audit_user FOREIGN KEY (user_id) REFERENCES sys_user (user_id)
        ON UPDATE CASCADE ON DELETE SET NULL
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='安全与操作审计日志表';

-- ============================================================================
-- 二、业务线 1：环境监测（4张表：区域、负责人任期历史、传感器、实时监测数据）
--     注：先建 device_archive 以满足 sensor -> device_archive 的 1:1 特化外键
-- ============================================================================

CREATE TABLE forest_region (
    region_id       VARCHAR(32)   NOT NULL COMMENT '区域编号（如REG-F01）',
    region_name     VARCHAR(100)  NOT NULL COMMENT '区域名称',
    region_type     VARCHAR(16)   NOT NULL COMMENT '区域类型：FOREST森林/GRASSLAND草地',
    longitude       DECIMAL(10,6) NOT NULL COMMENT '中心经度（-180~180）',
    latitude        DECIMAL(10,6) NOT NULL COMMENT '中心纬度（-90~90）',
    area_hectares   DECIMAL(10,2) NOT NULL COMMENT '区域面积（公顷）',
    manager_user_id BIGINT        NOT NULL COMMENT '当前负责人ID（区域护林员）',
    is_public_env   TINYINT(1)    NOT NULL DEFAULT 0 COMMENT '是否公开该区域非涉密环境日汇总',
    created_at      DATETIME      NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '建档时间',
    PRIMARY KEY (region_id),
    UNIQUE KEY uk_region_name (region_name),
    CONSTRAINT ck_region_type CHECK (region_type IN ('FOREST', 'GRASSLAND')),
    CONSTRAINT ck_region_lon  CHECK (longitude BETWEEN -180.000000 AND 180.000000),
    CONSTRAINT ck_region_lat  CHECK (latitude  BETWEEN -90.000000  AND 90.000000),
    CONSTRAINT ck_region_area CHECK (area_hectares > 0),
    CONSTRAINT ck_region_public_env CHECK (is_public_env IN (0, 1)),
    CONSTRAINT fk_region_mgr  FOREIGN KEY (manager_user_id) REFERENCES sys_user (user_id)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='林草区域信息表';

CREATE TABLE region_manager_tenure (
    tenure_id  BIGINT      NOT NULL AUTO_INCREMENT COMMENT '任期记录编号',
    region_id  VARCHAR(32) NOT NULL COMMENT '区域编号',
    user_id    BIGINT      NOT NULL COMMENT '护林员用户ID',
    start_date DATE        NOT NULL COMMENT '任职开始日期',
    end_date   DATE        DEFAULT NULL COMMENT '任职结束日期（在任为NULL）',
    is_current TINYINT(1)  NOT NULL DEFAULT 1 COMMENT '是否当前在任：1是/0否',
    PRIMARY KEY (tenure_id),
    UNIQUE KEY uk_tenure_region_user_start (region_id, user_id, start_date),
    CONSTRAINT ck_tenure_current  CHECK (is_current IN (0, 1)),
    CONSTRAINT ck_tenure_dates    CHECK (end_date IS NULL OR end_date >= start_date),
    CONSTRAINT ck_tenure_curr_end CHECK (
        (is_current = 1 AND end_date IS NULL)
        OR (is_current = 0 AND end_date IS NOT NULL)
    ),
    CONSTRAINT fk_tenure_region   FOREIGN KEY (region_id) REFERENCES forest_region (region_id)
        ON UPDATE CASCADE ON DELETE RESTRICT,
    CONSTRAINT fk_tenure_user     FOREIGN KEY (user_id) REFERENCES sys_user (user_id)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='区域负责人任期历史表（解决护林员换防历史追溯）';

-- ============================================================================
-- 三、业务线 4 核心主表提前定义：设备档案（被 sensor 与设备状态/维护表参照）
-- ============================================================================

CREATE TABLE device_archive (
    device_id         VARCHAR(32)  NOT NULL COMMENT '设备编号（唯一标识）',
    device_name       VARCHAR(100) NOT NULL COMMENT '设备名称',
    device_type       VARCHAR(16)  NOT NULL COMMENT '设备类型：SENSOR/CAMERA/ALARM',
    model_spec        VARCHAR(64)  NOT NULL COMMENT '型号规格',
    purchased_date    DATE         NOT NULL COMMENT '采购日期',
    region_id         VARCHAR(32)  NOT NULL COMMENT '安装区域编号',
    installer_user_id BIGINT       NOT NULL COMMENT '安装人员ID',
    warranty_months   INT          NOT NULL COMMENT '质保期（月）',
    is_mobile         TINYINT(1)   NOT NULL DEFAULT 0 COMMENT '是否移动设备：1是/0否',
    current_status    VARCHAR(16)  NOT NULL DEFAULT 'NORMAL' COMMENT '当前状态：NORMAL/FAULT/OFFLINE',
    status_updated_at DATETIME     DEFAULT NULL COMMENT '当前状态生效时间（防迟到心跳覆盖新维护结果）',
    PRIMARY KEY (device_id),
    CONSTRAINT ck_dev_type     CHECK (device_type IN ('SENSOR', 'CAMERA', 'ALARM')),
    CONSTRAINT ck_dev_warranty CHECK (warranty_months > 0),
    CONSTRAINT ck_dev_mobile   CHECK (is_mobile IN (0, 1)),
    CONSTRAINT ck_dev_status   CHECK (current_status IN ('NORMAL', 'FAULT', 'OFFLINE')),
    CONSTRAINT fk_dev_region   FOREIGN KEY (region_id) REFERENCES forest_region (region_id)
        ON UPDATE CASCADE ON DELETE RESTRICT,
    CONSTRAINT fk_dev_install  FOREIGN KEY (installer_user_id) REFERENCES sys_user (user_id)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='设备档案表';

CREATE TABLE sensor (
    sensor_id     VARCHAR(32) NOT NULL COMMENT '传感器编号',
    device_id     VARCHAR(32) NOT NULL COMMENT '对应设备档案编号（1:1特化外键）',
    region_id     VARCHAR(32) NOT NULL COMMENT '唯一部署区域编号',
    device_model  VARCHAR(64) NOT NULL COMMENT '传感器型号',
    monitor_type  VARCHAR(16) NOT NULL COMMENT '监测类型：TEMP/HUMIDITY/IMAGE/SMOKE/WIND',
    installed_at  DATETIME    NOT NULL COMMENT '安装时间',
    comm_protocol VARCHAR(32) NOT NULL COMMENT '通信协议：LoRa/NB-IoT/MQTT/4G',
    is_enabled    TINYINT(1)  NOT NULL DEFAULT 1 COMMENT '是否启用：1启用/0停用',
    PRIMARY KEY (sensor_id),
    UNIQUE KEY uk_sensor_device (device_id),
    CONSTRAINT ck_sensor_type    CHECK (monitor_type IN ('TEMP', 'HUMIDITY', 'IMAGE', 'SMOKE', 'WIND')),
    CONSTRAINT ck_sensor_enabled CHECK (is_enabled IN (0, 1)),
    CONSTRAINT fk_sensor_device  FOREIGN KEY (device_id) REFERENCES device_archive (device_id)
        ON UPDATE CASCADE ON DELETE RESTRICT,
    CONSTRAINT fk_sensor_region  FOREIGN KEY (region_id) REFERENCES forest_region (region_id)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='传感器基础信息表';

CREATE TABLE env_monitor_data (
    data_id      BIGINT        NOT NULL AUTO_INCREMENT COMMENT '监测数据编号（代理主键）',
    sensor_id    VARCHAR(32)   NOT NULL COMMENT '传感器编号',
    collect_at   DATETIME      NOT NULL COMMENT '数据采集时间（分钟级）',
    monitor_type VARCHAR(16)   NOT NULL COMMENT '监测类型：TEMP/HUMIDITY/IMAGE/SMOKE/WIND',
    metric_value DECIMAL(10,2) DEFAULT NULL COMMENT '监测数值（温度℃/湿度%/烟雾ppm/风速m/s）',
    image_path   VARCHAR(255)  DEFAULT NULL COMMENT '图像存储路径（原始文件单独归档）',
    data_status  VARCHAR(16)   NOT NULL DEFAULT 'VALID' COMMENT '数据状态：VALID有效/INVALID无效',
    PRIMARY KEY (data_id),
    UNIQUE KEY uk_env_sensor_time (sensor_id, collect_at),
    CONSTRAINT ck_env_type   CHECK (monitor_type IN ('TEMP', 'HUMIDITY', 'IMAGE', 'SMOKE', 'WIND')),
    CONSTRAINT ck_env_status CHECK (data_status IN ('VALID', 'INVALID')),
    CONSTRAINT ck_env_metric_range CHECK (
        (monitor_type = 'HUMIDITY'            AND metric_value IS NOT NULL AND image_path IS NULL AND metric_value BETWEEN 0.00 AND 100.00)
        OR (monitor_type = 'TEMP'             AND metric_value IS NOT NULL AND image_path IS NULL AND metric_value BETWEEN -50.00 AND 80.00)
        OR (monitor_type IN ('SMOKE', 'WIND') AND metric_value IS NOT NULL AND image_path IS NULL AND metric_value >= 0.00)
        OR (monitor_type = 'IMAGE'            AND image_path IS NOT NULL   AND CHAR_LENGTH(TRIM(image_path)) > 0 AND metric_value IS NULL)
    ),
    CONSTRAINT fk_env_sensor FOREIGN KEY (sensor_id) REFERENCES sensor (sensor_id)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='实时环境监测数据表';

-- ============================================================================
-- 四、业务线 2：灾害预警（3张表：预警规则、预警记录、通知记录）
-- ============================================================================

CREATE TABLE alert_rule (
    rule_id              VARCHAR(32)   NOT NULL COMMENT '规则编号',
    alert_type           VARCHAR(16)   NOT NULL COMMENT '预警类型：FIRE火灾/DROUGHT旱情/PEST病虫害/STORM大风',
    monitor_type         VARCHAR(16)   NOT NULL COMMENT '关联监测类型',
    operator             VARCHAR(8)    NOT NULL COMMENT '比较运算符：>=/>/<=/<',
    threshold_value      DECIMAL(10,2) NOT NULL COMMENT '触发阈值',
    secondary_monitor_type VARCHAR(16) DEFAULT NULL COMMENT '同区同分钟需同时命中的第二监测类型',
    secondary_operator     VARCHAR(8)  DEFAULT NULL COMMENT '第二条件比较运算符',
    secondary_threshold_value DECIMAL(10,2) DEFAULT NULL COMMENT '第二条件触发阈值',
    condition_expr       VARCHAR(200)  NOT NULL COMMENT '可读触发条件说明',
    alert_level          VARCHAR(16)   NOT NULL COMMENT '预警级别：GENERAL/MODERATE/SEVERE/CRITICAL',
    response_limit_hours INT           NOT NULL COMMENT '规定响应时限（小时）',
    is_enabled           TINYINT(1)    NOT NULL DEFAULT 1 COMMENT '是否生效：1启用/0禁用',
    created_at           DATETIME      NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '创建时间',
    PRIMARY KEY (rule_id),
    CONSTRAINT ck_rule_alert_type   CHECK (alert_type IN ('FIRE', 'DROUGHT', 'PEST', 'STORM')),
    CONSTRAINT ck_rule_monitor_type CHECK (monitor_type IN ('TEMP', 'HUMIDITY', 'IMAGE', 'SMOKE', 'WIND')),
    CONSTRAINT ck_rule_operator     CHECK (operator IN ('>=', '>', '<=', '<')),
    CONSTRAINT ck_rule_secondary CHECK (
        (secondary_monitor_type IS NULL AND secondary_operator IS NULL AND secondary_threshold_value IS NULL)
        OR (secondary_monitor_type IS NOT NULL AND secondary_operator IS NOT NULL AND secondary_threshold_value IS NOT NULL
            AND monitor_type IN ('TEMP', 'HUMIDITY', 'SMOKE', 'WIND')
            AND secondary_monitor_type IN ('TEMP', 'HUMIDITY', 'SMOKE', 'WIND')
            AND secondary_monitor_type <> monitor_type AND secondary_operator IN ('>=', '>', '<=', '<'))
    ),
    CONSTRAINT ck_rule_level        CHECK (alert_level IN ('GENERAL', 'MODERATE', 'SEVERE', 'CRITICAL')),
    CONSTRAINT ck_rule_resp_hours   CHECK (response_limit_hours > 0),
    CONSTRAINT ck_rule_enabled      CHECK (is_enabled IN (0, 1))
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='灾害预警规则表';

CREATE TABLE alert_record (
    alert_id        BIGINT       NOT NULL AUTO_INCREMENT COMMENT '预警记录编号',
    rule_id         VARCHAR(32)  NOT NULL COMMENT '触发规则编号（强关联）',
    region_id       VARCHAR(32)  NOT NULL COMMENT '涉及区域编号（强关联）',
    parent_alert_id BIGINT       DEFAULT NULL COMMENT '上级预警编号（用于预警升级追踪）',
    upgrade_seq     INT          NOT NULL DEFAULT 0 COMMENT '升级序号（0表示首次触发）',
    triggered_at    DATETIME     NOT NULL COMMENT '触发时间',
    dedup_window    VARCHAR(16)  NOT NULL COMMENT '去重时间窗（如YYYY-MM-DD HH，防同条件重复触发）',
    alert_content   VARCHAR(500) NOT NULL COMMENT '预警内容详情',
    handle_status   VARCHAR(16)  NOT NULL DEFAULT 'PENDING' COMMENT '处理状态：PENDING/PROCESSING/CLOSED',
    handler_user_id BIGINT       DEFAULT NULL COMMENT '处理人ID',
    handled_at      DATETIME     DEFAULT NULL COMMENT '处理/结案时间',
    handle_result   VARCHAR(500) DEFAULT NULL COMMENT '处理结果反馈',
    PRIMARY KEY (alert_id),
    UNIQUE KEY uk_alert_dedup (rule_id, region_id, dedup_window),
    CONSTRAINT ck_alert_upgrade CHECK (upgrade_seq >= 0),
    CONSTRAINT ck_alert_status  CHECK (handle_status IN ('PENDING', 'PROCESSING', 'CLOSED')),
    CONSTRAINT ck_alert_time    CHECK (handled_at IS NULL OR handled_at >= triggered_at),
    CONSTRAINT fk_alert_rule    FOREIGN KEY (rule_id) REFERENCES alert_rule (rule_id)
        ON UPDATE CASCADE ON DELETE RESTRICT,
    CONSTRAINT fk_alert_region  FOREIGN KEY (region_id) REFERENCES forest_region (region_id)
        ON UPDATE CASCADE ON DELETE RESTRICT,
    CONSTRAINT fk_alert_parent  FOREIGN KEY (parent_alert_id) REFERENCES alert_record (alert_id)
        ON UPDATE CASCADE ON DELETE SET NULL,
    CONSTRAINT fk_alert_handler FOREIGN KEY (handler_user_id) REFERENCES sys_user (user_id)
        ON UPDATE CASCADE ON DELETE SET NULL
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='灾害预警记录表';

CREATE TABLE alert_notification (
    notify_id        BIGINT      NOT NULL AUTO_INCREMENT COMMENT '通知编号',
    alert_id         BIGINT      NOT NULL COMMENT '关联预警编号',
    receiver_user_id BIGINT      NOT NULL COMMENT '接收人ID',
    notify_channel   VARCHAR(16) NOT NULL COMMENT '通知方式：SMS短信/SYSTEM_MSG系统消息',
    sent_at          DATETIME    NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '发送时间',
    receive_status   VARCHAR(16) NOT NULL DEFAULT 'SENT' COMMENT '接收状态：SENT/DELIVERED/READ/FAILED',
    confirmed_at     DATETIME    DEFAULT NULL COMMENT '确认接收时间',
    PRIMARY KEY (notify_id),
    CONSTRAINT ck_notify_channel CHECK (notify_channel IN ('SMS', 'SYSTEM_MSG')),
    CONSTRAINT ck_notify_status  CHECK (receive_status IN ('SENT', 'DELIVERED', 'READ', 'FAILED')),
    CONSTRAINT ck_notify_confirm CHECK (confirmed_at IS NULL OR confirmed_at >= sent_at),
    CONSTRAINT fk_notify_alert   FOREIGN KEY (alert_id) REFERENCES alert_record (alert_id)
        ON UPDATE CASCADE ON DELETE CASCADE,
    CONSTRAINT fk_notify_user    FOREIGN KEY (receiver_user_id) REFERENCES sys_user (user_id)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='预警通知记录表';

-- ============================================================================
-- 五、业务线 3：资源管理（2张表：林草资源信息、资源变动留痕记录）
-- ============================================================================

CREATE TABLE forestry_resource (
    resource_id      VARCHAR(32)   NOT NULL COMMENT '资源编号',
    resource_type    VARCHAR(16)   NOT NULL COMMENT '资源类型：TREE树木/GRASSLAND草地',
    region_id        VARCHAR(32)   NOT NULL COMMENT '所属区域编号',
    species_name     VARCHAR(80)   NOT NULL COMMENT '品种名称',
    quantity_or_area DECIMAL(12,2) NOT NULL COMMENT '数量（株）或面积（公顷）',
    measure_unit     VARCHAR(16)   NOT NULL COMMENT '计量单位：树木为株、草地为公顷',
    growth_stage     VARCHAR(16)   NOT NULL COMMENT '生长状态：SEEDLING幼苗/GROWING成长期/MATURE成熟期',
    planted_date     DATE          NOT NULL COMMENT '种植日期',
    updated_at       DATETIME      NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP COMMENT '最近更新时间',
    PRIMARY KEY (resource_id),
    CONSTRAINT ck_res_type  CHECK (resource_type IN ('TREE', 'GRASSLAND')),
    CONSTRAINT ck_res_val   CHECK (quantity_or_area >= 0),
    CONSTRAINT ck_res_unit  CHECK (
        (resource_type = 'TREE'      AND measure_unit = '株')
        OR (resource_type = 'GRASSLAND' AND measure_unit = '公顷')
    ),
    CONSTRAINT ck_res_stage CHECK (growth_stage IN ('SEEDLING', 'GROWING', 'MATURE')),
    CONSTRAINT fk_res_region FOREIGN KEY (region_id) REFERENCES forest_region (region_id)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='林草资源信息表';

CREATE TABLE resource_change_log (
    change_id        BIGINT        NOT NULL AUTO_INCREMENT COMMENT '变动记录编号',
    resource_id      VARCHAR(32)   NOT NULL COMMENT '资源编号',
    change_type      VARCHAR(16)   NOT NULL COMMENT '变动类型：ADD新增/REDUCE减少/STAGE_UPDATE状态更新',
    before_value     DECIMAL(12,2) DEFAULT NULL COMMENT '变动前数值',
    after_value      DECIMAL(12,2) DEFAULT NULL COMMENT '变动后数值',
    before_stage     VARCHAR(16) DEFAULT NULL COMMENT '变动前生长阶段（新建资源和历史记录可空）',
    after_stage      VARCHAR(16) DEFAULT NULL COMMENT '变动后生长阶段（旧记录可空）',
    change_reason    VARCHAR(300)  NOT NULL COMMENT '变动原因说明',
    changed_at       DATETIME      NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '变动时间',
    operator_user_id BIGINT        NOT NULL COMMENT '操作人ID',
    PRIMARY KEY (change_id),
    CONSTRAINT ck_rc_type   CHECK (change_type IN ('ADD', 'REDUCE', 'STAGE_UPDATE')),
    CONSTRAINT ck_rc_direction CHECK (
        before_value IS NOT NULL AND after_value IS NOT NULL
        AND before_value >= 0 AND after_value >= 0
        AND (
            (change_type = 'ADD'             AND after_value >= before_value)
            OR (change_type = 'REDUCE'       AND after_value <= before_value)
            OR (change_type = 'STAGE_UPDATE' AND after_value = before_value)
        )
    ),
    CONSTRAINT fk_rc_res_history FOREIGN KEY (resource_id) REFERENCES forestry_resource (resource_id)
        ON UPDATE RESTRICT ON DELETE RESTRICT,
    CONSTRAINT fk_rc_user_history FOREIGN KEY (operator_user_id) REFERENCES sys_user (user_id)
        ON UPDATE RESTRICT ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='林草资源变动留痕表（禁止删除）';

-- ============================================================================
-- 六、业务线 4 其余表：设备状态数据、维护记录、公众异常反馈（3张表）
-- ============================================================================

CREATE TABLE device_status_data (
    status_id       BIGINT      NOT NULL AUTO_INCREMENT COMMENT '状态记录编号',
    device_id       VARCHAR(32) NOT NULL COMMENT '设备编号',
    collect_at      DATETIME    NOT NULL COMMENT '采集时间（小时级）',
    run_status      VARCHAR(16) NOT NULL COMMENT '运行状态：NORMAL正常/FAULT故障/OFFLINE离线',
    battery_pct     TINYINT     DEFAULT NULL COMMENT '电池电量百分比（仅移动设备有效，0~100）',
    signal_strength SMALLINT    NOT NULL COMMENT '信号强度（dBm，-120~0）',
    PRIMARY KEY (status_id),
    UNIQUE KEY uk_dev_status_time (device_id, collect_at),
    CONSTRAINT ck_ds_status  CHECK (run_status IN ('NORMAL', 'FAULT', 'OFFLINE')),
    CONSTRAINT ck_ds_battery CHECK (battery_pct IS NULL OR (battery_pct BETWEEN 0 AND 100)),
    CONSTRAINT ck_ds_signal  CHECK (signal_strength BETWEEN -120 AND 0),
    CONSTRAINT fk_ds_device  FOREIGN KEY (device_id) REFERENCES device_archive (device_id)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='设备运行状态小时级数据表';

CREATE TABLE device_maintenance (
    maintenance_id      BIGINT        NOT NULL AUTO_INCREMENT COMMENT '维护编号',
    device_id           VARCHAR(32)   NOT NULL COMMENT '设备编号',
    maintenance_type    VARCHAR(16)   NOT NULL COMMENT '维护类型：INSPECT巡检/REPAIR维修/REPLACE更换',
    dispatched_at       DATETIME      NOT NULL COMMENT '派单时间',
    maintained_at       DATETIME      NOT NULL COMMENT '维护完成时间',
    maintainer_user_id  BIGINT        NOT NULL COMMENT '维护人员ID',
    before_status       VARCHAR(16)   NOT NULL COMMENT '维护前状态',
    after_status        VARCHAR(16)   NOT NULL COMMENT '维护后状态',
    maintenance_cost    DECIMAL(10,2) NOT NULL DEFAULT 0.00 COMMENT '维护费用（元）',
    maintenance_content VARCHAR(500)  NOT NULL COMMENT '维护内容描述',
    maintenance_result  VARCHAR(200)  NOT NULL COMMENT '维护结果',
    PRIMARY KEY (maintenance_id),
    CONSTRAINT ck_dm_type   CHECK (maintenance_type IN ('INSPECT', 'REPAIR', 'REPLACE')),
    CONSTRAINT ck_dm_before CHECK (before_status IN ('NORMAL', 'FAULT', 'OFFLINE')),
    CONSTRAINT ck_dm_after  CHECK (after_status  IN ('NORMAL', 'FAULT', 'OFFLINE')),
    CONSTRAINT ck_dm_cost   CHECK (maintenance_cost >= 0),
    CONSTRAINT ck_dm_time   CHECK (maintained_at >= dispatched_at),
    CONSTRAINT fk_dm_device FOREIGN KEY (device_id) REFERENCES device_archive (device_id)
        ON UPDATE CASCADE ON DELETE RESTRICT,
    CONSTRAINT fk_dm_user   FOREIGN KEY (maintainer_user_id) REFERENCES sys_user (user_id)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='设备维护记录表';

CREATE TABLE public_feedback (
    feedback_id      BIGINT       NOT NULL AUTO_INCREMENT COMMENT '反馈编号',
    reporter_user_id BIGINT       NOT NULL COMMENT '反馈公众用户ID',
    region_id        VARCHAR(32)  NOT NULL COMMENT '涉及区域编号',
    feedback_type    VARCHAR(16)  NOT NULL COMMENT '反馈类型：FIRE_CLUE/PEST_CLUE/DAMAGE/OTHER',
    description      VARCHAR(500) NOT NULL COMMENT '异常情况描述',
    submitted_at     DATETIME     NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '提交时间',
    handle_status    VARCHAR(16)  NOT NULL DEFAULT 'PENDING' COMMENT '处理状态：PENDING/VERIFIED/RESOLVED',
    reply_content    VARCHAR(500) DEFAULT NULL COMMENT '核实与回复内容',
    PRIMARY KEY (feedback_id),
    CONSTRAINT ck_fb_type   CHECK (feedback_type IN ('FIRE_CLUE', 'PEST_CLUE', 'DAMAGE', 'OTHER')),
    CONSTRAINT ck_fb_status CHECK (handle_status IN ('PENDING', 'VERIFIED', 'RESOLVED')),
    CONSTRAINT fk_fb_user   FOREIGN KEY (reporter_user_id) REFERENCES sys_user (user_id)
        ON UPDATE CASCADE ON DELETE RESTRICT,
    CONSTRAINT fk_fb_region FOREIGN KEY (region_id) REFERENCES forest_region (region_id)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='公众异常情况反馈表';

-- ============================================================================
-- 七、业务线 5：统计分析（2张表：统计报表模板、生成报表数据）
-- ============================================================================

CREATE TABLE report_template (
    template_id      VARCHAR(32)  NOT NULL COMMENT '模板编号',
    report_name      VARCHAR(100) NOT NULL COMMENT '报表名称',
    stat_dimension   VARCHAR(32)  NOT NULL COMMENT '统计维度：REGION区域/TIME时间/TYPE类型',
    stat_metric      VARCHAR(64)  NOT NULL COMMENT '统计指标说明',
    generate_cycle   VARCHAR(16)  NOT NULL COMMENT '生成周期：DAILY日/WEEKLY周/MONTHLY月',
    is_approved      TINYINT(1)   NOT NULL DEFAULT 0 COMMENT '是否经管理员审核通过：1是/0否',
    approver_user_id BIGINT       DEFAULT NULL COMMENT '审核人ID',
    created_at       DATETIME     NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '创建时间',
    PRIMARY KEY (template_id),
    UNIQUE KEY uk_tpl_name (report_name),
    CONSTRAINT ck_tpl_dim      CHECK (stat_dimension IN ('REGION', 'TIME', 'TYPE')),
    CONSTRAINT ck_tpl_cycle    CHECK (generate_cycle IN ('DAILY', 'WEEKLY', 'MONTHLY')),
    CONSTRAINT ck_tpl_approved CHECK (is_approved IN (0, 1)),
    CONSTRAINT ck_tpl_approver_sync CHECK (
        (is_approved = 0 AND approver_user_id IS NULL)
        OR (is_approved = 1 AND approver_user_id IS NOT NULL)
    ),
    CONSTRAINT fk_tpl_approver FOREIGN KEY (approver_user_id) REFERENCES sys_user (user_id)
        ON UPDATE RESTRICT ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='统计报表模板表';

CREATE TABLE generated_report (
    report_id         BIGINT       NOT NULL AUTO_INCREMENT COMMENT '报表编号',
    template_id       VARCHAR(32)  NOT NULL COMMENT '所属模板编号（强关联不可删）',
    stat_period       VARCHAR(32)  NOT NULL COMMENT '统计周期（如2026-10/2026-W47）',
    generated_at      DATETIME     NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '生成时间',
    published_at      DATETIME     DEFAULT NULL COMMENT '首次发布时间（空表示待发布）',
    generator_user_id BIGINT       NOT NULL COMMENT '生成人ID',
    file_path         VARCHAR(255) NOT NULL COMMENT '报表文件存储路径',
    data_source_desc  VARCHAR(300) NOT NULL COMMENT '数据来源说明',
    PRIMARY KEY (report_id),
    UNIQUE KEY uk_report_tpl_period (template_id, stat_period),
    CONSTRAINT fk_rep_template  FOREIGN KEY (template_id) REFERENCES report_template (template_id)
        ON UPDATE CASCADE ON DELETE RESTRICT,
    CONSTRAINT fk_rep_generator FOREIGN KEY (generator_user_id) REFERENCES sys_user (user_id)
        ON UPDATE CASCADE ON DELETE RESTRICT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci COMMENT='生成统计报表数据表';
