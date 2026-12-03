# 附件 A-07：小组交叉复核意见与 E-R 图规范化修改前后对照记录

> 课程设计案例：《智慧林草系统（2026 年 AI 融合版）》  
> 小组名称：AAA数据库一组（朱家纬、詹孜晨、陈奕夫）  
> 对应要求：任务书第 4.2 节交叉核验要求、提交清单“AI 关键输出与修改对照”、小组报告 1.2 节与第 4/11 章。

---

## 一、成员交叉复核意见与修改闭环记录（全员覆盖，每人 ≥1 条）

| 序号 | 复核人 | 被复核人及业务线 | 复核环节与发现的具体问题 | 复核修改建议 | 采纳情况与实测验证结论 | 关联日志 |
| --- | --- | --- | --- | --- | --- | --- |
| CR-1 | 朱家纬（组长） | 詹孜晨（资源管理、统计分析） | ① 早期 `resource_change_log` 受 AI 初稿影响误设 `ON DELETE CASCADE`，会破坏变动记录不可删除的合规链；② `forestry_resource` 未锁死树木=株、草地=公顷；③ `report_template` 的 `is_approved=1` 与 `approver_user_id` 缺乏同步非空约束；④ `SP5` 初稿使用 `INSERT IGNORE` 可能吞掉未审核模板异常。 | ① 改为 `ON UPDATE RESTRICT / ON DELETE RESTRICT` 并叠加 `BEFORE DELETE / BEFORE UPDATE` 双触发器（`TRG3/TRG3b`）；② 增加 `ck_res_unit` 与 `ck_rc_direction` 强约束；③ 增加 `ck_tpl_approver_sync`；④ `SP5` 改为精确 `DECLARE CONTINUE HANDLER FOR 1062` 仅跳过重复周期。 | **全部采纳**。已在隔离 MySQL 8.0.46 通过脏数据 #4（Error 3819）、#5/#6（Error 1644）及 `pytest` TC04/TC09/work_03 实测验证通过。 | 日志 #6, #7, #13, #14 |
| CR-2 | 詹孜晨（组员） | 陈奕夫（设备管理、公众反馈、隔离压测） | ① 早期测试数据中对固定供电设备误填 `battery_pct` 电量值（与任务书“仅移动设备”矛盾）；② 乱序迟到的旧心跳可能覆盖较新的维护结果；③ 初版 Q2 压测造数中区域编号与状态取模不相交，导致候选集为空；④ 历史设备维护表需严防误删。 | ① 将固定设备电量统一置 `NULL` 并在 `TRG4` 中增加固定设备禁止记录电量的 `SIGNAL 45000` 硬校验；② `device_archive` 新增 `status_updated_at`，`TRG4` 改为当前读条件 `UPDATE` 实现单调时间戳同步；③ 改用互质分布造数保证 Q2 101 行真实候选池取 Top20；④ 维护/状态外键统一 `ON DELETE RESTRICT`。 | **全部采纳**。已在隔离库实测通过 `pytest` TC05/work_02、Q2 Top20 真实加速 `3.52x`（`7.61 → 2.16 ms`）与 PITR 18 表 219 行恢复一致。 | 日志 #8, #10, #13, #14 |
| CR-3 | 陈奕夫（组员） | 朱家纬（环境监测、灾害预警、全局 E-R） | ① 环境监测“传感器”与设备管理“设备档案”存在实体重叠冲突，且局部图早期草图仅用 Chen 氏椭圆未标物理类型与参与度，与全局图图例不统一；② `env_monitor_data` 的 `CHECK` 存在 SQL 三值逻辑 `NULL` 绕过隐患；③ 预警规则需支持双条件复合触发与站内信回执追踪。 | ① 确立 `sensor.device_id UNIQUE FK` 指向 `device_archive` 实现 `(1,1):(0,1)` 的 1:1 ISA 特化，并全库统一外键 `region_id`；② 按统一 PowerDesigner / draw.io 专业工程规范重绘全章 6 张 E-R 图并留存修改前后对照；③ 改写 `ck_env_metric_range` 显式要求数值非空与载荷互斥；④ 补齐 `secondary_*` 双条件规则列与 `sp_match_env_alerts`。 | **全部采纳**。6 张专业 E-R 图与 `01_schema.sql`（18 表 158 列）100% 一致；脏数据 #7（`HUMIDITY + NULL`）精准命中 Error 3819；`test_workflows::test_01` 实测双条件预警与站内信闭环通过。 | 日志 #4, #5, #9, #13, #14 |

---

## 二、AI 辅助概念设计（E-R 图）规范化修改前后对照说明

- **对照大图**：见 `diagrams/fig_a07_er_before_after.png`（亦已嵌入小组报告第 11 章 `图 11-1`）。
- **可编辑专业源文件**：见 `diagrams/er_sources/` 下全部 6 份 `.drawio` 文件（`fig_4_1_er_env.drawio` ～ `fig_4_6_er_global.drawio`，采用标准工程绘图工具 **draw.io（https://app.diagrams.net/）** 严格遵循 PowerDesigner / Visio IE 乌鸦脚工程规范重绘，可随时在线打开核验、调整并一键导出 `.vsdx` / PNG 格式）。
- **4 项核心迭代改动**：
  1. **绘图规范与图例统一**：由早期 Chen 氏概念草图（留存于 `diagrams/er_drafts_chen/`）迭代重绘为全章 6 张统一的 IE 乌鸦脚专业工程建模图，消除局部图与全局图记法混用；
  2. **物理约束全量对齐**：5 张局部 E-R 图逐表完整展示 `sql/01_schema.sql` 物理列名、精确数据类型及 `PK / FK / UK / M(NOT NULL)` 标记；全局 E-R 图（图 4-6）采用**关键属性总览**视图呈现全部 18 表与 17 条主干联系（为防连线交叉，省略双条件次要字段与 10 条指向 `sys_user` 的常规操作人/审核人审计外键，完整 158 列与 27 外键见第 5 章及附录 A 数据字典）；
  3. **基数与参与度精确化**：由粗粒度 `1:N` 细化为精确参与度 `(1,1)`、`(1,n)`、`(0,1)`、`(0,n)`，明确呈现 `device_archive` 与 `sensor` 的 `(1,1):(0,1)` 1:1 ISA 特化及 `alert_record` 的 `(0,1):(0,n)` 升级自关联；
  4. **属性升实体落库**：将区域负责人任期（`region_manager_tenure`）、预警通知回执（`alert_notification`）、资源变动流水（`resource_change_log`）3 类历史/多值信息提升为独立规范化实体。
