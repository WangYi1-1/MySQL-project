# 智慧林草系统（Smart Forestry System）— 数据库原理及应用课程设计

北京林业大学信息学院 2026—2027 学年第 1 学期《数据库原理及应用》课程设计（2026 年 AI 融合版）。

## 1. 团队分工（AAA数据库一组 · 3 人小组）

| 成员 | 学号 | 班级 | 角色 | 主责业务线与工作 | 交叉复核对象 |
| --- | --- | --- | --- | --- | --- |
| 朱家纬 | 240411107 | 大数据24-1 | 组长 | 环境监测 + 灾害预警、全局 E-R 合并、RBAC 与行级权限安全框架、总报告统筹 | 詹孜晨 |
| 詹孜晨 | 241002305 | 物联网24 | 组员 | 资源管理 + 统计分析、3NF 反例论证、15 组 A/B 等价 SQL 契约、场景扩展推演 | 陈奕夫 |
| 陈奕夫 | 241002312 | 物联网24 | 组员 | 设备管理 + 公众反馈、隔离库 EXPLAIN 压测、隔离 pytest 测试、隔离快照恢复演练 | 朱家纬 |

## 2. 目录结构

```text
smart_forestry_system/
├── .env.example                   # 数据库连接配置示例（真实 .env 已加入 .gitignore，严禁提交）
├── sql/
│   ├── 01_schema.sql              # 建库 smart_forestry + 18 张规范化表（151 列，完整 PK/FK/UK/CHECK）
│   ├── 02_index_view.sql          # 6 个复合索引、15 个视图、6 个过程（含共享规则匹配过程）和 7 个触发器
│   ├── 03_init_data.sql           # 5 类核心角色与 5 个分岗角色，12 用户、10 区域、14 设备、12 传感器、10 规则、10 模板
│   ├── 04_test_data.sql           # 各表至少 10 条种子记录，合计 219 行，含边界与异常状态
│   ├── 04b_dirty_data_verify.sql  # 7 组脏数据约束与触发器拦截验证参考脚本（含防 NULL 绕过）
│   └── 05_queries.sql             # 5 条业务线 × 3 组关键业务 SQL（每组 A/B 等价双实现，共 30 条）
├── app/
│   ├── config.py                  # 读取本地 .env 配置 SQLAlchemy 引擎（不硬编码密码）
│   ├── models.py                  # 18 张表的 SQLAlchemy 2.x ORM 实体映射
│   ├── security.py                # 加盐哈希、行锁 5 次锁定、>=30 分钟会话超时、新快照实时鉴权与独立事务审计
│   ├── dao.py                     # 授权业务入口、监测入库、预警、资源批量更新与设备事务
│   ├── administration.py          # 系统管理、授权视图、公众反馈处理与监管审核
│   ├── reports.py                  # 模板审核、定期生成、发布和按辖区下载 CSV
│   ├── http_api.py                 # 本机 REST API 与 Web 控制台服务（127.0.0.1:8765）
│   └── web/                        # 零依赖 Claude 纸感风格 Web 实景控制台（index.html / styles.css / app.js）
├── 启动网页演示.cmd                 # Windows 一键启动 Web 控制台并打开浏览器
├── tests/
│   ├── conftest.py                # 每次独立命名的 MySQL 测试库及真实测试结果
│   ├── test_persistence.py        # 原有 9 个持久层、权限和存储过程用例
│   └── test_workflows.py          # 新增业务端到端验证
├── scripts/
│   ├── run_sql_pipeline.py        # 独立建库、断言 15 组 A/B 等价、记录每条语句执行计划
│   ├── upgrade_database.py        # 原有库升级，新增字段、刷新例程和视图，保留业务记录
│   ├── manage_backups.py          # 周全量、日增量、校验离线副本及指定时点恢复
│   ├── verify_dirty_data.py       # 隔离库实测 7 组脏数据精确匹配 MySQL 错误码与约束名
│   ├── benchmark_explain.py       # 隔离库 60,020 监测 + 10,012 预警实测 Q1 四组因子分解与 Q2 Top20（EXPLAIN ANALYZE）
│   ├── backup_restore_drill.py    # 源库只读导出 + 隔离库模拟误删与恢复校验（18 表行数/SHA-256 + 15 视图 + 5/5 过程冒烟）
│   ├── generate_diagrams.py       # 生成用例图、鲁棒图、局部/全局 E-R 图与四组优化耗时对比图
│   ├── build_word_reports.py      # 动态读取 5 份实测 JSON 生成小组报告与 3 份个人报告
│   └── build_defense_ppt.py       # 动态读取 5 份实测 JSON 生成 10 页答辩 PPT
├── diagrams/                      # 12 张高清 PNG 图表
├── docs/                          # AI 辅助设计日志（13 条）与 5 份实测 JSON 证据
└── backups/                       # 备份演练产物（.sql 已排除，不纳入 Git）
```

## 3. 快速复现步骤（全隔离设计，不误删业务库）

1. 复制 `.env.example` 为本地 `.env` 并填写本机 MySQL 密码（`.env` 已在 `.gitignore` 中排除）：
   ```env
   MYSQL_HOST=127.0.0.1
   MYSQL_PORT=3306
   MYSQL_USER=root
   MYSQL_PASSWORD=your_mysql_password_here
   MYSQL_DATABASE=smart_forestry
   ```
2. 安装 Python 依赖：
   ```bash
   python -m pip install pymysql sqlalchemy pytest matplotlib python-docx python-pptx
   ```
3. 已有上一版课设库时，运行以下保留数据的升级命令。在数据库空闲时执行，升级旧库会新增五个分岗角色和相关字段，新的环境公开开关默认关闭：

   ```powershell
   python scripts/upgrade_database.py
   ```

   仅在首次安装且目标库尚无业务数据时，使用初始化命令。该命令会重建配置指定的库：

   ```bash
   python scripts/run_sql_pipeline.py --init-live --no-json
   ```
4. 执行全套零污染隔离验证（均在独立临时库执行并在 `finally` 自动清理）：
   ```bash
   python scripts/run_sql_pipeline.py           # 18 表、15 视图、6 过程、7 触发器，15 组 A/B 等价及 EXPLAIN
   python scripts/verify_dirty_data.py          # 7 组脏数据错误码核验
   python -m pytest tests -v                    # 跑持久层与各条业务线的真实 MySQL 集成测试
   python scripts/backup_restore_drill.py       # 全量逻辑快照隔离恢复 + 全 18 表 SHA-256 + 5/5 过程冒烟
   python scripts/benchmark_explain.py          # Q1 四组对比与 Q2 Top20，分别取 9 次中位数
   ```

## 4. 每周全量、每日增量与指定时点恢复

在每周的全量备份窗口执行 `python scripts/manage_backups.py weekly`。此命令备份项目数据库，记录快照对应的二进制日志文件及起始位点，并对备份文件计算 SHA-256。默认写入 `backups/disaster/`，可通过 `--backup-root` 改变存储位置，通过 `--retention-days` 改变保留期（默认 35 天）。现有共享 MySQL 实例可运行全量快照以及 `backup_restore_drill.py` 全量恢复演练。

在项目专用 MySQL 实例上启用 ROW 格式二进制日志，确认该实例从部署起仅用于本项目。每天为需要覆盖的全量快照运行下面的命令。可用 `--source-config` 指定与项目共享实例不同的连接配置。增量以**关闭的 MySQL 二进制日志文件**归档，每个文件有独立的 SHA-256 校验。实例仍有其他业务库时，命令会拒绝复制日志。在新旧全量快照交接日，给两条备份链各执行一次归档。源实例的二进制日志过期时间须超过可能的归档中断时间。

```powershell
python scripts/manage_backups.py daily '<全量快照目录>' --dedicated-source --rotate --offline-root '<已挂载的离线盘目录>'
```

`--rotate` 在专用源实例上关闭正在写入的日志并开启新日志，让当天已提交的交易进入归档。离线备份目录应由管理员挂载，运行周备份或日备份时传入 `--offline-root`，复制校验完成后卸载。限制备份目录的访问权限，不上传至版本库。到期后由管理员以目录为单位移除完整的旧备份链，保留仍未到期的链和至少两条可用链。报表文件目录与数据库中的文件路径对应，实际部署时随同一备份周期另行复制到受控离线盘。

指定时点恢复时，先确认故障前应保留的最后一笔**完整提交**，用 `mysqlbinlog --base64-output=DECODE-ROWS --verbose <归档日志文件>` 在本机查看时间和 `# at` 位点。以第一笔应排除事务的起始位点为截止位置。选择距该位置最近且更早的全量快照，准备一台全新的本机 MySQL 实例作为恢复目标，并以 `event_scheduler=OFF` 启动。目标实例使用独立端口和独立数据目录，有密码时通过进程环境变量 `FORESTRY_RESTORE_PASSWORD` 提供。校验日志链连续、备份源与恢复目标 UUID 不同、恢复实例无业务库后，命令会恢复全量并重放所选范围的日志。

```powershell
python scripts/manage_backups.py restore '<全量快照目录>' --target-port <隔离端口> --end-log <故障日志名> --end-position <事务起始位点>
```

恢复命令输出各表行数。对照故障前的水位记录核对行数，抽查预警、资源变动和设备维护等关键记录。验证通过后，由管理员决定后续切换。若恢复中断，可保留隔离实例用于诊断并用新的空实例重试。演练环境不要使用源实例的端口。

[指定时点恢复实测](docs/pitr_verification.json)使用两个独立 MySQL 实例，校验本地离线副本中的两份二进制日志，并确认恢复结果保留截止点前的事务、排除截止点后的事务。

## 5. 业务演示入口

| 业务 | 演示入口和结果 |
| --- | --- |
| 环境监测 | `AuthorizedForestryService.list_monitoring` 查看本人辖区最新及历史记录，`list_monitoring_issues` 查看异常，`correct_invalid_monitoring` 对旧的待复核记录更正。无效上报剔除并留痕，公众只看管理员授权区域的温湿度日均值。 |
| 灾害预警 | 管理员用 `save_alert_rule` 配置单阈值或同区同分钟的双条件规则。上报触发站内信，护林员通过 `list_alert_inbox` 查收、确认阅读，再用 `handle_alert` 办理和结案。 |
| 林草资源 | `create_resource` 建档，`bulk_update_resources_with_audit` 整批校验、回滚和记录变更前后值，`resource_statistics` 分开汇总株数和面积。 |
| 设备运维 | `save_device` 管理档案，`ingest_device_status` 归并每小时上报，`flag_missing_device_heartbeats` 检查两小时无心跳，`list_device_reminders` 查收故障或离线提醒，`complete_device_maintenance` 登记巡检维护。 |
| 报表 | `ReportService` 可创建配置、由管理员审核、生成真实 CSV、发布和下载。旧样本的示例路径需通过对应模板重新生成文件。 |
| 权限和审核 | `list_business_view` 按角色开放业务视图，护林员的视图按辖区过滤。监管人员用 `record_supervision` 核验资源变动或设备维护并写入审计。 |

本机 Web 控制台与接口使用 `python -m app.http_api`（或直接双击 `启动网页演示.cmd`）启动，浏览器访问 `http://127.0.0.1:8765` 即可使用 5 类角色快捷登录演示全部 5 条业务线、15 个 SQL 视图浏览器、真实 CSV 报表生成下载以及 RBAC 越权拦截攻防台。同时保留全部 REST 接口：以 `POST /session` 登录后，使用返回的 Bearer 令牌调用 `POST /telemetry/monitor`、`POST /telemetry/device`、`POST /telemetry/check-offline`、`GET /reports` 或 `GET /reports/{id}/download`。上报请求的 `collect_at` 接收 ISO 日期时间并按北京时间归档。设备采集程序可按每小时调用状态入口，并由本地任务周期检查无心跳设备。没有物理设备时，集成测试使用隔离库里的样本上报。

执行 `python -m app.reports --operator-id <启用的数据管理员ID> --watch` 可持续检查已完成的日、周、月周期并生成待发布报表。通知渠道采用站内信。测试证据在 `docs` 中，测试用例也可作为答辩演示顺序。
