# 智慧林草系统（Smart Forestry System）— 数据库原理及应用课程设计

北京林业大学信息学院 2026—2027 学年第 1 学期《数据库原理及应用》课程设计（2026 年 AI 融合版）。

## 1. 团队分工（3 人小组）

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
│   ├── 02_index_view.sql          # 6 个复合索引 + 15 个业务视图 + 5 个存储过程 + 5 个无递归触发器
│   ├── 03_init_data.sql           # 5 类角色、12 用户（PBKDF2加盐哈希）、10 区域、14 设备、12 传感器、10 规则、10 模板
│   ├── 04_test_data.sql           # 全表基线数据（214 行，业务表均 >= 10 条，含边界与异常状态）
│   ├── 04b_dirty_data_verify.sql  # 7 组脏数据约束与触发器拦截验证参考脚本（含防 NULL 绕过）
│   └── 05_queries.sql             # 5 条业务线 × 3 组关键业务 SQL（每组 A/B 等价双实现，共 30 条）
├── app/
│   ├── config.py                  # 读取本地 .env 配置 SQLAlchemy 引擎（不硬编码密码）
│   ├── models.py                  # 18 张表的 SQLAlchemy 2.x ORM 实体映射
│   ├── security.py                # 加盐哈希、行锁 5 次锁定、>=30 分钟会话超时、新快照实时鉴权与独立事务审计
│   └── dao.py                     # ForestryDAO（行锁/精确 1062 幂等）+ AuthorizedForestryService（RBAC + 行级范围隔离）
├── tests/
│   ├── conftest.py                # 隔离测试库 smart_forestry_pytest 自动建库清理与 pytest_results.json 输出
│   └── test_persistence.py        # 9 组单元/集成/安全/存储过程自动化测试（9/9 PASSED）
├── scripts/
│   ├── run_sql_pipeline.py        # 默认在隔离库 smart_forestry_verify 验证并断言 15/15 A/B 等价（--init-live 显式建源库）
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
3. 首次显式初始化源业务库 `smart_forestry`（仅首次或需重置源库时执行）：
   ```bash
   python scripts/run_sql_pipeline.py --init-live --no-json
   ```
4. 执行全套零污染隔离验证（均在独立临时库执行并在 `finally` 自动清理）：
   ```bash
   python scripts/run_sql_pipeline.py           # 18表/15视图/5过程/5触发器 + 15/15 组 A/B 等价校验
   python scripts/verify_dirty_data.py          # 7/7 脏数据精确错误码拦截
   python -m pytest tests/test_persistence.py -v # 9/9 持久层/安全/RBAC/存储过程集成测试
   python scripts/backup_restore_drill.py       # 全量逻辑快照隔离恢复 + 全 18 表 SHA-256 + 5/5 过程冒烟
   python scripts/benchmark_explain.py          # Q1 四组因子分解（3.51x）与 Q2 真实 Top20（5.12x）
   ```
