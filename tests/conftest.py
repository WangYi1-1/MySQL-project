# -*- coding: utf-8 -*-
"""
Pytest configuration:
- Provisions an isolated temporary database `smart_forestry_pytest` from sql/01~04 before tests
  and drops it cleanly on teardown, so live `smart_forestry` is NEVER mutated or polluted.
- Records real pass/fail counts and exact elapsed duration to docs/pytest_results.json.
"""
import json
import sys
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import quote_plus
import pymysql
import pytest
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from app.config import load_env
from scripts.run_sql_pipeline import run_sql_file, unique_database_name

TEST_DB = unique_database_name("smart_forestry_pytest")
_START_TIME = 0.0
_STATS = {"passed": 0, "failed": 0, "errors": 0, "skipped": 0, "tests": []}


def _drop_test_db(env_cfg: dict):
    conn = pymysql.connect(
        host=env_cfg["MYSQL_HOST"],
        port=int(env_cfg["MYSQL_PORT"]),
        user=env_cfg["MYSQL_USER"],
        password=env_cfg["MYSQL_PASSWORD"],
        charset="utf8mb4",
        autocommit=True,
    )
    try:
        with conn.cursor() as cur:
            cur.execute(f"DROP DATABASE IF EXISTS `{TEST_DB}`")
    finally:
        conn.close()


def pytest_sessionstart(session):
    global _START_TIME
    _START_TIME = time.perf_counter()


@pytest.hookimpl(hookwrapper=True)
def pytest_runtest_makereport(item, call):
    outcome = yield
    rep = outcome.get_result()
    if rep.when == "call":
        _STATS["tests"].append({
            "nodeid": rep.nodeid,
            "outcome": rep.outcome,
            "duration_sec": round(rep.duration, 4),
        })
        if rep.passed:
            _STATS["passed"] += 1
        elif rep.failed:
            _STATS["failed"] += 1
        elif rep.skipped:
            _STATS["skipped"] += 1
    elif rep.failed:
        _STATS["errors"] += 1


def pytest_sessionfinish(session, exitstatus):
    elapsed = round(time.perf_counter() - _START_TIME, 2)
    payload = {
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "isolated_test_db": TEST_DB,
        "exitstatus": int(exitstatus),
        "total": len(_STATS["tests"]),
        "passed": _STATS["passed"],
        "failed": _STATS["failed"],
        "errors": _STATS["errors"],
        "skipped": _STATS["skipped"],
        "duration_seconds": elapsed,
        "tests": _STATS["tests"],
    }
    out = PROJECT_ROOT / "docs" / "pytest_results.json"
    out.parent.mkdir(exist_ok=True)
    out.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


@pytest.fixture(scope="session")
def test_session_factory():
    env_cfg = load_env()
    if env_cfg["MYSQL_DATABASE"] == TEST_DB:
        raise RuntimeError(f"Refusing to run pytest when MYSQL_DATABASE == `{TEST_DB}`!")
    sql_dir = PROJECT_ROOT / "sql"
    for fname in ["01_schema.sql", "02_index_view.sql", "03_init_data.sql", "04_test_data.sql"]:
        run_sql_file(sql_dir / fname, env_cfg, TEST_DB)

    pw_enc = quote_plus(env_cfg["MYSQL_PASSWORD"])
    url = (
        f"mysql+pymysql://{env_cfg['MYSQL_USER']}:{pw_enc}"
        f"@{env_cfg['MYSQL_HOST']}:{env_cfg['MYSQL_PORT']}/{TEST_DB}?charset=utf8mb4"
    )
    eng = create_engine(url, pool_size=6, max_overflow=4, pool_pre_ping=True, echo=False)
    factory = sessionmaker(autocommit=False, autoflush=False, bind=eng)
    try:
        yield factory
    finally:
        eng.dispose()
        _drop_test_db(env_cfg)


@pytest.fixture
def db(test_session_factory):
    session = test_session_factory()
    try:
        yield session
    finally:
        session.rollback()
        session.close()
