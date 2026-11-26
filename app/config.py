# -*- coding: utf-8 -*-
"""Database configuration loader reading from local .env (never hardcoding credentials)."""
import os
from pathlib import Path
from urllib.parse import quote_plus
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker, declarative_base

PROJECT_ROOT = Path(__file__).resolve().parent.parent


def load_env(env_path: Path | None = None) -> dict[str, str]:
    path = env_path or (PROJECT_ROOT / ".env")
    cfg: dict[str, str] = {}
    if path.exists():
        for raw_line in path.read_text(encoding="utf-8").splitlines():
            line = raw_line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            cfg[k.strip()] = v.strip()
    return {
        "MYSQL_HOST": os.getenv("MYSQL_HOST", cfg.get("MYSQL_HOST", "127.0.0.1")),
        "MYSQL_PORT": os.getenv("MYSQL_PORT", cfg.get("MYSQL_PORT", "3306")),
        "MYSQL_USER": os.getenv("MYSQL_USER", cfg.get("MYSQL_USER", "root")),
        "MYSQL_PASSWORD": os.getenv("MYSQL_PASSWORD", cfg.get("MYSQL_PASSWORD", "")),
        "MYSQL_DATABASE": os.getenv("MYSQL_DATABASE", cfg.get("MYSQL_DATABASE", "smart_forestry")),
    }


def build_database_url() -> str:
    env = load_env()
    pw_enc = quote_plus(env["MYSQL_PASSWORD"])
    return (
        f"mysql+pymysql://{env['MYSQL_USER']}:{pw_enc}"
        f"@{env['MYSQL_HOST']}:{env['MYSQL_PORT']}/{env['MYSQL_DATABASE']}?charset=utf8mb4"
    )


engine = create_engine(
    build_database_url(),
    pool_size=10,
    max_overflow=5,
    pool_pre_ping=True,
    echo=False,
)

SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
Base = declarative_base()
