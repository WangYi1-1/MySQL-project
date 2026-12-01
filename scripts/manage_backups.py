"""Weekly MySQL snapshot, daily binlog archive, and recovery on a separate instance."""
import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path
from tempfile import TemporaryDirectory

import pymysql

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from app.config import load_env

SYSTEM_SCHEMAS = {"mysql", "sys", "information_schema", "performance_schema"}
DEFAULT_BIN = Path(r"C:\Program Files\MySQL\MySQL Server 8.0\bin")


def connect(config):
    return pymysql.connect(
        host=config["MYSQL_HOST"], port=int(config["MYSQL_PORT"]),
        user=config["MYSQL_USER"], password=config["MYSQL_PASSWORD"],
        charset="utf8mb4", autocommit=True,
    )


def client_args(bindir, name, config):
    return [
        str(bindir / (name + ".exe")), "--no-defaults", "--protocol=TCP",
        f"--host={config['MYSQL_HOST']}", f"--port={config['MYSQL_PORT']}",
        f"--user={config['MYSQL_USER']}",
    ]


def run(command, config=None, *, stdin=None, stdout=None):
    env = os.environ.copy()
    env.pop("MYSQL_PWD", None)
    if config is not None:
        env["MYSQL_PWD"] = config["MYSQL_PASSWORD"]
    result = subprocess.run(command, stdin=stdin, stdout=stdout, stderr=subprocess.PIPE, env=env)
    if result.returncode:
        error = result.stderr.decode("utf-8", errors="replace").strip()
        raise RuntimeError(f"{Path(command[0]).name} failed ({result.returncode}): {error}")


def checked_schema(name):
    if not re.fullmatch(r"[A-Za-z0-9_]{1,64}", name) or name.lower() in SYSTEM_SCHEMAS:
        raise ValueError("Expected a non-system project schema name")
    return name


def log_number(name):
    if not re.fullmatch(r"[A-Za-z0-9_.-]+\.\d{6,}", name):
        raise ValueError(f"Invalid binary log name: {name}")
    prefix, number = name.rsplit(".", 1)
    return prefix, int(number)


def digest(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def copy_checked(source, destination, expected):
    destination.parent.mkdir(parents=True, exist_ok=True)
    if destination.exists():
        if digest(destination) != expected:
            raise ValueError(f"Backup already exists with different contents: {destination}")
        return
    with TemporaryDirectory(prefix=".copy-", dir=destination.parent) as work:
        candidate = Path(work) / destination.name
        shutil.copyfile(source, candidate)
        if digest(candidate) != expected:
            raise ValueError(f"Backup copy checksum mismatch: {destination}")
        candidate.rename(destination)


def read_manifest(snapshot):
    manifest = json.loads((snapshot / "manifest.json").read_text(encoding="utf-8"))
    checked_schema(manifest["database"])
    log_number(manifest["start_log"])
    if manifest["start_position"] < 4:
        raise ValueError("Invalid start position")
    if digest(snapshot / "full.sql") != manifest["sha256"]:
        raise ValueError("Full snapshot checksum mismatch")
    return manifest


def copy_offline(snapshot, root):
    if root is None:
        return
    root = root.resolve(strict=True)
    snapshot = snapshot.resolve()
    destination = root / snapshot.name
    if not root.is_dir() or snapshot == destination or snapshot in root.parents:
        raise ValueError("Offline root must be an existing separate backup directory")
    manifest = read_manifest(snapshot)
    copy_checked(snapshot / "full.sql", destination / "full.sql", manifest["sha256"])
    for sidecar in sorted((snapshot / "binlog").glob("*.sha256")):
        name = sidecar.stem
        log_number(name)
        expected = sidecar.read_text(encoding="ascii").strip()
        copy_checked(snapshot / "binlog" / name, destination / "binlog" / name, expected)
        copy_checked(sidecar, destination / "binlog" / sidecar.name, digest(sidecar))
    source_manifest = snapshot / "manifest.json"
    copy_checked(source_manifest, destination / source_manifest.name, digest(source_manifest))
    print(f"Verified offline copy: {destination}")


def weekly(args):
    config = load_env(args.source_config)
    database = checked_schema(config["MYSQL_DATABASE"])
    with connect(config) as connection, connection.cursor() as cursor:
        cursor.execute("SELECT @@server_uuid, @@log_bin, @@binlog_format")
        server_uuid, log_enabled, log_format = cursor.fetchone()
    if not log_enabled or log_format != "ROW":
        raise ValueError("Weekly recovery snapshots require MySQL binary logging in ROW format")
    if args.retention_days < 14:
        raise ValueError("Keep at least 14 days for two weekly backup chains")
    started = datetime.now(timezone.utc)
    args.backup_root.mkdir(parents=True, exist_ok=True)
    name = f"{database}_{started:%Y%m%dT%H%M%S%fZ}"
    with TemporaryDirectory(prefix=".backup-", dir=args.backup_root) as work:
        bundle = Path(work) / name
        bundle.mkdir()
        dump = bundle / "full.sql"
        cmd = client_args(args.mysql_bin, "mysqldump", config) + [
            "--default-character-set=utf8mb4", "--single-transaction", "--source-data=2",
            "--set-gtid-purged=OFF", "--no-tablespaces", "--routines", "--triggers",
            "--events", "--skip-add-drop-table", database,
        ]
        with dump.open("wb") as stream:
            run(cmd, config, stdout=stream)
        with dump.open("rb") as stream:
            header = stream.read(65536)
        coordinate = re.search(
            rb"(?:SOURCE|MASTER)_LOG_FILE='([^']+)',\s*(?:SOURCE|MASTER)_LOG_POS=(\d+)", header
        )
        if coordinate is None:
            raise ValueError("mysqldump did not include a binary log file and position")
        start_log = coordinate[1].decode("ascii")
        log_number(start_log)
        manifest = {
            "database": database, "source_uuid": server_uuid,
            "created_utc": started.isoformat(),
            "retain_until_utc": (started + timedelta(days=args.retention_days)).isoformat(),
            "start_log": start_log, "start_position": int(coordinate[2]),
            "sha256": digest(dump),
        }
        (bundle / "manifest.json").write_text(
            json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )
        snapshot = args.backup_root / name
        bundle.rename(snapshot)
    print(f"Full snapshot: {snapshot.name} ({start_log}:{manifest['start_position']})")
    copy_offline(snapshot, args.offline_root)


def daily(args):
    snapshot = args.snapshot.resolve(strict=True)
    manifest = read_manifest(snapshot)
    config = load_env(args.source_config)
    if config["MYSQL_DATABASE"] != manifest["database"]:
        raise ValueError("Source database does not match snapshot")
    with connect(config) as connection, connection.cursor() as cursor:
        cursor.execute("SELECT @@server_uuid, @@log_bin, @@binlog_format")
        server_uuid, log_enabled, log_format = cursor.fetchone()
        if server_uuid != manifest["source_uuid"] or not log_enabled or log_format != "ROW":
            raise ValueError("Source UUID or binary logging settings do not match snapshot")
        cursor.execute("SHOW DATABASES")
        schemas = {row[0] for row in cursor.fetchall()} - SYSTEM_SCHEMAS
        if schemas != {manifest["database"]}:
            raise ValueError("The daily command requires a dedicated project instance")
        if args.rotate:
            cursor.execute("FLUSH BINARY LOGS")
        cursor.execute("SHOW BINARY LOGS")
        server_logs = cursor.fetchall()
    prefix, start_number = log_number(manifest["start_log"])
    active_prefix, active_number = log_number(server_logs[-1][0])
    if active_prefix != prefix or active_number < start_number:
        raise ValueError("Server binary logs are no longer in the snapshot's sequence")
    available = {name: (size, encrypted) for name, size, encrypted in server_logs[:-1]}
    archive = snapshot / "binlog"
    archive.mkdir(exist_ok=True)
    suffix_width = len(manifest["start_log"].rsplit(".", 1)[1])
    for number in range(start_number, active_number):
        name = f"{prefix}.{number:0{suffix_width}d}"
        path, sidecar = archive / name, archive / (name + ".sha256")
        if sidecar.exists():
            if digest(path) != sidecar.read_text(encoding="ascii").strip():
                raise ValueError(f"Archived binary log checksum mismatch: {name}")
            continue
        if name not in available:
            raise ValueError(f"Binary log chain is incomplete: {name} was purged before archiving")
        size, encrypted = available[name]
        if encrypted == "Yes":
            raise ValueError("Encrypted server binary logs require a separate approved backup workflow")
        if path.exists():
            # Recover from a prior attempt that wrote the file before its sidecar.
            if path.stat().st_size != size:
                raise ValueError(f"Incomplete unverified log already exists: {path}")
        with TemporaryDirectory(prefix=".binlog-", dir=archive) as work:
            run(client_args(args.mysql_bin, "mysqlbinlog", config) + [
                "--read-from-remote-server", "--raw",
                "--result-file=" + str(Path(work)) + os.sep, name,
            ], config)
            downloaded = Path(work) / name
            if downloaded.stat().st_size != size:
                raise ValueError(f"Binary log file is incomplete: {name}")
            saved_hash = digest(downloaded)
            copy_checked(downloaded, path, saved_hash)
            completed = Path(work) / sidecar.name
            completed.write_text(saved_hash + "\n", encoding="ascii")
            completed.rename(sidecar)
        print(f"Archived {name} ({size} bytes)")
    print(f"Verified {active_number - start_number} closed binary logs in chain")
    copy_offline(snapshot, args.offline_root)


def recovery_logs(snapshot, manifest, end_log, end_position):
    prefix, start_number = log_number(manifest["start_log"])
    end_prefix, end_number = log_number(end_log)
    if (end_prefix != prefix or end_number < start_number or end_position < 4
            or (end_number == start_number and end_position < manifest["start_position"])):
        raise ValueError("Recovery end must be after the snapshot start within the same log sequence")
    suffix_width = len(manifest["start_log"].rsplit(".", 1)[1])
    paths = []
    for number in range(start_number, end_number + 1):
        name = f"{prefix}.{number:0{suffix_width}d}"
        path = snapshot / "binlog" / name
        sidecar = path.with_name(name + ".sha256")
        if digest(path) != sidecar.read_text(encoding="ascii").strip():
            raise ValueError(f"Archived binary log checksum mismatch: {name}")
        paths.append(path)
    if paths[-1].stat().st_size < end_position:
        raise ValueError("Recovery end is beyond the archived log")
    return paths


def restore(args):
    snapshot = args.snapshot.resolve(strict=True)
    manifest = read_manifest(snapshot)
    source_db = manifest["database"]
    logs = recovery_logs(snapshot, manifest, args.end_log, args.end_position)
    target = {
        "MYSQL_HOST": "127.0.0.1", "MYSQL_PORT": args.target_port,
        "MYSQL_USER": args.target_user, "MYSQL_PASSWORD": os.getenv("FORESTRY_RESTORE_PASSWORD", ""),
    }
    with connect(target) as connection, connection.cursor() as cursor:
        cursor.execute("SELECT @@server_uuid, @@event_scheduler")
        target_uuid, scheduler = cursor.fetchone()
        if target_uuid == manifest["source_uuid"] or scheduler not in ("OFF", "DISABLED"):
            raise ValueError("Recovery requires a separate instance with event_scheduler=OFF or DISABLED")
        cursor.execute("SHOW DATABASES")
        if {row[0] for row in cursor.fetchall()} - SYSTEM_SCHEMAS:
            raise ValueError("Recovery target must contain no non-system databases")
        with TemporaryDirectory(prefix=".replay-", dir=snapshot.parent) as work:
            sql = Path(work) / "replay.sql"
            with sql.open("wb") as stream:
                run([
                    str(args.mysql_bin / "mysqlbinlog.exe"), "--no-defaults",
                    f"--database={source_db}", "--skip-gtids", "--disable-log-bin",
                    "--verify-binlog-checksum", f"--start-position={manifest['start_position']}",
                    f"--stop-position={args.end_position}", *map(str, logs),
                ], stdout=stream)
            cursor.execute("SET SESSION sql_log_bin=0")
            cursor.execute(
                f"CREATE DATABASE `{source_db}` CHARACTER SET utf8mb4 COLLATE utf8mb4_0900_ai_ci"
            )
            mysql = client_args(args.mysql_bin, "mysql", target) + [
                "--default-character-set=utf8mb4", "--init-command=SET SESSION sql_log_bin=0",
                source_db,
            ]
            for path in (snapshot / "full.sql", sql):
                with path.open("rb") as stream:
                    run(mysql, target, stdin=stream)
        cursor.execute(f"SHOW FULL TABLES FROM `{source_db}` WHERE Table_type='BASE TABLE'")
        counts = {}
        for table, _ in cursor.fetchall():
            cursor.execute(f"SELECT COUNT(*) FROM `{source_db}`.`{table.replace(chr(96), chr(96) * 2)}`")
            counts[table] = cursor.fetchone()[0]
        print(json.dumps({
            "database": source_db, "restored_before": f"{args.end_log}:{args.end_position}",
            "table_counts": counts,
        }, ensure_ascii=False, indent=2))


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--mysql-bin", type=Path, default=DEFAULT_BIN)
    actions = parser.add_subparsers(dest="action", required=True)
    full = actions.add_parser("weekly", help="Create a full snapshot with its binary log start position")
    full.add_argument("--backup-root", type=Path, default=ROOT / "backups" / "disaster")
    full.add_argument("--retention-days", type=int, default=35)
    incremental = actions.add_parser("daily", help="Archive newly closed logs for a dedicated project instance")
    incremental.add_argument("snapshot", type=Path)
    incremental.add_argument("--dedicated-source", action="store_true", required=True)
    incremental.add_argument("--rotate", action="store_true", help="Close today's log before archiving")
    for action in (full, incremental):
        action.add_argument("--source-config", type=Path)
        action.add_argument("--offline-root", type=Path)
    pitr = actions.add_parser("restore", help="Restore to a transaction boundary on a separate empty local instance")
    pitr.add_argument("snapshot", type=Path)
    pitr.add_argument("--target-port", type=int, required=True)
    pitr.add_argument("--target-user", default="root")
    pitr.add_argument("--end-log", required=True)
    pitr.add_argument("--end-position", type=int, required=True)
    args = parser.parse_args()
    try:
        {"weekly": weekly, "daily": daily, "restore": restore}[args.action](args)
    except (pymysql.MySQLError, OSError, RuntimeError, ValueError) as error:
        parser.exit(1, f"Backup operation failed: {error}\n")


if __name__ == "__main__":
    main()
