from __future__ import annotations

from dataclasses import dataclass
import os
from pathlib import Path
import re

from dotenv import load_dotenv


SCHEMA_PATTERN = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")


def load_environment(path: Path | None = None) -> None:
    """Load local development values without overriding injected server variables."""
    load_dotenv(dotenv_path=path or Path(".env"), override=False)


def _boolean(name: str, default: bool = False) -> bool:
    raw = os.getenv(name)
    if raw is None:
        return default
    normalized = raw.strip().lower()
    if normalized in {"1", "true", "yes", "on"}:
        return True
    if normalized in {"0", "false", "no", "off"}:
        return False
    raise ValueError(f"{name} must be true or false")


def _integer(name: str, default: int, *, minimum: int = 1, maximum: int = 65535) -> int:
    raw = os.getenv(name, str(default)).strip()
    try:
        value = int(raw)
    except ValueError as exc:
        raise ValueError(f"{name} must be an integer") from exc
    if not minimum <= value <= maximum:
        raise ValueError(f"{name} must be between {minimum} and {maximum}")
    return value


@dataclass(frozen=True)
class SSHTunnelSettings:
    enabled: bool
    host: str
    port: int
    user: str
    private_key_path: Path | None
    known_hosts_path: Path
    local_bind_host: str
    local_bind_port: int
    remote_bind_host: str
    remote_bind_port: int

    @classmethod
    def from_environment(cls) -> SSHTunnelSettings:
        key_value = os.getenv("SSH_PRIVATE_KEY_PATH", "").strip()
        return cls(
            enabled=_boolean("SSH_TUNNEL_ENABLED", False),
            host=os.getenv("SSH_HOST", "").strip(),
            port=_integer("SSH_PORT", 22),
            user=os.getenv("SSH_USER", "").strip(),
            private_key_path=Path(key_value).expanduser() if key_value else None,
            known_hosts_path=Path(os.getenv("SSH_KNOWN_HOSTS_PATH", "~/.ssh/known_hosts")).expanduser(),
            local_bind_host=os.getenv("SSH_LOCAL_BIND_HOST", "127.0.0.1").strip(),
            local_bind_port=_integer("SSH_LOCAL_BIND_PORT", 15432),
            remote_bind_host=os.getenv("SSH_REMOTE_BIND_HOST", "127.0.0.1").strip(),
            remote_bind_port=_integer("SSH_REMOTE_BIND_PORT", 5432),
        )

    def validate(self) -> None:
        if not self.enabled:
            return
        missing = []
        if not self.host:
            missing.append("SSH_HOST")
        if not self.user:
            missing.append("SSH_USER")
        if self.private_key_path is None:
            missing.append("SSH_PRIVATE_KEY_PATH")
        if missing:
            raise ValueError(f"SSH tunnel is missing: {', '.join(missing)}")
        assert self.private_key_path is not None
        if not self.private_key_path.is_file():
            raise ValueError(f"SSH private key does not exist: {self.private_key_path}")
        if not self.known_hosts_path.is_file():
            raise ValueError(f"SSH known_hosts does not exist: {self.known_hosts_path}")
        if not self.local_bind_host or not self.remote_bind_host:
            raise ValueError("SSH bind hosts cannot be empty")


@dataclass(frozen=True)
class DatabaseSettings:
    backend: str
    host: str
    port: int
    database: str
    user: str
    password: str
    sslmode: str
    connect_timeout: int
    schema: str
    pool_min_size: int
    pool_max_size: int
    ssh: SSHTunnelSettings

    @classmethod
    def from_environment(cls) -> DatabaseSettings:
        ssh = SSHTunnelSettings.from_environment()
        configured_backend = os.getenv("STATE_BACKEND", "auto").strip().lower()
        database = os.getenv("PGDATABASE", "").strip()
        user = os.getenv("PGUSER", "").strip()
        backend = "postgres" if configured_backend == "auto" and database and user else configured_backend
        if backend == "auto":
            backend = "sqlite"
        if backend not in {"sqlite", "postgres"}:
            raise ValueError("STATE_BACKEND must be auto, sqlite, or postgres")
        schema = os.getenv("DATABASE_SCHEMA", "size_sheet_automation").strip()
        if not SCHEMA_PATTERN.fullmatch(schema):
            raise ValueError("DATABASE_SCHEMA must contain only letters, numbers, and underscores")
        pool_min = _integer("DATABASE_POOL_MIN_SIZE", 1, maximum=100)
        pool_max = _integer("DATABASE_POOL_MAX_SIZE", 5, maximum=100)
        if pool_min > pool_max:
            raise ValueError("DATABASE_POOL_MIN_SIZE cannot exceed DATABASE_POOL_MAX_SIZE")
        return cls(
            backend=backend,
            host=os.getenv("PGHOST", "127.0.0.1").strip(),
            port=_integer("PGPORT", 5432),
            database=database,
            user=user,
            password=os.getenv("PGPASSWORD", ""),
            sslmode=os.getenv("PGSSLMODE", "prefer").strip(),
            connect_timeout=_integer("PGCONNECT_TIMEOUT", 10, maximum=300),
            schema=schema,
            pool_min_size=pool_min,
            pool_max_size=pool_max,
            ssh=ssh,
        )

    def validate_postgres(self) -> None:
        missing = [
            name
            for name, value in (
                ("PGHOST", self.host),
                ("PGDATABASE", self.database),
                ("PGUSER", self.user),
                ("PGPASSWORD", self.password),
            )
            if not value
        ]
        if missing:
            raise ValueError(f"PostgreSQL 配置缺失：{', '.join(missing)}")
        self.ssh.validate()
        if self.ssh.enabled and (
            self.host != self.ssh.local_bind_host or self.port != self.ssh.local_bind_port
        ):
            raise ValueError(
                "启用 SSH 隧道时，PGHOST/PGPORT 必须与 "
                "SSH_LOCAL_BIND_HOST/SSH_LOCAL_BIND_PORT 一致"
            )

    def connection_kwargs(self) -> dict[str, object]:
        self.validate_postgres()
        return {
            "host": self.host,
            "port": self.port,
            "dbname": self.database,
            "user": self.user,
            "password": self.password,
            "sslmode": self.sslmode,
            "connect_timeout": self.connect_timeout,
        }
