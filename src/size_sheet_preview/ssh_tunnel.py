from __future__ import annotations

import logging
import socket
import subprocess
import tempfile
import time
from typing import IO

from .runtime_config import SSHTunnelSettings


LOGGER = logging.getLogger(__name__)


class SSHTunnelError(RuntimeError):
    pass


class SSHTunnel:
    def __init__(self, settings: SSHTunnelSettings, startup_timeout: float = 15.0) -> None:
        self.settings = settings
        self.startup_timeout = startup_timeout
        self.process: subprocess.Popen[bytes] | None = None
        self.stderr_file: IO[bytes] | None = None

    def __enter__(self) -> SSHTunnel:
        self.start()
        return self

    def __exit__(self, exc_type: object, exc: object, traceback: object) -> None:
        self.close()

    def start(self) -> None:
        if not self.settings.enabled:
            return
        self.settings.validate()
        if self._port_open():
            raise SSHTunnelError(
                f"Local SSH tunnel port is already in use: "
                f"{self.settings.local_bind_host}:{self.settings.local_bind_port}"
            )
        assert self.settings.private_key_path is not None
        forwarding = (
            f"{self.settings.local_bind_host}:{self.settings.local_bind_port}:"
            f"{self.settings.remote_bind_host}:{self.settings.remote_bind_port}"
        )
        command = [
            "ssh",
            "-N",
            "-T",
            "-L",
            forwarding,
            "-p",
            str(self.settings.port),
            "-i",
            str(self.settings.private_key_path),
            "-o",
            "BatchMode=yes",
            "-o",
            "ExitOnForwardFailure=yes",
            "-o",
            "StrictHostKeyChecking=yes",
            "-o",
            f"UserKnownHostsFile={self.settings.known_hosts_path}",
            "-o",
            "ServerAliveInterval=30",
            "-o",
            "ServerAliveCountMax=3",
            f"{self.settings.user}@{self.settings.host}",
        ]
        self.stderr_file = tempfile.TemporaryFile()
        LOGGER.info(
            "Starting SSH tunnel %s:%s -> %s:%s",
            self.settings.local_bind_host,
            self.settings.local_bind_port,
            self.settings.remote_bind_host,
            self.settings.remote_bind_port,
        )
        self.process = subprocess.Popen(
            command,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=self.stderr_file,
        )
        deadline = time.monotonic() + self.startup_timeout
        while time.monotonic() < deadline:
            if self.process.poll() is not None:
                raise SSHTunnelError(self._failure_message())
            if self._port_open():
                return
            time.sleep(0.1)
        self.close()
        raise SSHTunnelError("SSH tunnel did not become ready before the startup timeout")

    def close(self) -> None:
        process = self.process
        self.process = None
        if process is not None and process.poll() is None:
            process.terminate()
            try:
                process.wait(timeout=5)
            except subprocess.TimeoutExpired:
                process.kill()
                process.wait(timeout=5)
        if self.stderr_file is not None:
            self.stderr_file.close()
            self.stderr_file = None

    def _port_open(self) -> bool:
        try:
            with socket.create_connection(
                (self.settings.local_bind_host, self.settings.local_bind_port), timeout=0.2
            ):
                return True
        except OSError:
            return False

    def _failure_message(self) -> str:
        if self.stderr_file is None:
            return "SSH tunnel process exited"
        self.stderr_file.seek(0)
        detail = self.stderr_file.read().decode("utf-8", errors="replace").strip()
        return detail or "SSH tunnel process exited"
