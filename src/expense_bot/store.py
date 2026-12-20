from __future__ import annotations

from pathlib import Path
import time
from typing import Protocol
from urllib.parse import quote

import requests

API = "https://cloud-api.yandex.net/v1/disk/resources"

# Yandex Disk briefly locks a resource (423) or throttles (429); retry with backoff.
_RETRY_STATUSES = {423, 429}
_ATTEMPTS = 4
_INITIAL_DELAY = 1.0


class StoreError(RuntimeError):
    pass


class WorkbookStore(Protocol):
    def download(self) -> Path: ...
    def upload(self, local_path: Path) -> None: ...


class LocalFileStore:
    def __init__(self, path: Path):
        self.path = path

    def download(self) -> Path:
        if not self.path.exists():
            raise StoreError(f"local workbook missing: {self.path}")
        return self.path

    def upload(self, local_path: Path) -> None:
        if local_path.resolve() != self.path.resolve():
            self.path.write_bytes(local_path.read_bytes())


class YandexDiskStore:
    def __init__(self, token: str, disk_path: str, cache_path: Path):
        self.token = token
        self.disk_path = disk_path if disk_path.startswith("/") else f"/{disk_path}"
        self.cache_path = cache_path

    def _headers(self) -> dict[str, str]:
        return {"Authorization": f"OAuth {self.token}"}

    def download(self) -> Path:
        href = self._link("download")
        resp = self._send(requests.get, href, timeout=60)
        self._ok(resp, "download file")
        self.cache_path.parent.mkdir(parents=True, exist_ok=True)
        self.cache_path.write_bytes(resp.content)
        return self.cache_path

    def upload(self, local_path: Path) -> None:
        href = self._link("upload", extra={"overwrite": "true"})
        data = local_path.read_bytes()
        resp = self._send(requests.put, href, data=data, timeout=60)
        self._ok(resp, "upload file")

    def _link(self, kind: str, extra: dict | None = None) -> str:
        params = {"path": self.disk_path}
        if extra:
            params.update(extra)
        query = "&".join(f"{k}={quote(str(v), safe='/')}" for k, v in params.items())
        url = f"{API}/{kind}?{query}"
        resp = self._send(requests.get, url, headers=self._headers(), timeout=30)
        self._ok(resp, f"{kind} href")
        href = resp.json().get("href")
        if not href:
            raise StoreError(f"no href in {kind} response")
        return href

    @staticmethod
    def _send(fn, url: str, **kwargs):
        delay = _INITIAL_DELAY
        resp = None
        for attempt in range(_ATTEMPTS):
            resp = fn(url, **kwargs)
            transient = resp.status_code in _RETRY_STATUSES or resp.status_code >= 500
            if transient and attempt < _ATTEMPTS - 1:
                time.sleep(delay)
                delay *= 2
                continue
            return resp
        return resp

    @staticmethod
    def _ok(resp: requests.Response, action: str) -> None:
        if resp.status_code >= 400:
            raise StoreError(f"Yandex Disk {action} failed: HTTP {resp.status_code}")
