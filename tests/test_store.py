from pathlib import Path

import pytest

from expense_bot.store import LocalFileStore, StoreError, YandexDiskStore


def test_local_store_roundtrip(tmp_path: Path, sample_xlsx: Path):
    dest = tmp_path / "book.xlsx"
    dest.write_bytes(sample_xlsx.read_bytes())
    store = LocalFileStore(dest)
    got = store.download()
    assert got == dest
    store.upload(got)


class FakeResp:
    def __init__(self, payload=None, content=b"", status=200):
        self._payload = payload or {}
        self.content = content
        self.status_code = status

    def json(self):
        return self._payload


def test_yandex_download_and_upload(tmp_path: Path, monkeypatch, sample_xlsx: Path):
    cache = tmp_path / "cache.xlsx"
    body = sample_xlsx.read_bytes()

    def fake_get(url, headers=None, timeout=None):
        if "resources/download" in url:
            return FakeResp({"href": "https://down.example/file"})
        if url == "https://down.example/file":
            return FakeResp(content=body)
        if "resources/upload" in url:
            return FakeResp({"href": "https://up.example/file"})
        raise AssertionError(f"unexpected GET {url}")

    def fake_put(url, data=None, timeout=None):
        assert url == "https://up.example/file"
        return FakeResp(status=201)

    import expense_bot.store as store_mod

    monkeypatch.setattr(store_mod.requests, "get", fake_get)
    monkeypatch.setattr(store_mod.requests, "put", fake_put)

    store = YandexDiskStore("token", "/budget.xlsx", cache)
    path = store.download()
    assert path.read_bytes() == body
    store.upload(path)


def test_yandex_http_error(tmp_path: Path, monkeypatch):
    import expense_bot.store as store_mod

    monkeypatch.setattr(
        store_mod.requests,
        "get",
        lambda *a, **k: FakeResp(payload={}, status=409),
    )
    store = YandexDiskStore("t", "/p.xlsx", tmp_path / "c.xlsx")
    with pytest.raises(StoreError):
        store.download()


def test_yandex_retries_after_423(tmp_path: Path, monkeypatch):
    import expense_bot.store as store_mod

    body = b"xlsx-bytes"
    calls = {"n": 0}

    def fake_get(url, headers=None, timeout=None):
        if calls["n"] == 0:
            calls["n"] += 1
            return FakeResp(payload={}, status=423)
        if "resources/download" in url:
            return FakeResp({"href": "https://down.example/file"})
        if url == "https://down.example/file":
            return FakeResp(content=body)
        raise AssertionError(url)

    monkeypatch.setattr(store_mod.requests, "get", fake_get)
    monkeypatch.setattr(store_mod.time, "sleep", lambda _s: None)

    store = YandexDiskStore("t", "/budget.xlsx", tmp_path / "cache.xlsx")
    path = store.download()
    assert path.read_bytes() == body
    assert calls["n"] == 1
