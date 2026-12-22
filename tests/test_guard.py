from __future__ import annotations

import os
from pathlib import Path

import pytest

from conftest import assert_refused_unchanged, call
from hermes_office import guard
from hermes_office.errors import FileLockedError
from hermes_office.guard import sha256


def _lock_target(monkeypatch, target: Path, failures: int | None = None) -> dict[str, int]:
    real_replace = os.replace
    calls = {"n": 0}

    def fake_replace(src, dst):
        if Path(dst).resolve() == target.resolve():
            calls["n"] += 1
            if failures is None or calls["n"] <= failures:
                raise PermissionError(13, "Access is denied", str(dst))
        return real_replace(src, dst)

    monkeypatch.setattr(guard.os, "replace", fake_replace)
    monkeypatch.setattr(guard, "_replace_attempts", lambda: 3)
    monkeypatch.setattr(guard.time, "sleep", lambda _: None)
    return calls


def test_replace_file_retries_a_transient_lock(tmp_path, monkeypatch) -> None:
    src = tmp_path / "src"
    dst = tmp_path / "dst"
    src.write_bytes(b"new")
    dst.write_bytes(b"old")
    calls = _lock_target(monkeypatch, dst, failures=2)
    guard.replace_file(src, dst)
    assert calls["n"] == 3
    assert dst.read_bytes() == b"new"
    assert not src.exists()


def test_replace_file_persistent_lock_raises_clear_error(tmp_path, monkeypatch) -> None:
    src = tmp_path / "src"
    dst = tmp_path / "dst"
    src.write_bytes(b"new")
    dst.write_bytes(b"old")
    _lock_target(monkeypatch, dst)
    with pytest.raises(FileLockedError) as excinfo:
        guard.replace_file(src, dst)
    assert "open in another program" in str(excinfo.value)
    assert dst.read_bytes() == b"old"
    assert src.read_bytes() == b"new"


def test_locked_docx_target_is_refused_with_actionable_message(files, monkeypatch) -> None:
    path = files["docx"]
    before = sha256(path)
    _lock_target(monkeypatch, path)
    out = assert_refused_unchanged(
        "docx_tracked_edit",
        {"path": str(path), "find": "within 30 days", "replace": "within 45 days"},
        path,
    )
    assert out["reason"] == "file_locked"
    assert "Close the file" in out["hint"]
    assert sha256(path) == before


def test_locked_xlsx_target_is_refused_with_actionable_message(files, monkeypatch) -> None:
    path = files["xlsx"]
    before = sha256(path)
    _lock_target(monkeypatch, path)
    out = assert_refused_unchanged(
        "xlsx_edit",
        {"path": str(path), "ops": [{"op": "set", "ref": "Budget!C4", "number": 13500}]},
        path,
    )
    assert out["reason"] == "file_locked"
    assert "Close the file" in out["hint"]
    assert sha256(path) == before


def test_locked_pptx_target_is_refused_with_actionable_message(files, monkeypatch) -> None:
    path = files["pptx"]
    before = sha256(path)
    _lock_target(monkeypatch, path)
    out = assert_refused_unchanged(
        "pptx_edit_shape",
        {"path": str(path), "slide": 1, "shape": "Revenue", "ops": [{"op": "replace_text", "find": "12%", "replace": "15%"}]},
        path,
    )
    assert out["reason"] == "file_locked"
    assert "Close the file" in out["hint"]
    assert sha256(path) == before
