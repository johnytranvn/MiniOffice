"""Core services: config, secrets, SQLite history, backups, safe save, paths, logging, search."""
from __future__ import annotations

import logging
import os
from pathlib import Path

import pytest

from minioffice.core import config as cfgmod
from minioffice.core.database import Database
from minioffice.core.file_manager import FileAccessError, check_readable, safe_save
from minioffice.core.logger import RedactingFilter, redact, register_secret, setup_logging
from minioffice.core.paths import app_data_dir, normalize_user_path


def test_data_dir_is_isolated():
    assert str(app_data_dir()).startswith(os.environ["MINIOFFICE_HOME"])


def test_config_roundtrip_and_validation():
    cfgmod.reset_config_cache()
    cfg = cfgmod.load_config()
    assert cfg.ai.enabled is False  # AI is off by default
    cfg.theme = "dark"
    cfg.ai.model = "local-model"
    cfgmod.save_config(cfg)
    cfgmod.reset_config_cache()
    again = cfgmod.load_config()
    assert again.theme == "dark" and again.ai.model == "local-model"
    bad = cfgmod.AppConfig.from_dict({"theme": "purple", "max_recent": "x", "ai": {"enabled": "yes"}})
    assert bad.theme == "light" and bad.max_recent == 30 and bad.ai.enabled is False
    again.theme = "light"
    cfgmod.save_config(again)


def test_api_key_stored_outside_config_and_not_logged(caplog):
    cfgmod.save_api_key("sk-test-1234567890abcdef")
    assert cfgmod.load_api_key() == "sk-test-1234567890abcdef"
    assert "sk-test" not in Path(cfgmod.config_file()).read_text(encoding="utf-8") if cfgmod.config_file().exists() else True
    assert b"sk-test-1234567890abcdef" not in cfgmod.secrets_file().read_bytes()
    assert "sk-test-1234567890abcdef" not in redact("key=sk-test-1234567890abcdef")
    assert "***" in redact("Authorization: Bearer abc.def-ghi")
    cfgmod.save_api_key("")
    assert cfgmod.load_api_key() == ""


def test_logger_redacts_records():
    setup_logging()
    register_secret("supersecretvalue")
    rec = logging.LogRecord("minioffice.x", logging.INFO, __file__, 1, "token %s", ("supersecretvalue",), None)
    RedactingFilter().filter(rec)
    assert "supersecretvalue" not in rec.getMessage()


def test_recent_files_db(tmp_path):
    db = Database(tmp_path / "t.db")
    for i in range(5):
        db.touch_recent(f"/docs/file{i}.docx", "writer", 100)
    db.touch_recent("/docs/file1.docx", "writer", 100)
    rec = db.list_recent(10)
    assert rec[0].path == "/docs/file1.docx" and rec[0].open_count == 2
    assert [r.name for r in db.list_recent(10, query="file3")] == ["file3.docx"]
    assert db.list_recent(10, query="%") == []  # LIKE wildcards are escaped
    db.set_pinned("/docs/file0.docx", True)
    db.trim_recent(2)
    names = [r.name for r in db.list_recent(10)]
    assert "file0.docx" in names and len(names) == 2
    db.clear_recent()
    assert [r.name for r in db.list_recent(10)] == ["file0.docx"]
    db.close()


def test_safe_save_backup_and_atomicity(tmp_path):
    from minioffice.services.backup_service import get_backup_service

    target = tmp_path / "doc.txt"
    target.write_text("v1", encoding="utf-8")
    safe_save(target, lambda tmp: tmp.write_text("v2", encoding="utf-8"))
    assert target.read_text(encoding="utf-8") == "v2"
    backups = get_backup_service().list_backups(target)
    assert backups and Path(backups[0][0]).read_text(encoding="utf-8") == "v1"

    def failing(tmp):
        tmp.write_text("partial", encoding="utf-8")
        raise RuntimeError("disk full")

    with pytest.raises(RuntimeError):
        safe_save(target, failing)
    assert target.read_text(encoding="utf-8") == "v2"
    with pytest.raises(FileAccessError):
        safe_save(target, lambda tmp: None)  # empty output is refused
    assert target.read_text(encoding="utf-8") == "v2"
    assert not [p for p in tmp_path.iterdir() if p.name.startswith(".~mo_")]


def test_backup_pruning(tmp_path):
    from minioffice.services.backup_service import get_backup_service

    cfg = cfgmod.load_config()
    old = cfg.backups_to_keep
    cfg.backups_to_keep = 2
    try:
        target = tmp_path / "p.txt"
        target.write_text("0", encoding="utf-8")
        for i in range(1, 5):
            safe_save(target, lambda tmp, i=i: tmp.write_text(str(i), encoding="utf-8"))
        assert len(get_backup_service().list_backups(target)) == 2
    finally:
        cfg.backups_to_keep = old


def test_path_checks(tmp_path):
    with pytest.raises(FileAccessError):
        check_readable(tmp_path / "missing.docx")
    with pytest.raises(FileAccessError):
        check_readable(tmp_path)
    with pytest.raises(ValueError):
        normalize_user_path("\\\\.\\PhysicalDrive0")
    with pytest.raises(ValueError):
        normalize_user_path("bad\x00name")


def test_folder_search(data_dir):
    from minioffice.services.search_service import iter_documents

    found = {p.name for p in iter_documents(data_dir, "slides")}
    assert "multi_slides.pptx" in found and all("slides" in n for n in found)
