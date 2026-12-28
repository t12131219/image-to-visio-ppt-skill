"""Shared pytest fixtures: PID-bound Visio COM session + zero-leak Office guard."""

from __future__ import annotations

from pathlib import Path
import sys
import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "plugins" / "visio-forge" / "skills" / "visio-forge" / "scripts"
FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from com_utils import list_office_pids, powerpoint_app_session, visio_app_session


@pytest.fixture(scope="session", autouse=True)
def office_zero_leak_guard():
    """Verify no new VISIO.EXE / WINWORD.EXE / POWERPNT.EXE PIDs leak after the session."""
    before = {
        img: list_office_pids(img)
        for img in ("VISIO.EXE", "WINWORD.EXE", "POWERPNT.EXE")
    }
    yield
    leaked: dict[str, list[int]] = {}
    for img, old_pids in before.items():
        new_pids = sorted(list_office_pids(img) - old_pids)
        if new_pids:
            leaked[img] = new_pids
    assert not leaked, f"Leaked Office PIDs after test session: {leaked}"


@pytest.fixture(scope="session")
def visio_session():
    """Session-scoped headless Visio.InvisibleApp instance with keep-alive doc."""
    with visio_app_session() as (app, pid):
        keep_alive = app.Documents.Add("")
        try:
            yield app, pid
        finally:
            try:
                keep_alive.Saved = True
                keep_alive.Close()
            except Exception:
                pass


@pytest.fixture(scope="session")
def ppt_session():
    """Session-scoped headless PowerPoint.Application instance with keep-alive presentation."""
    with powerpoint_app_session() as (app, pid):
        keep_alive = app.Presentations.Add(WithWindow=False)
        try:
            yield app, pid
        finally:
            try:
                keep_alive.Close()
            except Exception:
                pass
