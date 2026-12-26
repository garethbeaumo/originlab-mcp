"""Deterministic manager/session regressions; no real COM process is touched."""

from __future__ import annotations

import threading

import pytest

from originlab_mcp.tools.data import register_data_tools
from originlab_mcp.tools.export import register_export_tools
from originlab_mcp.tools.system import register_system_tools


@pytest.fixture
def tools(dummy_mcp, fresh_manager, fake_origin):
    for register in (register_data_tools, register_export_tools, register_system_tools):
        register(dummy_mcp, fresh_manager)
    return dummy_mcp.tools


def test_clear_save_and_mutation_are_same_dispatch(tools, fresh_manager, fake_origin, tmp_path, monkeypatch):
    monkeypatch.setenv("ORIGINLAB_MCP_AUTOSAVE_REQUIRED", "1")
    first, second = (str(tmp_path / name) for name in ("first.opju", "second.opju"))
    fake_origin.project_path = first
    first_sheet = fake_origin.new_sheet(lname="SameName")
    first_sheet.from_list(0, [1])
    second_sheet = fake_origin.new_sheet(lname="OtherBook")
    second_sheet.from_list(0, [2])
    # Two projects can have exactly the same sheet name. Simulate a competing
    # MCP project switch whenever a standalone preflight dispatch releases.
    first_book, second_book = fake_origin.books
    second_sheet.name = first_sheet.name
    fake_origin.books = [first_book]
    fresh_manager.active_worksheet = first_sheet.name
    original_execute = fresh_manager.execute
    def competing_dispatch(func, *args, **kwargs):
        response = original_execute(func, *args, **kwargs)
        if fake_origin.saved_paths and first_sheet.to_list(0) == [1]:
            fake_origin.project_path = second
            fake_origin.books = [second_book]
        return response
    monkeypatch.setattr(fresh_manager, "execute", competing_dispatch)

    result = tools["clear_worksheet"]()
    assert result["ok"], result
    assert fake_origin.saved_paths == [first]
    assert first_sheet.to_list(0) == []
    assert second_sheet.to_list(0) == [2]


def test_timeout_during_preflight_cannot_start_late_mutation(tools, fresh_manager, fake_origin, tmp_path, monkeypatch):
    monkeypatch.setenv("ORIGINLAB_MCP_DISPATCH_TIMEOUT", "0.05")
    monkeypatch.setenv("ORIGINLAB_MCP_AUTOSAVE_REQUIRED", "1")
    fake_origin.project_path = str(tmp_path / "work.opju")
    entered, unblock = threading.Event(), threading.Event()
    mutations = []
    def slow_save(_path):
        entered.set()
        assert unblock.wait(2)
        return True
    monkeypatch.setattr(fake_origin, "save", slow_save)
    monkeypatch.setattr(fake_origin, "new", lambda: mutations.append("new"))
    try:
        result = tools["new_project"]()
        assert entered.is_set()
        assert not result["ok"] and result["error"]["type"] == "timeout"
    finally:
        unblock.set()
        # Wait for the late save to leave the manager lock. No mutation may
        # begin after the deadline, even though the save itself completed.
        fresh_manager.execute(lambda _op: None, dispatch_timeout=0)
    assert mutations == []


def test_no_mutation_after_connection_probe_exceeds_deadline(tools, fresh_manager, fake_origin, monkeypatch):
    monkeypatch.setenv("ORIGINLAB_MCP_DISPATCH_TIMEOUT", "0.05")
    entered, unblock = threading.Event(), threading.Event()
    mutations = []
    def slow_probe(_kind):
        entered.set()
        assert unblock.wait(2)
        return "Origin"
    monkeypatch.setattr(fake_origin, "path", slow_probe)
    monkeypatch.setattr(fake_origin, "new_sheet", lambda **k: mutations.append("new_sheet"))
    try:
        result = tools["import_data_from_text"]("X,Y\n1,2")
        assert entered.is_set()
        assert not result["ok"] and result["error"]["type"] == "timeout"
    finally:
        unblock.set()
        fresh_manager.execute(lambda _op: None, dispatch_timeout=0)
    assert mutations == []


def test_known_readonly_project_not_overwritten(tools, fresh_manager, fake_origin, tmp_path, monkeypatch):
    monkeypatch.setenv("ORIGINLAB_MCP_AUTOSAVE_INTERVAL", "off")
    monkeypatch.setenv("ORIGINLAB_MCP_AUTOSAVE", "1")
    path = tmp_path / "readonly.opju"
    path.touch()
    opened = tools["open_project"](str(path), readonly=True)
    assert opened["ok"]
    monkeypatch.setenv("ORIGINLAB_MCP_AUTOSAVE_INTERVAL", "3600")
    try:
        periodic = fresh_manager.periodic_autosave_tick()
        preflight = fresh_manager.preflight_autosave("new_project")
        explicit = tools["save_project"](str(path))
        implicit = tools["save_project"]()
        assert not periodic["saved"] and not preflight["saved"]
        assert not explicit["ok"] and not implicit["ok"]
        assert fake_origin.saved_paths == []
        copy = tmp_path / "copy.opju"
        assert tools["save_project"](str(copy))["ok"]
        assert tools["save_project"]()["ok"]
        assert fake_origin.saved_paths == [str(copy), str(copy)]
    finally:
        fresh_manager.shutdown()


def test_close_failure_is_not_success(tools, fake_origin, monkeypatch):
    monkeypatch.setenv("ORIGINLAB_MCP_AUTOSAVE", "off")
    def fail():
        raise RuntimeError("controlled exit failure")
    monkeypatch.setattr(fake_origin, "exit", fail)
    response = tools["close_origin"]()
    assert not response["ok"]


def test_strict_preflight_blocks_readonly_project_change(tools, fresh_manager, fake_origin, tmp_path, monkeypatch):
    monkeypatch.setenv("ORIGINLAB_MCP_AUTOSAVE_REQUIRED", "0")
    path = tmp_path / "readonly.opju"
    path.touch()
    assert tools["open_project"](str(path), readonly=True)["ok"]
    monkeypatch.setenv("ORIGINLAB_MCP_AUTOSAVE_REQUIRED", "1")
    before = fake_origin.books[:]
    result = tools["new_project"]()
    assert not result["ok"] and result["error"]["target"] == "autosave"
    assert fake_origin.saved_paths == []
    assert fake_origin.books == before
