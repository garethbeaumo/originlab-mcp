"""Scientific-data integrity regressions (portable fake backend only)."""

from __future__ import annotations

import csv
import math

import pytest

from originlab_mcp.tools.analysis import register_analysis_tools
from originlab_mcp.tools.data import register_data_tools
from originlab_mcp.tools.export import register_export_tools
from tests.fakes.origin import FakeLinearFit, FakeNLFit


@pytest.fixture
def workflow(dummy_mcp, fresh_manager, fake_origin):
    for register in (register_data_tools, register_export_tools, register_analysis_tools):
        register(dummy_mcp, fresh_manager)
    return dummy_mcp.tools, fresh_manager, fake_origin


@pytest.mark.parametrize("separator", [",", "\t", ";"])
def test_paste_delimited_quotes_and_identifier(workflow, separator):
    tools, _, origin = workflow
    cells = separator.join(["ID", "Note", "Value"])
    body = separator.join(["00123", f'"alpha{separator}beta\nline ""quoted"""', "2.5e-3"])
    result = tools["import_data_from_text"](f"{cells}\r\n{body}\r\n", separator=separator)
    assert result["ok"], result
    assert result["data"]["rows"] == 1
    assert result["data"]["cols"] == 3
    sheet = origin.find_sheet("w", result["data"]["sheet_name"])
    assert sheet.to_list(0) == ["00123"]
    assert sheet.to_list(1) == [f'alpha{separator}beta\nline "quoted"']
    assert sheet.to_list(2) == [0.0025]


def test_paste_trailing_tabs_and_ragged_rows(workflow):
    tools, _, origin = workflow
    result = tools["import_data_from_text"]("A\tB\t\n1\t2\t3\n4\t\t", separator="\t")
    assert result["ok"]
    sheet = origin.find_sheet("w", result["data"]["sheet_name"])
    assert sheet.to_list(0) == [1, 4]
    assert sheet.to_list(1) == [2, ""]
    assert sheet.to_list(2) == [3, ""]


def test_paste_explicit_text_and_unsafe_integer(workflow):
    tools, _, origin = workflow
    result = tools["import_data_from_text"](
        "ID,Count,Large,Tag\n123,123,9007199254740993,nan\n124,0.01,00100,inf",
        text_columns=[0],
    )
    assert result["ok"], result
    sheet = origin.find_sheet("w", result["data"]["sheet_name"])
    assert sheet.to_list(0) == ["123", "124"]
    assert sheet.to_list(1) == [123, 0.01]
    assert sheet.to_list(2) == ["9007199254740993", "00100"]
    assert sheet.to_list(3) == ["nan", "inf"]


@pytest.mark.parametrize("data,opts", [
    ('A,B\n1,"unclosed', {}),
    ("A,B", {"has_header": True}),
    ("A,B\n1,2", {"separator": ""}),
    ("A,B\n1,2", {"text_columns": [-1]}),
    ("A,B\n1,2", {"text_columns": [2]}),
])
def test_paste_rejects_invalid_data_before_mutation(workflow, data, opts):
    tools, _, origin = workflow
    result = tools["import_data_from_text"](data, **opts)
    assert not result["ok"]
    assert result["error"]["type"] == "invalid_input"
    assert origin.books == []


def test_paste_legacy_multi_character_separator(workflow):
    tools, _, origin = workflow
    result = tools["import_data_from_text"]("X||Y\n1||2", separator="||")
    assert result["ok"]
    sheet = origin.find_sheet("w", result["data"]["sheet_name"])
    assert sheet.to_list(0) == [1] and sheet.to_list(1) == [2]


def test_export_disambiguates_duplicate_and_fallback_headers(workflow, tmp_path):
    tools, manager, origin = workflow
    sheet = origin.new_sheet()
    manager.active_worksheet = sheet.name
    for idx, (lname, unit, value) in enumerate([
        ("Signal", "V", 0.125),
        ("Signal", "mV", 125),
        ("", "", 3),
        ("C", "", 4),
        ("Signal [V] (A)", "", 5),
    ]):
        sheet.from_list(idx, [value], lname=lname)
        sheet.set_label(idx, unit, "U")
    out = tmp_path / "signal.csv"
    result = tools["export_worksheet_to_csv"](str(out))
    assert result["ok"], result
    with out.open(newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        headers = reader.fieldnames
        row = next(reader)
    assert len(set(headers)) == 5
    assert len(row) == 5
    assert list(row.values()) == ["0.125", "125", "3", "4", "5"]
    assert "V" in headers[0] and "mV" in headers[1]
    meta = result["data"]["column_metadata"]
    assert [x["header"] for x in meta] == headers
    assert [x["units"] for x in meta] == ["V", "mV", "", "", ""]
    assert result["warnings"]


def test_export_units_opt_in(workflow, tmp_path):
    tools, manager, origin = workflow
    sheet = origin.new_sheet()
    manager.active_worksheet = sheet.name
    sheet.from_list(0, [10], lname="Time")
    sheet.set_label(0, "s", "U")
    path = tmp_path / "time.csv"
    result = tools["export_worksheet_to_csv"](str(path), include_units=True)
    assert result["ok"]
    assert path.read_text().splitlines() == ["Time [s]", "10"]


def test_csv_write_failure_keeps_old_file_and_no_temp(workflow, tmp_path):
    tools, manager, origin = workflow
    out = tmp_path / "research.csv"
    out.write_text("original\n", encoding="utf-8")

    class BadValue:
        def __str__(self):
            raise RuntimeError("controlled conversion failure")

    sheet = origin.new_sheet()
    sheet.from_list(0, [1, BadValue()], lname="X")
    manager.active_worksheet = sheet.name
    result = tools["export_worksheet_to_csv"](str(out))
    assert not result["ok"]
    assert out.read_text() == "original\n"
    assert list(tmp_path.iterdir()) == [out]


@pytest.fixture
def fit_workflow(workflow):
    tools, manager, origin = workflow
    sheet = origin.new_sheet()
    for idx, values in enumerate(([1, 1, 10], [0, 1, 2], [1, 3, 9])):
        sheet.from_list(idx, values)
    manager.active_worksheet = sheet.name
    return tools, manager, origin


@pytest.mark.parametrize("status,ok,converged", [
    (100, True, True), (101, True, True), (102, False, None),
    (-200, False, False), (-202, False, None), (-1000, False, False),
    (None, True, None), (999, True, None),
])
def test_nonlinear_fit_reports_native_status(fit_workflow, monkeypatch, status, ok, converged):
    original = FakeNLFit.result
    def result(self):
        values = original(self)
        if status is not None:
            values["fitstatus"] = status
        return values
    monkeypatch.setattr(FakeNLFit, "result", result)
    tools, _, _ = fit_workflow
    response = tools["nonlinear_fit"]("Gauss", 1, 2, generate_report=True)
    assert response["ok"] is ok, response
    assert response["data"]["fit_status"]["code"] == status
    assert response["data"]["fit_status"]["converged"] is converged
    assert response["data"]["report"]["report_range"]
    if status != 100:
        assert response["warnings"]


@pytest.mark.parametrize("kwargs,target", [
    ({"function_name": 'Gauss" ; type 1'}, "function_name"),
    ({"initial_params": {"xc; type 1": 1}}, "initial_params"),
    ({"initial_params": {"xc": "1; type 1"}}, "initial_params"),
    ({"initial_params": {"xc": math.nan}}, "initial_params"),
    ({"fixed_params": {"xc": "1"}}, "fixed_params"),
    ({"fixed_params": {"xc": float("inf")}}, "fixed_params"),
    ({"x_col": -1}, "x_col"),
    ({"yerr_col": 3}, "yerr_col"),
])
def test_nonlinear_validates_before_origin(fit_workflow, kwargs, target):
    tools, _, origin = fit_workflow
    response = tools["nonlinear_fit"](**{"function_name": "Gauss", "x_col": 1, "y_col": 2, **kwargs})
    assert response["ok"] is False
    assert response["error"]["type"] == "invalid_input"
    assert response["error"]["target"] == target
    assert origin.nl_fits == []


def test_linear_passes_error_column_zero_as_nonempty_short_name(fit_workflow, monkeypatch):
    tools, _, origin = fit_workflow
    original = FakeLinearFit.set_data
    passed = []
    def set_data(self, sheet, x, y, err=None):
        # Actual originpro 1.1.15 silently ignores integer zero.
        passed.append(err)
        original(self, sheet, x, y, err if err else None)
    monkeypatch.setattr(FakeLinearFit, "set_data", set_data)
    response = tools["linear_fit"](1, 2, yerr_col=0)
    assert response["ok"], response
    assert passed == ["A"]
    assert origin.linear_fits[0]._yerr_col == "A"


@pytest.mark.parametrize("options,target", [
    ({"x_col": -1}, "x_col"), ({"y_col": 3}, "y_col"),
    ({"yerr_col": -1}, "yerr_col"), ({"fix_slope": float("inf")}, "fix_slope"),
])
def test_linear_rejects_invalid_fit_inputs(fit_workflow, options, target):
    tools, _, origin = fit_workflow
    response = tools["linear_fit"](**{"x_col": 1, "y_col": 2, **options})
    assert response["ok"] is False
    assert response["error"]["target"] == target
    assert origin.linear_fits == []


def test_nonfinite_fit_output_is_not_success(fit_workflow, monkeypatch):
    original = FakeNLFit.result
    def result(self):
        values = original(self)
        values.update(fitstatus=100, xc=float("nan"), cod=float("inf"))
        return values
    monkeypatch.setattr(FakeNLFit, "result", result)
    response = fit_workflow[0]["nonlinear_fit"]("Gauss", 1, 2)
    assert not response["ok"]
    assert response["data"]["result"]["xc"] is None
    assert response["data"]["result"]["cod"] is None
    assert response["data"]["parameters"]["xc"]["value"] is None


def test_linear_nonfinite_slope_is_not_success(fit_workflow, monkeypatch):
    original = FakeLinearFit.result
    def result(self):
        values = original(self)
        values["Parameters"]["Slope"]["Value"] = float("inf")
        return values
    monkeypatch.setattr(FakeLinearFit, "result", result)
    response = fit_workflow[0]["linear_fit"](1, 2)
    assert not response["ok"]
