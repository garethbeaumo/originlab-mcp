"""数据分析类 tools。

让 AI 能利用 Origin 内置的拟合引擎进行数据分析。

包含:
    linear_fit: 线性拟合
    nonlinear_fit: 非线性拟合
    list_fit_functions: 列出可用拟合函数
"""

from __future__ import annotations

import math
import re
from typing import Any

from originlab_mcp.exceptions import (
    FitConvergenceError,
    ToolError,
)
from originlab_mcp.utils.annotations import MUTATING, READ_ONLY
from originlab_mcp.utils.constants import COMMON_FIT_FUNCTIONS
from originlab_mcp.utils.helpers import (
    find_worksheet as _find_worksheet,
)
from originlab_mcp.utils.helpers import (
    get_column_label,
    resolve_worksheet_name,
    tool_error_handler,
)
from originlab_mcp.utils.validators import (
    error_response,
    success_response,
)

# OriginPro 1.1.15 embeds the function name and parameter key/value pairs
# directly in LabTalk commands. Treat them as identifiers and finite numbers,
# not arbitrary expressions. Advanced scripts belong to execute_labtalk.
_IDENTIFIER = re.compile(r"[A-Za-z_][A-Za-z0-9_]*")


def _is_finite_number(value: Any) -> bool:
    if type(value) not in (int, float):
        return False
    try:
        return math.isfinite(value)
    except OverflowError:
        return False


def _check_fit_value(value: Any, target: str) -> None:
    if not _is_finite_number(value):
        raise ToolError(
            "拟合参数必须为有限数值。",
            error_type="invalid_input", target=target,
            hint="请使用普通有限数值，不要传入字符串、表达式、NaN 或 Infinity。",
        )


def _check_fit_params(params: dict | None, target: str, *, allow_bool: bool = False) -> None:
    if params is None:
        return
    for name, value in params.items():
        if not isinstance(name, str) or not _IDENTIFIER.fullmatch(name):
            raise ToolError(
                "拟合参数名必须为合法标识符。",
                error_type="invalid_input", target=target,
                hint="例如 xc、y0、A1；脚本表达式请使用专用高级工具。",
            )
        if not (allow_bool and isinstance(value, bool)):
            _check_fit_value(value, target)


def _check_fit_columns(wks: Any, x: int, y: int, yerr: int | None) -> None:
    cols = wks.cols
    for name, index in (("x_col", x), ("y_col", y), ("yerr_col", yerr)):
        if index is None and name == "yerr_col":
            continue
        if type(index) is not int or not 0 <= index < cols:
            raise ToolError(
                f"{name} 超出工作表列范围（0 至 {cols - 1}）。",
                error_type="invalid_input", target=name, value=index,
                hint="请调用 get_worksheet_info 确认从 0 开始的列索引。",
            )


def _fit_status(raw: Any) -> tuple[dict[str, Any], bool, list[str]]:
    """Interpret the documented Origin NLFit fitstatus codes, not parameter presence."""
    code = int(raw) if _is_finite_number(raw) and int(raw) == raw else None
    converged = None
    ok = True
    state = "unverified"
    warnings = []
    if code in (100, 101):
        converged = True
        state = "converged"
        if code == 101:
            warnings.append("Origin fitstatus=101：已收敛，但仍需核查残差及模型是否适合。")
    elif code in (102, -202):
        ok = False
        state = "unreliable"
        warnings.append(f"Origin fitstatus={code}：可能收敛但结果可靠性不足，勿直接用于定量结论。")
    elif code is not None and (code in range(-207, -199) or code == -1000):
        converged = False
        ok = False
        state = "not_converged"
        warnings.append(f"Origin fitstatus={code}：拟合未收敛或未完成。")
    else:
        warnings.append("Origin 未返回可识别的 fitstatus；已取得结果，但未确认收敛。")
    return {"code": code, "converged": converged, "state": state}, ok, warnings


def _sanitize_fit_tree(value: Any) -> Any:
    """Keep the tree structure but encode missing/nonfinite float values as JSON null."""
    if isinstance(value, float) and not math.isfinite(value):
        return None
    if isinstance(value, dict):
        return {k: _sanitize_fit_tree(v) for k, v in value.items()}
    if isinstance(value, list):
        return [_sanitize_fit_tree(v) for v in value]
    return value


def register_analysis_tools(mcp: Any, manager: Any) -> None:
    """注册数据分析类 tools 到 MCP Server。

    Args:
        mcp: FastMCP 实例。
        manager: OriginManager 实例（依赖注入）。
    """

    # =================================================================
    # linear_fit
    # =================================================================

    @mcp.tool(annotations=MUTATING)
    @tool_error_handler("线性拟合", "请检查列索引和数据是否有效。")
    def linear_fit(
        x_col: int,
        y_col: int,
        sheet_name: str | None = None,
        yerr_col: int | None = None,
        fix_slope: float | None = None,
        fix_intercept: float | None = None,
        confidence_band: bool = False,
    ) -> dict:
        """Perform linear fit on worksheet data (y = Intercept + Slope * x).

        When to use: For linear regression analysis to obtain slope and intercept.
        When not to use: For clearly non-linear data, use nonlinear_fit.
        Do not use this tool just to plot raw data — use create_plot first
        when you only need a visualization.

        Default behavior:
        - sheet_name omitted: uses current active worksheet
        - Returns slope, intercept with errors, and R² statistics

        Examples:
        - linear_fit(x_col=0, y_col=1)
        - linear_fit(x_col=0, y_col=1, yerr_col=2, confidence_band=True)
        - linear_fit(x_col=0, y_col=1, fix_intercept=0)
        """
        if fix_slope is not None:
            _check_fit_value(fix_slope, "fix_slope")
        if fix_intercept is not None:
            _check_fit_value(fix_intercept, "fix_intercept")
        target_name = resolve_worksheet_name(sheet_name, manager)

        def _fit(op: Any) -> dict[str, Any]:
            wks = _find_worksheet(op, target_name)
            _check_fit_columns(wks, x_col, y_col, yerr_col)

            # OriginPro 1.1.15's LinearFit.set_data uses "if err", dropping
            # integer zero. A nonempty short column name selects that same column.
            error_column: int | str | None = yerr_col
            if yerr_col == 0:
                error_column = get_column_label(wks, 0, "G")
                if not error_column:
                    raise ToolError(
                        "无法读取第 0 列的短名，不能确认误差列。",
                        error_type="invalid_input", target="yerr_col",
                        hint="检查工作表列名称后重试。",
                    )

            lr = op.LinearFit()

            # 设置数据
            if error_column is not None:
                lr.set_data(wks, x_col, y_col, error_column)
            else:
                lr.set_data(wks, x_col, y_col)

            # 可选：固定斜率或截距
            if fix_slope is not None:
                lr.fix_slope(fix_slope)
            if fix_intercept is not None:
                lr.fix_intercept(fix_intercept)

            # 执行拟合
            if confidence_band:
                band = 3  # 同时生成置信带和预测带
                r, c = lr.report(band)
                if not r or not c:
                    raise RuntimeError("Origin 未返回拟合报告或曲线范围")
                result = lr.result()
                report_info = {
                    "report_range": str(r) if r else None,
                    "curves_range": str(c) if c else None,
                }
            else:
                result = lr.result()
                report_info = {}

            # 提取拟合参数
            fit_result: dict[str, Any] = {
                "sheet_name": target_name,
                "x_col": x_col,
                "y_col": y_col,
                "method": "linear",
            }

            if not isinstance(result, dict) or not result.get("Parameters"):
                raise RuntimeError("Origin 未返回有效的线性拟合参数")
            if result:
                # 提取 Parameters
                params = result.get("Parameters", {})
                fit_result["parameters"] = {}
                for pname, pinfo in params.items():
                    if isinstance(pinfo, dict):
                        fit_result["parameters"][pname] = {
                            "value": pinfo.get("Value"),
                            "error": pinfo.get("Error"),
                        }

                for name in ("Slope", "Intercept"):
                    if not _is_finite_number(fit_result["parameters"].get(name, {}).get("value")):
                        raise RuntimeError(f"Origin 未返回有效的 {name}")

                # 提取统计量
                stats = result.get("Statistics", {})
                if stats:
                    fit_result["statistics"] = stats

            if report_info:
                fit_result["report"] = report_info

            if fix_slope is not None:
                fit_result["fixed_slope"] = fix_slope
            if fix_intercept is not None:
                fit_result["fixed_intercept"] = fix_intercept

            if yerr_col is not None:
                fit_result["yerr_col"] = yerr_col
            return {key: _sanitize_fit_tree(value) for key, value in fit_result.items()}

        result = manager.execute(_fit)

        # 构建消息
        params = result.get("parameters", {})
        slope_info = params.get("Slope", {})
        intercept_info = params.get("Intercept", {})
        msg_parts = ["线性拟合完成。"]
        if slope_info.get("value") is not None:
            msg_parts.append(
                f"Slope = {slope_info['value']:.6g}"
                + (f" ± {slope_info['error']:.6g}" if _is_finite_number(slope_info.get("error")) else "")
            )
        if intercept_info.get("value") is not None:
            msg_parts.append(
                f"Intercept = {intercept_info['value']:.6g}"
                + (f" ± {intercept_info['error']:.6g}" if _is_finite_number(intercept_info.get("error")) else "")
            )

        return success_response(
            message=" ".join(msg_parts),
            data=result,
            resource=manager.get_resource_context(),
            next_suggestions=[
                "create_plot",
                "export_graph",
                "nonlinear_fit",
            ],
        )

    # =================================================================
    # nonlinear_fit
    # =================================================================

    @mcp.tool(annotations=MUTATING)
    @tool_error_handler("非线性拟合", "请检查函数名、列索引和数据是否有效。调用 list_fit_functions 查看可用函数。")
    def nonlinear_fit(
        function_name: str,
        x_col: int,
        y_col: int,
        sheet_name: str | None = None,
        yerr_col: int | None = None,
        initial_params: dict | None = None,
        fixed_params: dict | None = None,
        generate_report: bool = False,
    ) -> dict:
        """Perform nonlinear curve fitting on worksheet data.

        When to use: To fit data with specific functions (e.g. Gauss, Lorentz, ExpDec1).
        When not to use: For simple linear relationships, use linear_fit.

        Default behavior:
        - sheet_name omitted: uses current active worksheet
        - function_name must be an Origin built-in fit function name

        Parameter notes:
        - function_name: Origin built-in function name (e.g. "Gauss", "Lorentz", "ExpDec1", "Boltzmann")
        - initial_params: optional initial parameter values dict (e.g. {"xc": 0.5, "w": 1.0})
        - fixed_params: optional fixed parameter dict (e.g. {"y0": 0}). Value of false unfixes the parameter

        Examples:
        - nonlinear_fit(function_name="Gauss", x_col=0, y_col=1)
        - nonlinear_fit(function_name="ExpDec1", x_col=0, y_col=1, initial_params={"t1": 5.0})
        - nonlinear_fit(function_name="Gauss", x_col=0, y_col=1, fixed_params={"y0": 0})
        """
        if not _IDENTIFIER.fullmatch(function_name):
            raise ToolError(
                "拟合函数名必须为合法标识符。",
                error_type="invalid_input", target="function_name",
                hint="请使用 Origin 拟合函数名，例如 Gauss 或 ExpDec1。",
            )
        _check_fit_params(initial_params, "initial_params")
        _check_fit_params(fixed_params, "fixed_params", allow_bool=True)
        target_name = resolve_worksheet_name(sheet_name, manager)

        def _fit(op: Any) -> tuple[dict[str, Any], bool, list[str]]:
            wks = _find_worksheet(op, target_name)
            _check_fit_columns(wks, x_col, y_col, yerr_col)

            try:
                model = op.NLFit(function_name)
            except Exception as e:
                raise ToolError(
                    f"无法创建拟合模型 '{function_name}': {e}",
                    error_type="not_found",
                    target="function_name",
                    value=function_name,
                    hint="请调用 list_fit_functions 查看常用函数名，或确认 Origin 中已安装该拟合函数。",
                ) from e

            # 设置数据
            if yerr_col is not None:
                model.set_data(wks, x_col, y_col, yerr=yerr_col)
            else:
                model.set_data(wks, x_col, y_col)

            # 设置初始参数
            if initial_params:
                for pname, pval in initial_params.items():
                    model.set_param(pname, pval)

            # 固定参数
            if fixed_params:
                for pname, pval in fixed_params.items():
                    model.fix_param(pname, pval)

            # 执行拟合
            try:
                model.fit()
            except Exception as e:
                raise FitConvergenceError(function_name, str(e)) from e

            # 获取结果
            fit_result: dict[str, Any] = {
                "sheet_name": target_name,
                "x_col": x_col,
                "y_col": y_col,
                "function_name": function_name,
            }

            if generate_report:
                r, c = model.report()
                if not r or not c:
                    raise RuntimeError("Origin 未返回拟合报告或曲线范围")
                fit_result["report"] = {
                    "report_range": str(r),
                    "curves_range": str(c),
                }

            # originpro 1.1.15 returns the flat nltree. report must precede
            # result when both are requested. Keep the full tree for custom
            # functions and statistics rather than inventing a nested schema.
            result = model.result()
            if not isinstance(result, dict) or not result:
                raise RuntimeError("Origin 未返回非线性拟合结果")
            fit_result["result"] = _sanitize_fit_tree(result)
            raw_status = next((value for key, value in result.items()
                               if key.lower() == "fitstatus"), None)
            status, ok, warnings = _fit_status(raw_status)
            fit_result["fit_status"] = status
            if yerr_col is not None:
                fit_result["yerr_col"] = yerr_col
            known = COMMON_FIT_FUNCTIONS.get(function_name)
            names = set(known.params if known else ())
            names.update(initial_params or {})
            names.update(fixed_params or {})
            names.update(key[2:] for key in result if key.startswith("f_"))
            fit_result["parameters"] = {
                name: {
                    "value": _sanitize_fit_tree(result[name]),
                    "error": _sanitize_fit_tree(result.get(f"e_{name}")),
                }
                for name in sorted(names)
                if name in result and isinstance(result[name], (int, float))
            }
            if any(p["value"] is None for p in fit_result["parameters"].values()):
                ok = False
                warnings.append("Origin 返回非有限拟合参数；请勿用于定量结论。")

            return fit_result, ok, warnings

        result, ok, warnings = manager.execute(_fit)
        if not ok:
            response = error_response(
                message="非线性拟合结果未达到可靠收敛条件。",
                error_type="internal_error", target="fit", value=function_name,
                hint="请核查 fit_status 和原始 result，调整初始值、参数或拟合函数后重试。",
                suggested_alternatives=["nonlinear_fit", "list_fit_functions"],
            )
            # A report may already exist; retain its reference and raw diagnostic
            # values so clients can investigate without blindly repeating the fit.
            response["data"] = result
            response["warnings"] = warnings
            response["resource"] = manager.get_resource_context()
            return response

        # 构建消息
        params = result.get("parameters", {})
        param_strs = []
        for pname, pinfo in params.items():
            val = pinfo.get("value")
            err = pinfo.get("error")
            if val is not None:
                s = f"{pname} = {val:.6g}"
                if _is_finite_number(err):
                    s += f" ± {err:.6g}"
                param_strs.append(s)

        msg = (
            f"非线性拟合已收敛（函数: {function_name}）。"
            if result["fit_status"]["converged"]
            else f"非线性拟合返回结果，未确认收敛（函数: {function_name}）。"
        )
        if param_strs:
            msg += " " + ", ".join(param_strs[:4])
            if len(param_strs) > 4:
                msg += f"...（共 {len(param_strs)} 个参数）"

        return success_response(
            message=msg,
            data=result,
            resource=manager.get_resource_context(),
            warnings=warnings,
            next_suggestions=[
                "create_plot",
                "export_graph",
                "linear_fit",
            ],
        )

    # =================================================================
    # list_fit_functions
    # =================================================================

    @mcp.tool(annotations=READ_ONLY)
    def list_fit_functions() -> dict:
        """List commonly used fit functions with parameter descriptions.

        When to use: When unsure which fit function to use; browse available functions and parameter info.
        When not to use: If the fit function name is already known.

        Examples:
        - list_fit_functions()
        """
        functions = []
        for fname, finfo in COMMON_FIT_FUNCTIONS.items():
            functions.append({
                "name": fname,
                "parameters": list(finfo.params),
                "description": finfo.description,
            })

        return success_response(
            message=f"共有 {len(functions)} 个常用拟合函数可用。Origin 还支持更多内置函数。",
            data={"functions": functions},
            resource=manager.get_resource_context(),
            next_suggestions=["linear_fit", "nonlinear_fit"],
        )
