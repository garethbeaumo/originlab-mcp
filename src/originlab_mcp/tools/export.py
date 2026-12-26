"""导出与项目管理类 tools。

让 AI 能完成结果交付和项目持久化。

包含:
    export_graph: 导出图表为图片
    export_all_graphs: 批量导出全部图表
    export_worksheet_to_csv: 导出工作表为 CSV
    save_project: 保存项目
    open_project: 打开项目
    new_project: 新建空白项目
"""

from __future__ import annotations

import csv
import os
import tempfile
from collections import Counter
from contextlib import suppress
from itertools import zip_longest
from typing import Any

from originlab_mcp.utils.annotations import (
    DESTRUCTIVE,
    DESTRUCTIVE_OPEN_WORLD,
    OPEN_WORLD,
)
from originlab_mcp.utils.autosave import collect_autosave_warnings
from originlab_mcp.utils.constants import (
    DEFAULT_EXPORT_FORMAT,
    DEFAULT_EXPORT_WIDTH,
    ExportFormat,
)
from originlab_mcp.utils.helpers import (
    find_graph,
    find_worksheet,
    get_column_label,
    resolve_graph_name,
    resolve_worksheet_name,
    tool_error_handler,
)
from originlab_mcp.utils.validators import (
    error_response,
    success_response,
    validate_export_format,
    validate_file_path,
    validate_output_path,
)


def _ensure_output_dir(path: str) -> str | None:
    """确保输出目录存在，失败时返回错误消息。"""
    if not path:
        return "输出路径不能为空"

    allow_err = validate_output_path(path)
    if allow_err:
        return allow_err

    try:
        os.makedirs(path, exist_ok=True)
    except OSError as exc:
        return f"无法创建输出目录: {exc}"

    return None


def _save_figure(graph: Any, path: str, fmt: str, width: int) -> str:
    """save_fig returns the actual full path, or an empty string on failure."""
    actual = graph.save_fig(path, type=fmt, width=width)
    if not isinstance(actual, str) or not actual.strip():
        raise RuntimeError("Origin save_fig 未返回已导出的文件路径；输出未确认")
    return actual


def _csv_columns(wks: Any, include_units: bool) -> tuple[list[dict[str, Any]], bool]:
    """Return unique headers plus the original column metadata in index order."""
    columns: list[dict[str, Any]] = []
    for index in range(wks.cols):
        long_name = get_column_label(wks, index, "L")
        short_name = get_column_label(wks, index, "G")
        units = get_column_label(wks, index, "U")
        base = long_name or short_name or f"Col{index + 1}"
        columns.append({
            "index": index, "long_name": long_name, "short_name": short_name,
            "units": units, "header": f"{base} [{units}]" if include_units and units else base,
        })

    counts = Counter(col["header"] for col in columns)
    # Reserve every original heading so a generated name cannot hide another
    # column whose real long/short name happens to match the generated suffix.
    used = set(counts)
    disambiguated = False
    for col in columns:
        base = col["header"]
        if counts[base] == 1:
            continue
        disambiguated = True
        if not include_units and col["units"]:
            base += f" [{col['units']}]"
        identifier = col["short_name"] or f"Col{col['index'] + 1}"
        candidate = f"{base} ({identifier})"
        suffix = 2
        while candidate in used:
            candidate = f"{base} ({identifier}) #{suffix}"
            suffix += 1
        used.add(candidate)
        col["header"] = candidate
    return columns, disambiguated


def _write_csv_atomically(path: str, headers: list[str], columns: list[list[Any]]) -> None:
    """Replace only after the complete CSV is written; preserve existing output on failure."""
    destination = os.path.realpath(path)
    error = validate_output_path(destination)
    if error:
        raise ValueError(error)
    temporary: str | None = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w", encoding="utf-8", newline="", delete=False,
            dir=os.path.dirname(destination), prefix=".originlab-", suffix=".csv.tmp",
        ) as stream:
            temporary = stream.name
            writer = csv.writer(stream)
            writer.writerow(headers)
            writer.writerows(zip_longest(*columns, fillvalue=""))
        os.replace(temporary, destination)
        temporary = None
    finally:
        if temporary is not None:
            with suppress(FileNotFoundError):
                os.unlink(temporary)


def register_export_tools(mcp: Any, manager: Any) -> None:
    """注册导出与项目管理类 tools 到 MCP Server。

    Args:
        mcp: FastMCP 实例。
        manager: OriginManager 实例（依赖注入）。
    """

    # =================================================================
    # export_graph
    # =================================================================

    @mcp.tool(annotations=OPEN_WORLD)
    @tool_error_handler("导出图表", "请检查输出路径和格式。")
    def export_graph(
        output_path: str,
        graph_name: str | None = None,
        output_format: str | None = None,
        width: int = DEFAULT_EXPORT_WIDTH,
    ) -> dict:
        r"""Export a graph as an image file.

        When to use: To export a graph as PNG/SVG/PDF file.
        When not to use: To only view the graph in Origin.

        Default behavior:
        - graph_name omitted: uses current active graph
        - output_format omitted: inferred from output_path extension (defaults to png)
        - width defaults to 800 pixels

        Examples:
        - export_graph(output_path="C:\output\chart.png")
        - export_graph(output_path="C:\output\chart.svg", output_format="svg", width=1200)
        """
        # 推断格式
        fmt = output_format
        if fmt is None:
            ext = os.path.splitext(output_path)[1].lstrip(".").lower()
            fmt = ext if ext in [e.value for e in ExportFormat] else DEFAULT_EXPORT_FORMAT.value

        err = validate_export_format(fmt)
        if err:
            return error_response(
                message=err,
                error_type="unsupported",
                target="output_format",
                value=fmt,
                hint=f"支持的格式: {[e.value for e in ExportFormat]}",
            )

        allow_err = validate_output_path(output_path)
        if allow_err:
            return error_response(
                message=allow_err,
                error_type="invalid_input",
                target="output_path",
                value=output_path,
                hint="请将输出路径放在 ORIGINLAB_MCP_ALLOWED_ROOTS 允许的目录下。",
                suggested_alternatives=["get_origin_info", "save_project"],
            )

        # 确保输出目录存在
        output_dir = os.path.dirname(output_path)
        if output_dir and not os.path.isdir(output_dir):
            try:
                os.makedirs(output_dir, exist_ok=True)
            except OSError as e:
                return error_response(
                    message=f"无法创建输出目录: {e}",
                    error_type="invalid_input",
                    target="output_path",
                    value=output_path,
                    hint="请检查输出路径是否有效。",
                )

        target_graph = resolve_graph_name(graph_name, manager)

        def _export(op: Any) -> dict[str, Any]:
            gr = find_graph(op, target_graph)
            actual = _save_figure(gr, output_path, fmt, width)
            return {
                "graph_name": target_graph,
                "output_path": actual,
                "requested_path": os.path.abspath(output_path),
                "format": fmt,
                "width": width,
            }

        result = manager.execute(_export)

        return success_response(
            message=f"图表已导出到 '{result['output_path']}'。",
            data=result,
            resource=manager.get_resource_context(),
            next_suggestions=["save_project"],
        )

    # =================================================================
    # export_all_graphs
    # =================================================================

    @mcp.tool(annotations=OPEN_WORLD)
    @tool_error_handler("批量导出图表", "请检查输出目录和导出格式。")
    def export_all_graphs(
        output_dir: str,
        output_format: str | None = None,
        width: int = DEFAULT_EXPORT_WIDTH,
    ) -> dict:
        r"""Export all graphs in the current project to image files.

        When to use: To batch export every graph in the project.
        When not to use: To export only one graph, use export_graph.

        Default behavior:
        - output_format omitted: defaults to png
        - width defaults to 800 pixels

        Examples:
        - export_all_graphs(output_dir="C:\output\figures")
        - export_all_graphs(output_dir="C:\output\svg", output_format="svg", width=1200)
        """
        fmt = (output_format or DEFAULT_EXPORT_FORMAT.value).lower()
        err = validate_export_format(fmt)
        if err:
            return error_response(
                message=err,
                error_type="unsupported",
                target="output_format",
                value=fmt,
                hint=f"支持的格式: {[e.value for e in ExportFormat]}",
            )

        dir_err = _ensure_output_dir(output_dir)
        if dir_err:
            return error_response(
                message=dir_err,
                error_type="invalid_input",
                target="output_dir",
                value=output_dir,
                hint="请检查输出目录路径是否有效。",
            )

        def _export_all(op: Any) -> dict[str, Any]:
            exported: list[dict[str, str]] = []
            failed: list[dict[str, str]] = []
            enumeration_complete = True
            try:
                for index, gr in enumerate(op.pages("g"), start=1):
                    graph_name = getattr(gr, "name", f"Graph{index}")
                    file_path = os.path.abspath(
                        os.path.join(output_dir, f"{graph_name}.{fmt}")
                    )
                    try:
                        actual = _save_figure(gr, file_path, fmt, width)
                    except Exception as exc:
                        failed.append({
                            "graph_name": graph_name,
                            "requested_path": file_path,
                            "error": str(exc),
                            "output_state": "unconfirmed",
                        })
                        continue
                    exported.append(
                        {
                            "graph_name": graph_name,
                            "output_path": actual,
                            "requested_path": file_path,
                        }
                    )
            except Exception as exc:
                enumeration_complete = False
                failed.append({"stage": "enumerate_graphs", "error": str(exc), "output_state": "unconfirmed"})

            return {
                "output_dir": os.path.abspath(output_dir),
                "format": fmt,
                "width": width,
                "count": len(exported),
                "files": exported,
                "failed": failed,
                "failed_count": len(failed),
                "enumeration_complete": enumeration_complete,
            }

        result = manager.execute(_export_all)

        if result["failed"]:
            response = error_response(
                message=f"已确认导出 {result['count']} 个图表，{result['failed_count']} 个输出未确认。",
                error_type="internal_error",
                target="export_all_graphs",
                hint="检查 files 和 failed 及磁盘上的输出后再重试，避免重复导出。",
            )
            response["data"] = result
            response["resource"] = manager.get_resource_context()
            return response

        if result["count"] == 0:
            return success_response(
                message="当前项目中没有可导出的图表。",
                data=result,
                resource=manager.get_resource_context(),
                warnings=["未发现 Graph 页面，因此没有生成任何文件。"],
                next_suggestions=["list_graphs", "create_plot"],
            )

        return success_response(
            message=(
                f"已批量导出 {result['count']} 个图表到 "
                f"'{result['output_dir']}'。"
            ),
            data=result,
            resource=manager.get_resource_context(),
            next_suggestions=["save_project"],
        )

    # =================================================================
    # export_worksheet_to_csv
    # =================================================================

    @mcp.tool(annotations=OPEN_WORLD)
    @tool_error_handler("导出工作表", "请检查工作表和输出路径。")
    def export_worksheet_to_csv(
        output_path: str,
        sheet_name: str | None = None,
        include_units: bool = False,
    ) -> dict:
        r"""Export worksheet data as a CSV file.

        When to use: To save Origin worksheet data as a CSV file.
        When not to use: To only view data within Origin, use get_worksheet_data.

        Default behavior:
        - sheet_name omitted: uses current active worksheet

        Examples:
        - export_worksheet_to_csv(output_path="C:\output\data.csv")
        """
        target_name = resolve_worksheet_name(sheet_name, manager)

        allow_err = validate_output_path(output_path)
        if allow_err:
            return error_response(
                message=allow_err,
                error_type="invalid_input",
                target="output_path",
                value=output_path,
                hint="请将输出路径放在 ORIGINLAB_MCP_ALLOWED_ROOTS 允许的目录下。",
                suggested_alternatives=["get_origin_info", "get_worksheet_data"],
            )

        # 确保输出目录存在
        output_dir = os.path.dirname(output_path)
        if output_dir and not os.path.isdir(output_dir):
            os.makedirs(output_dir, exist_ok=True)

        def _export(op: Any) -> dict[str, Any]:
            wks = find_worksheet(op, target_name)

            columns, disambiguated = _csv_columns(wks, include_units)
            headers = [col["header"] for col in columns]
            data_lists = [wks.to_list(ci) for ci in range(len(columns))]
            max_rows = max((len(d) for d in data_lists), default=0)
            _write_csv_atomically(output_path, headers, data_lists)

            return {
                "sheet_name": target_name,
                "output_path": os.path.abspath(output_path),
                "rows": max_rows,
                "columns": len(headers),
                "column_metadata": columns,
                "headers_disambiguated": disambiguated,
            }

        result = manager.execute(_export)

        return success_response(
            message=f"工作表已导出到 '{result['output_path']}'（{result['rows']} 行 x {result['columns']} 列）。",
            data=result,
            resource=manager.get_resource_context(),
            warnings=(
                ["重复表头已消歧；原始长名、短名及单位见 column_metadata。"]
                if result["headers_disambiguated"] else []
            ),
            next_suggestions=["save_project"],
        )

    # =================================================================
    # save_project
    # =================================================================

    @mcp.tool(annotations=OPEN_WORLD)
    @tool_error_handler("保存项目", "请检查文件路径和写入权限。")
    def save_project(file_path: str | None = None) -> dict:
        """Save the current Origin project.

        When to use: To save current work to a .opju file.
        When not to use: For temporary data viewing without need for persistence.

        Default behavior:
        - file_path omitted: saves to current project path (if any)

        Examples:
        - save_project()
        - save_project(file_path="C:\\data\analysis.opju")
        """
        if file_path:
            allow_err = validate_output_path(file_path)
            if allow_err:
                return error_response(
                    message=allow_err,
                    error_type="invalid_input",
                    target="file_path",
                    value=file_path,
                    hint="请将项目保存到 ORIGINLAB_MCP_ALLOWED_ROOTS 允许的目录下。",
                    suggested_alternatives=["get_origin_info", "export_graph"],
                )

        def _save(op: Any) -> str:
            if file_path:
                save_dir = os.path.dirname(file_path)
                if save_dir and not os.path.isdir(save_dir):
                    os.makedirs(save_dir, exist_ok=True)
                saved = os.path.abspath(file_path)
                manager.save_project_checked(op, saved)
                manager.mark_project_opened(saved)
                return saved
            else:
                current = manager.resolve_project_path(op)
                if not current:
                    raise ValueError("当前项目没有已知保存路径，请指定 file_path。")
                manager.save_project_checked(op, current)
                manager.project_path = current
                return str(current)

        saved_path = manager.execute(_save)

        return success_response(
            message=f"项目已保存到 '{saved_path}'。",
            data={"saved_path": saved_path},
            resource=manager.get_resource_context(),
            next_suggestions=[
                "export_graph",
                "read_origin_session",
                "release_origin",
            ],
        )

    # =================================================================
    # open_project
    # =================================================================

    @mcp.tool(annotations=DESTRUCTIVE_OPEN_WORLD)
    @tool_error_handler("打开项目", "请检查文件是否为有效的 Origin 项目文件。")
    def open_project(file_path: str, readonly: bool = False) -> dict:
        """Open an Origin project file.

        When to use: To open an existing .opju project file.
        When not to use: When already working in a project and no project switch is needed.

        Default behavior:
        - readonly defaults to false

        Examples:
        - open_project(file_path="C:\\data\analysis.opju")
        - open_project(file_path="C:\\data\analysis.opju", readonly=True)
        """
        err = validate_file_path(file_path)
        if err:
            return error_response(
                message=err,
                error_type="invalid_input",
                target="file_path",
                value=file_path,
                hint=(
                    "请确认项目文件存在，且路径位于 ORIGINLAB_MCP_ALLOWED_ROOTS "
                    "允许范围内（未配置时不限制）。"
                ),
                suggested_alternatives=["get_origin_info", "new_project", "save_project"],
            )

        def _open(op: Any) -> tuple[str, dict[str, Any]]:
            autosave = manager.preflight_autosave("open_project", op=op)
            if not op.open(file=file_path, readonly=readonly):
                raise RuntimeError(f"Origin 未能打开项目: {file_path}")

            manager.active_worksheet = None
            manager.active_graph = None
            manager.mark_project_opened(os.path.abspath(file_path), readonly=readonly)

            # 尝试将第一个工作表设为活动
            try:
                for book in op.pages("w"):
                    for sheet in book:
                        manager.active_worksheet = f"[{book.name}]{sheet.name}"
                        break
                    break
            except Exception:
                pass

            return os.path.abspath(file_path), autosave

        opened_path, autosave = manager.execute(_open)

        return success_response(
            message=f"项目已打开: '{opened_path}'。",
            data={
                "file_path": opened_path,
                "readonly": readonly,
                "autosave": autosave,
            },
            resource=manager.get_resource_context(),
            warnings=collect_autosave_warnings(autosave),
            next_suggestions=["list_worksheets", "list_graphs"],
        )

    # =================================================================
    # new_project
    # =================================================================

    @mcp.tool(annotations=DESTRUCTIVE)
    @tool_error_handler("新建项目", "请检查 Origin 连接状态。")
    def new_project() -> dict:
        """Create a new blank Origin project.

        When to use: To start a completely new project from scratch. Note: this will clear all unsaved content in the current project.
        When not to use: When continuing work in the current project. Use save_project first.

        Examples:
        - new_project()
        """
        def _new(op: Any) -> dict[str, Any]:
            autosave: dict[str, Any] = manager.preflight_autosave("new_project", op=op)
            op.new()
            manager.active_worksheet = None
            manager.active_graph = None
            manager.mark_project_opened(None)
            return autosave

        autosave = manager.execute(_new)

        warnings = ["之前项目中未保存的内容已丢失。"]
        warnings.extend(collect_autosave_warnings(autosave))

        return success_response(
            message="已创建新的空白项目。",
            data={"status": "reset", "autosave": autosave},
            resource=manager.get_resource_context(),
            warnings=warnings,
            next_suggestions=[
                "import_csv",
                "import_excel",
                "import_data_from_text",
            ],
        )
