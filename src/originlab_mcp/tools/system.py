"""System tools

Manage Origin connection status, environment info,
read-only session inspection, and COM control lifecycle.
"""

from __future__ import annotations

from originlab_mcp.exceptions import ToolError
from originlab_mcp.session import build_session_snapshot
from originlab_mcp.utils.annotations import DESTRUCTIVE, MUTATING, READ_ONLY
from originlab_mcp.utils.autosave import collect_autosave_warnings
from originlab_mcp.utils.constants import DEFAULT_MAX_PREVIEW_ROWS
from originlab_mcp.utils.doctor import build_doctor_report
from originlab_mcp.utils.helpers import tool_error_handler
from originlab_mcp.utils.validators import (
    error_response,
    error_response_from_exception,
    success_response,
)


def register_system_tools(mcp, manager) -> None:
    """Register system tools to the MCP Server.

    Args:
        mcp: FastMCP instance.
        manager: OriginManager instance (dependency injection).
    """

    @mcp.tool(annotations=READ_ONLY)
    def get_origin_info() -> dict:
        """Return Origin connection status and environment info.

        When to use: To check if Origin is connected, view installation path,
        or get current project overview.
        When not to use: If Origin connection is known to be working and no
        environment info is needed.

        Default behavior:
        - Automatically connects if not yet connected

        Examples:
        - get_origin_info() -> Returns connection status, install path,
          current worksheet and graph count
        """
        try:
            manager.connect()
            info = manager.get_info()

            return success_response(
                message="Origin 已连接，环境信息获取成功。",
                data=info,
                resource=manager.get_resource_context(),
                next_suggestions=[
                    "read_origin_session",
                    "list_worksheets",
                    "import_csv",
                    "new_project",
                    "open_project",
                ],
            )
        except RuntimeError as e:
            return error_response(
                message=str(e),
                error_type="environment_error",
                target="origin_connection",
                hint=(
                    "请确认以下条件：\n"
                    "1. OriginLab 2021+ 已安装\n"
                    "2. 有效的 OriginLab 许可证\n"
                    "3. originpro 包已安装（pip install originpro）\n"
                    "4. 当前运行在 Windows 操作系统上"
                ),
            )
        except Exception as e:
            return error_response(
                message=f"获取 Origin 信息时发生未知错误: {e}",
                error_type="internal_error",
                target="origin_connection",
                hint="请检查 Origin 是否在运行，或尝试重启 MCP Server。",
            )

    @mcp.tool(annotations=READ_ONLY)
    @tool_error_handler("Origin 环境诊断", "请检查平台、originpro 安装与环境变量配置。")
    def originlab_doctor(ping_origin: bool = False) -> dict:
        """Diagnose OriginLab MCP environment, policies, and optional live Origin ping.

        When to use: First step when tools fail to connect, timeouts appear, or
        autosave / allowed-roots policy seems wrong. Inspired by origin-mcp doctor.
        When not to use: For normal data/plot work once the environment is healthy.

        Default behavior:
        - ping_origin defaults to false (no COM connect attempt)
        - reports platform, Python, originpro importability, autosave /
          dispatch timeout / allowed-roots policy, and connection state

        Examples:
        - originlab_doctor()
        - originlab_doctor(ping_origin=True)
        """
        report = build_doctor_report(manager, ping_origin=ping_origin)
        overall = report["overall"]
        if overall == "ok":
            message = "OriginLab MCP 环境诊断通过。"
        elif overall == "degraded":
            message = "OriginLab MCP 环境可用但有警告，请查看 checks。"
        else:
            message = "OriginLab MCP 环境诊断发现问题，请查看 checks。"

        return success_response(
            message=message,
            data=report,
            resource=manager.get_resource_context(),
            next_suggestions=[
                "get_origin_info",
                "read_origin_session",
                "release_origin",
            ],
        )

    @mcp.tool(annotations=READ_ONLY)
    @tool_error_handler("阅读 Origin 会话", "请确认 Origin 已连接。可调用 get_origin_info 检查状态。")
    def read_origin_session(
        include_preview: bool = False,
        max_preview_rows: int = DEFAULT_MAX_PREVIEW_ROWS,
    ) -> dict:
        """Read a snapshot of the current Origin project without changing it.

        When to use: To inspect what workbooks, worksheets, graphs, matrices,
        and notes currently exist, including active objects and project path.
        When not to use: To mutate Origin state, import data, or create plots.

        Default behavior:
        - include_preview defaults to false
        - when include_preview is true, also returns a truncated preview of
          the active worksheet

        Examples:
        - read_origin_session()
        - read_origin_session(include_preview=True, max_preview_rows=10)
        """
        if max_preview_rows < 0:
            return error_response(
                message="max_preview_rows 不能小于 0",
                error_type="invalid_input",
                target="max_preview_rows",
                value=max_preview_rows,
                hint="请传入 0 或正整数。",
            )

        def _read(op):
            context = manager.peek_active_context()
            return build_session_snapshot(
                op,
                active_worksheet=context.get("active_worksheet"),
                active_graph=context.get("active_graph"),
                include_preview=include_preview,
                max_preview_rows=max_preview_rows,
            )

        snapshot = manager.execute(_read)
        counts = snapshot.get("counts") or {}
        worksheet_count = counts.get("worksheets", 0)
        graph_count = counts.get("graphs", 0)

        return success_response(
            message=(
                f"已阅读当前 Origin 会话："
                f"{worksheet_count} 个工作表，{graph_count} 个图表。"
            ),
            data=snapshot,
            resource=manager.get_resource_context(),
            next_suggestions=[
                "get_worksheet_info",
                "get_graph_info",
                "list_worksheets",
                "list_graphs",
            ],
        )

    @mcp.tool(annotations=MUTATING)
    def release_origin() -> dict:
        """Release Origin COM control so the user can freely operate or close Origin.

        When to use: After completing a batch of operations, call this to let
        the user interact with Origin manually. Origin stays running and the
        user can freely operate or even close it. Next tool call will
        automatically reconnect.

        When not to use: If there are more operations to follow, no need to
        call this. The connection auto-releases after 5 minutes of idle time.

        ⚠️ Difference from close_origin:
        - release_origin: Only releases COM control; Origin keeps running
        - close_origin: Releases control AND closes Origin application

        Examples:
        - release_origin() -> Releases control; user can freely operate Origin
        """
        released = manager.release()

        if released:
            return success_response(
                message=(
                    "已释放 Origin COM 控制权。\n"
                    "Origin 保持运行，你现在可以自由操作或关闭 Origin。\n"
                    "下次调用任何 tool 时会自动重新连接。"
                ),
                data={
                    "released": True,
                    "origin_still_running": True,
                },
                resource=manager.get_resource_context(),
                next_suggestions=["reconnect_origin", "get_origin_info"],
            )
        else:
            return success_response(
                message="Origin 当前未处于受控状态，无需释放。",
                data={"released": False},
                resource=manager.get_resource_context(),
            )

    @mcp.tool(annotations=MUTATING)
    def reconnect_origin() -> dict:
        """Reconnect to Origin COM after releasing control.

        When to use: After calling release_origin, use this to resume
        Origin operations. Note: most tools auto-reconnect, so explicit
        call is usually not needed.

        When not to use: If already connected.

        Examples:
        - reconnect_origin() -> Re-establishes COM connection
        """
        try:
            manager.connect()
            return success_response(
                message="已重新连接到 Origin。",
                data=manager.get_info(),
                resource=manager.get_resource_context(),
                next_suggestions=["read_origin_session", "list_worksheets", "list_graphs"],
            )
        except RuntimeError as e:
            return error_response(
                message=str(e),
                error_type="environment_error",
                target="origin_connection",
                hint=(
                    "Origin 可能已被关闭。如果需要重新启动 Origin，"
                    "请手动打开 OriginLab，然后再调用此工具。"
                ),
            )
        except Exception as e:
            return error_response(
                message=f"重新连接时发生错误: {e}",
                error_type="internal_error",
                target="origin_connection",
                hint="请检查 Origin 是否在运行。",
            )

    @mcp.tool(annotations=DESTRUCTIVE)
    def close_origin() -> dict:
        """Disconnect COM and close the Origin application.

        When to use: To shut down Origin completely. Disconnects COM first,
        then exits Origin.
        When not to use: To only release COM control without closing Origin,
        use release_origin instead.

        ⚠️ WARNING: This will close Origin and lose unsaved data.
        Call save_project first.

        Examples:
        - close_origin()
        """
        if not manager.is_connected:
            return success_response(
                message="Origin 未连接，无需关闭。",
                data={"was_connected": False},
                resource=manager.get_resource_context(),
                next_suggestions=["get_origin_info", "reconnect_origin"],
            )

        try:
            autosave = manager.close_and_exit(preflight=True)
            if autosave is None:
                return error_response(
                    message="Origin 连接状态已改变，未确认关闭。",
                    error_type="internal_error", target="origin_connection",
                    hint="请先核查当前 Origin 窗口，再确认需要关闭哪个项目。",
                )
            return success_response(
                message="Origin 已正确关闭，COM 连接已释放。",
                data={"was_connected": True, "closed": True, "autosave": autosave},
                resource=manager.get_resource_context(),
                warnings=collect_autosave_warnings(autosave),
                next_suggestions=["get_origin_info"],
            )
        except ToolError as e:
            return error_response_from_exception(e)
        except Exception as e:
            return error_response(
                message=f"关闭 Origin 时出错: {e}",
                error_type="internal_error",
                target="origin_connection",
                hint="请先核查 Origin 窗口是否弹出对话框及项目保存状态，不要强制终止。",
                suggested_alternatives=["save_project", "release_origin"],
            )
