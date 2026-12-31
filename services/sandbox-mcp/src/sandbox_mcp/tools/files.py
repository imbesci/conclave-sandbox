from __future__ import annotations

from conclave_mcp_kit import CoreClient, refused, text_result
from mcp.types import CallToolResult

from sandbox_mcp.backends import Backend, SandboxPathError, safe_user_path
from sandbox_mcp.sessions.errors import SessionBusy
from sandbox_mcp.store.store import SandboxStore
from sandbox_mcp.tools.results import out


def add_files_tools(
    server, core: CoreClient | None, backend: Backend | None, store: SandboxStore | None, guard, sessions
) -> None:
    @server.tool(
        name="write_file",
        description="Write a text file, such as a script, CSV or markdown, in the sandbox's work folder.",
    )
    async def write_file(path: str, content: str) -> CallToolResult:
        try:
            call = await guard.check("write_file")
            async with sessions.use(call, "write_file") as held:
                dest = safe_user_path(path)
                await sessions.taint(call, held)
                await backend.put_file(held.handle, dest, content.encode())
                save_report = await sessions.save_workspace(held, interim=False, own_paths={dest})
                labels = await sessions.sync_reads(call, held)
                await store.event(
                    held.sandbox_id,
                    held.session_id,
                    call.claims.task_id,
                    "write_file",
                    {"path": dest, "bytes": len(content), "save_state": save_report.state},
                    root_task_id=call.claims.root_task,
                )
                return await out(
                    core, call, held, labels, {"path": dest, "bytes": len(content.encode())}, save=save_report
                )
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(
        name="read_file",
        description="Read a text file from the sandbox's work folder (up to 200 KB). For uploaded room files or library documents use their own tools.",
    )
    async def read_file(path: str) -> CallToolResult:
        try:
            call = await guard.check("read_file")
            async with sessions.use(call, "read_file") as held:
                data = await backend.get_file(held.handle, safe_user_path(path), max_bytes=200_000)
                labels = await sessions.sync_reads(call, held)
                try:
                    text = data.decode()
                except UnicodeDecodeError:
                    return text_result("binary file; export it instead", is_error=True)
                return await out(core, call, held, labels, {"path": path, "content": text})
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
        except FileNotFoundError as exc:
            return text_result(str(exc), is_error=True)

    @server.tool(
        name="list_files",
        description="List the files in the sandbox's work folder (three levels deep), to see what is loaded or was made.",
    )
    async def list_files(path: str = ".") -> CallToolResult:
        try:
            call = await guard.check("list_files")
            async with sessions.use(call, "list_files") as held:
                files = await backend.list_files(held.handle, safe_user_path(path))
                labels = await sessions.sync_reads(call, held)
                return await out(core, call, held, labels, {"files": files})
        except (PermissionError, SandboxPathError) as exc:
            return refused(exc)
        except SessionBusy as exc:
            return text_result(str(exc), is_error=True)
        except FileNotFoundError as exc:
            return text_result(str(exc), is_error=True)
