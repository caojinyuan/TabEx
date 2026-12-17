"""Read-only Streamable HTTP MCP server for the active TabEx directory."""

from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import hmac
import json
import os
import threading
from urllib.parse import urlsplit

from PyQt5.QtCore import QObject, pyqtSignal, pyqtSlot

from .constants import APP_VERSION


_MAX_REQUEST_BYTES = 1024 * 1024
_MAX_LIST_LIMIT = 100
_MAX_LIST_ENTRIES = 10000
_MAX_SEARCH_RESULTS = 100
_MAX_SEARCH_ENTRIES = 10000
_MAX_READ_BYTES = 50000
_MAX_CONTENT_FILE_BYTES = 1024 * 1024
_MAX_CONTENT_TOTAL_BYTES = 32 * 1024 * 1024
_SUPPORTED_PROTOCOL_VERSIONS = {
    "2024-11-05",
    "2025-03-26",
    "2025-06-18",
}


class McpToolError(ValueError):
    pass


class McpUiBridge(QObject):
    """Read the active pane on the Qt thread for requests arriving over HTTP."""

    _context_requested = pyqtSignal(object)

    def __init__(self, window):
        super().__init__(window)
        self._window = window
        self._context_requested.connect(self._provide_context)

    def get_context(self):
        request = {"ready": threading.Event()}
        self._context_requested.emit(request)
        if not request["ready"].wait(5):
            raise TimeoutError("Timed out while reading the active TabEx directory")
        if "error" in request:
            raise RuntimeError(request["error"])
        return request["context"]

    @pyqtSlot(object)
    def _provide_context(self, request):
        try:
            pane = self._window.get_active_pane()
            path = str(getattr(pane, "current_path", "") or "")
            if not path or path.startswith(("shell:", "::")) or not os.path.isdir(path):
                raise McpToolError("The active TabEx tab is not a filesystem directory")
            request["context"] = {"active_directory": os.path.realpath(path)}
        except Exception as error:
            request["error"] = str(error) or type(error).__name__
        finally:
            request["ready"].set()


class McpToolService:
    def __init__(self, context_provider):
        self._context_provider = context_provider

    @staticmethod
    def list_tools():
        return [
            {
                "name": "get_context",
                "description": "Get the active TabEx directory. All file tools are restricted to this directory.",
                "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False},
            },
            {
                "name": "list_folder",
                "description": "List entries in the active directory or one of its subdirectories.",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "path": {"type": "string", "description": "Relative path; defaults to the active directory."},
                        "offset": {"type": "integer", "minimum": 0, "default": 0},
                        "limit": {"type": "integer", "minimum": 1, "maximum": _MAX_LIST_LIMIT, "default": 50},
                    },
                    "additionalProperties": False,
                },
            },
            {
                "name": "search",
                "description": "Search file and folder names under the active directory.",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "query": {"type": "string", "minLength": 1, "maxLength": 256},
                        "path": {"type": "string", "description": "Optional relative search root."},
                        "limit": {"type": "integer", "minimum": 1, "maximum": _MAX_SEARCH_RESULTS, "default": 50},
                    },
                    "required": ["query"],
                    "additionalProperties": False,
                },
            },
            {
                "name": "get_properties",
                "description": "Get basic metadata for a file or directory under the active directory.",
                "inputSchema": {
                    "type": "object",
                    "properties": {"path": {"type": "string"}},
                    "required": ["path"],
                    "additionalProperties": False,
                },
            },
            {
                "name": "search_content",
                "description": "Search UTF-8 or GBK text within the active directory, returning matching lines.",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "query": {"type": "string", "minLength": 1, "maxLength": 256},
                        "path": {"type": "string", "description": "Optional relative search root."},
                        "limit": {"type": "integer", "minimum": 1, "maximum": _MAX_SEARCH_RESULTS, "default": 50},
                    },
                    "required": ["query"],
                    "additionalProperties": False,
                },
            },
            {
                "name": "read_file",
                "description": "Read up to 50,000 bytes of a text file under the active directory.",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "path": {"type": "string"},
                        "max_bytes": {
                            "type": "integer", "minimum": 1, "maximum": _MAX_READ_BYTES, "default": 20000,
                        },
                    },
                    "required": ["path"],
                    "additionalProperties": False,
                },
            },
        ]

    def call_tool(self, name, arguments):
        if not isinstance(arguments, dict):
            raise McpToolError("Tool arguments must be an object")
        if name == "get_context":
            return self._json_result(self._context_provider())

        context = self._context_provider()
        root = context.get("active_directory", "")
        if not root or not os.path.isdir(root):
            raise McpToolError("The active TabEx directory is unavailable")

        if name == "list_folder":
            return self._list_folder(root, arguments)
        if name == "search":
            return self._search(root, arguments)
        if name == "search_content":
            return self._search_content(root, arguments)
        if name == "get_properties":
            return self._get_properties(root, arguments)
        if name == "read_file":
            return self._read_file(root, arguments)
        raise McpToolError(f"Unknown tool: {name}")

    @staticmethod
    def _json_result(value):
        return json.dumps(value, ensure_ascii=False)

    @staticmethod
    def _resolve_path(root, raw_path, require_directory=False):
        if raw_path is None:
            raw_path = "."
        if not isinstance(raw_path, str) or not raw_path.strip():
            raise McpToolError("Path must be a non-empty string")
        root_real = os.path.normcase(os.path.realpath(root))
        candidate = os.path.realpath(os.path.join(root, raw_path))
        candidate_normalized = os.path.normcase(candidate)
        try:
            inside = os.path.commonpath((root_real, candidate_normalized)) == root_real
        except ValueError:
            inside = False
        if not inside:
            raise McpToolError("Path is outside the active TabEx directory")
        if not os.path.exists(candidate):
            raise McpToolError("Path does not exist")
        if require_directory and not os.path.isdir(candidate):
            raise McpToolError("Path is not a directory")
        return candidate

    @classmethod
    def _list_folder(cls, root, arguments):
        path = cls._resolve_path(root, arguments.get("path"), require_directory=True)
        offset = arguments.get("offset", 0)
        limit = arguments.get("limit", 50)
        if isinstance(offset, bool) or not isinstance(offset, int) or offset < 0:
            raise McpToolError("offset must be a non-negative integer")
        if isinstance(limit, bool) or not isinstance(limit, int) or not 1 <= limit <= _MAX_LIST_LIMIT:
            raise McpToolError(f"limit must be between 1 and {_MAX_LIST_LIMIT}")

        entries, errors = [], []
        truncated = False
        with os.scandir(path) as iterator:
            for entry in iterator:
                try:
                    resolved = os.path.realpath(entry.path)
                    if not cls._is_within(root, resolved):
                        continue
                    stat = entry.stat(follow_symlinks=False)
                    entries.append({
                        "name": entry.name,
                        "path": os.path.relpath(entry.path, root),
                        "is_directory": entry.is_dir(follow_symlinks=False),
                        "size": stat.st_size,
                        "modified": datetime.fromtimestamp(stat.st_mtime).astimezone().isoformat(),
                    })
                except OSError as error:
                    errors.append({"name": entry.name, "error": str(error)})
                    continue
                if len(entries) >= _MAX_LIST_ENTRIES:
                    truncated = True
                    break
        entries.sort(key=lambda item: item["name"].casefold())
        page = entries[offset:offset + limit]
        return cls._json_result({
            "path": os.path.relpath(path, root),
            "entries": page,
            "offset": offset,
            "limit": limit,
            "total": len(entries),
            "has_more": offset + len(page) < len(entries),
            "truncated": truncated,
            "errors": errors,
        })

    @classmethod
    def _search(cls, root, arguments):
        query = arguments.get("query")
        if not isinstance(query, str) or not query.strip() or len(query) > 256:
            raise McpToolError("query must contain 1 to 256 characters")
        limit = arguments.get("limit", 50)
        if isinstance(limit, bool) or not isinstance(limit, int) or not 1 <= limit <= _MAX_SEARCH_RESULTS:
            raise McpToolError(f"limit must be between 1 and {_MAX_SEARCH_RESULTS}")
        search_root = cls._resolve_path(root, arguments.get("path"), require_directory=True)
        results, errors, visited, truncated = [], [], 0, False

        def record_walk_error(error):
            errors.append(str(error))

        for current, dirs, files in os.walk(search_root, followlinks=False, onerror=record_walk_error):
            dirs[:] = [
                name for name in dirs
                if cls._is_within(root, os.path.realpath(os.path.join(current, name)))
            ]
            for name in sorted(dirs + files, key=str.casefold):
                visited += 1
                candidate = os.path.join(current, name)
                if cls._is_within(root, os.path.realpath(candidate)) and query.casefold() in name.casefold():
                    results.append(os.path.relpath(candidate, root))
                    if len(results) >= limit:
                        truncated = True
                        break
                if visited >= _MAX_SEARCH_ENTRIES:
                    truncated = True
                    break
            if truncated:
                break
        return cls._json_result({
            "query": query,
            "results": results,
            "visited": visited,
            "truncated": truncated,
            "errors": errors,
        })

    @classmethod
    def _get_properties(cls, root, arguments):
        if "path" not in arguments:
            raise McpToolError("path is required")
        path = cls._resolve_path(root, arguments["path"])
        stat = os.stat(path)
        return cls._json_result({
            "path": os.path.relpath(path, root),
            "name": os.path.basename(path),
            "is_directory": os.path.isdir(path),
            "size": stat.st_size,
            "modified": datetime.fromtimestamp(stat.st_mtime).astimezone().isoformat(),
        })

    @classmethod
    def _search_content(cls, root, arguments):
        query = arguments.get("query")
        if not isinstance(query, str) or not query.strip() or len(query) > 256 or "\n" in query or "\r" in query:
            raise McpToolError("query must contain 1 to 256 characters on one line")
        limit = arguments.get("limit", 50)
        if isinstance(limit, bool) or not isinstance(limit, int) or not 1 <= limit <= _MAX_SEARCH_RESULTS:
            raise McpToolError(f"limit must be between 1 and {_MAX_SEARCH_RESULTS}")
        search_root = cls._resolve_path(root, arguments.get("path"), require_directory=True)
        results, errors = [], []
        visited = scanned_bytes = skipped_files = 0
        truncated = False

        def record_walk_error(error):
            errors.append(str(error))

        for current, dirs, files in os.walk(search_root, followlinks=False, onerror=record_walk_error):
            visited += len(dirs)
            if visited > _MAX_SEARCH_ENTRIES:
                truncated = True
                break
            dirs[:] = sorted(
                (name for name in dirs if not os.path.islink(os.path.join(current, name))
                 and cls._is_within(root, os.path.realpath(os.path.join(current, name)))),
                key=str.casefold,
            )
            for name in sorted(files, key=str.casefold):
                visited += 1
                if visited > _MAX_SEARCH_ENTRIES:
                    truncated = True
                    break
                candidate = os.path.join(current, name)
                if os.path.islink(candidate) or not cls._is_within(root, os.path.realpath(candidate)):
                    skipped_files += 1
                    continue
                try:
                    if not os.path.isfile(candidate):
                        skipped_files += 1
                        continue
                    remaining = _MAX_CONTENT_TOTAL_BYTES - scanned_bytes
                    if remaining <= 0:
                        truncated = True
                        break
                    with open(candidate, "rb") as source:
                        size = os.fstat(source.fileno()).st_size
                        if size > _MAX_CONTENT_FILE_BYTES:
                            skipped_files += 1
                            continue
                        if size > remaining:
                            truncated = True
                            break
                        data = source.read(min(_MAX_CONTENT_FILE_BYTES, remaining))
                    scanned_bytes += len(data)
                    if b"\x00" in data:
                        skipped_files += 1
                        continue
                    try:
                        text = data.decode("utf-8-sig")
                    except UnicodeDecodeError:
                        try:
                            text = data.decode("gbk")
                        except UnicodeDecodeError:
                            skipped_files += 1
                            continue
                    for line_number, line in enumerate(text.splitlines(), 1):
                        if query.casefold() in line.casefold():
                            results.append({
                                "path": os.path.relpath(candidate, root),
                                "line": line_number,
                                "text": line[:1000],
                                "line_truncated": len(line) > 1000,
                            })
                            if len(results) >= limit:
                                truncated = True
                                break
                except OSError as error:
                    errors.append({"path": os.path.relpath(candidate, root), "error": str(error)})
                if truncated:
                    break
            if truncated:
                break
        return cls._json_result({
            "query": query, "results": results, "visited": min(visited, _MAX_SEARCH_ENTRIES),
            "scanned_bytes": scanned_bytes, "skipped_files": skipped_files,
            "truncated": truncated, "errors": errors,
        })

    @classmethod
    def _read_file(cls, root, arguments):
        if "path" not in arguments:
            raise McpToolError("path is required")
        path = cls._resolve_path(root, arguments["path"])
        if not os.path.isfile(path):
            raise McpToolError("Path is not a regular file")
        max_bytes = arguments.get("max_bytes", 20000)
        if isinstance(max_bytes, bool) or not isinstance(max_bytes, int) or not 1 <= max_bytes <= _MAX_READ_BYTES:
            raise McpToolError(f"max_bytes must be between 1 and {_MAX_READ_BYTES}")
        with open(path, "rb") as source:
            data = source.read(max_bytes + 1)
        truncated = len(data) > max_bytes
        data = data[:max_bytes]
        if b"\x00" in data:
            raise McpToolError("Binary files cannot be read with read_file")
        try:
            content = data.decode("utf-8-sig")
        except UnicodeDecodeError as utf8_error:
            if truncated and utf8_error.end == len(data) and utf8_error.reason == "unexpected end of data":
                content = data.decode("utf-8-sig", errors="replace")
            else:
                try:
                    content = data.decode("gbk")
                except UnicodeDecodeError as error:
                    raise McpToolError("File is not valid UTF-8 or GBK text") from error
        return cls._json_result({
            "path": os.path.relpath(path, root),
            "content": content,
            "bytes_read": len(data),
            "truncated": truncated,
        })

    @staticmethod
    def _is_within(root, path):
        root_real = os.path.normcase(os.path.realpath(root))
        path_real = os.path.normcase(os.path.realpath(path))
        try:
            return os.path.commonpath((root_real, path_real)) == root_real
        except ValueError:
            return False


class _McpHttpServer(ThreadingHTTPServer):
    daemon_threads = True
    request_queue_size = 16
    allow_reuse_address = True


class McpHttpService:
    def __init__(self, host, port, token, tool_service):
        if not isinstance(token, str) or len(token) < 24 or not token.isascii():
            raise ValueError("MCP bearer token must contain at least 24 ASCII characters")
        self.host = host
        self.port = int(port)
        self.token = token
        self.tool_service = tool_service
        self._server = None
        self._thread = None

    @property
    def address(self):
        if self._server is None:
            return None
        return self._server.server_address

    def start(self):
        if self._server is not None:
            return self.address

        service = self

        class Handler(BaseHTTPRequestHandler):
            protocol_version = "HTTP/1.1"

            def log_message(self, _format, *_args):
                return

            def _send(self, status, payload=None, protocol_version=None):
                body = b"" if payload is None else json.dumps(
                    payload, ensure_ascii=False, separators=(",", ":")
                ).encode("utf-8")
                self.send_response(status)
                if payload is not None:
                    self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.send_header("Cache-Control", "no-store")
                if protocol_version in _SUPPORTED_PROTOCOL_VERSIONS:
                    self.send_header("MCP-Protocol-Version", protocol_version)
                self.end_headers()
                if body:
                    self.wfile.write(body)

            def _authorized(self):
                value = self.headers.get("Authorization", "")
                scheme, separator, supplied = value.partition(" ")
                return bool(
                    separator and scheme.casefold() == "bearer"
                    and hmac.compare_digest(supplied, service.token)
                )

            def do_GET(self):
                if not self._authorized():
                    self._send(401, {"error": "Bearer token required"})
                    return
                if urlsplit(self.path).path != "/mcp":
                    self._send(404, {"error": "Not found"})
                    return
                self.send_response(405)
                self.send_header("Allow", "POST")
                self.send_header("Content-Length", "0")
                self.end_headers()

            def do_POST(self):
                if not self._authorized():
                    self._send(401, {"error": "Bearer token required"})
                    return
                if urlsplit(self.path).path != "/mcp":
                    self._send(404, {"error": "Not found"})
                    return
                if self.headers.get_content_type() != "application/json":
                    self._send(415, {"error": "Content-Type must be application/json"})
                    return
                try:
                    length = int(self.headers.get("Content-Length", "0"))
                except ValueError:
                    self._send(400, {"error": "Invalid Content-Length"})
                    return
                if length <= 0 or length > _MAX_REQUEST_BYTES:
                    self._send(413 if length > _MAX_REQUEST_BYTES else 400, {"error": "Invalid request size"})
                    return
                try:
                    message = json.loads(self.rfile.read(length).decode("utf-8"))
                except (UnicodeDecodeError, json.JSONDecodeError):
                    self._send(400, {"error": "Invalid JSON"})
                    return

                if not isinstance(message, dict) or message.get("jsonrpc") != "2.0":
                    self._send(400, {"error": "Invalid JSON-RPC request"})
                    return
                method = message.get("method")
                request_id = message.get("id")
                if request_id is None:
                    if method in ("notifications/initialized", "notifications/cancelled"):
                        self._send(202)
                    else:
                        self._send(202)
                    return

                try:
                    params = message.get("params") or {}
                    if not isinstance(params, dict):
                        raise ValueError("JSON-RPC params must be an object")
                    result = self._handle_method(method, params)
                    version = (
                        result["protocolVersion"] if method == "initialize"
                        else self.headers.get("MCP-Protocol-Version", "2025-03-26")
                    )
                    if version not in _SUPPORTED_PROTOCOL_VERSIONS:
                        raise ValueError("Unsupported MCP protocol version")
                    self._send(
                        200, {"jsonrpc": "2.0", "id": request_id, "result": result},
                        protocol_version=version,
                    )
                except ValueError as error:
                    self._send(200, {
                        "jsonrpc": "2.0", "id": request_id,
                        "error": {"code": -32602, "message": str(error)},
                    })
                except Exception as error:
                    self._send(200, {
                        "jsonrpc": "2.0", "id": request_id,
                        "error": {"code": -32603, "message": str(error) or type(error).__name__},
                    })

            @staticmethod
            def _handle_method(method, params):
                if method == "initialize":
                    requested = params.get("protocolVersion")
                    version = requested if requested in _SUPPORTED_PROTOCOL_VERSIONS else "2025-03-26"
                    return {
                        "protocolVersion": version,
                        "capabilities": {"tools": {"listChanged": False}},
                        "serverInfo": {"name": "TabEx", "version": APP_VERSION},
                    }
                if method == "ping":
                    return {}
                if method == "tools/list":
                    return {"tools": service.tool_service.list_tools()}
                if method == "tools/call":
                    name = params.get("name")
                    arguments = params.get("arguments", {})
                    try:
                        text = service.tool_service.call_tool(name, arguments)
                        return {"content": [{"type": "text", "text": text}], "isError": False}
                    except (McpToolError, OSError) as error:
                        return {
                            "content": [{"type": "text", "text": str(error)}],
                            "isError": True,
                        }
                raise ValueError(f"Unsupported method: {method}")

        self._server = _McpHttpServer((self.host, self.port), Handler)
        self._thread = threading.Thread(target=self._server.serve_forever, name="TabEx-MCP", daemon=True)
        self._thread.start()
        return self.address

    def stop(self):
        server = self._server
        thread = self._thread
        self._server = None
        self._thread = None
        if server is not None:
            server.shutdown()
            server.server_close()
        if thread is not None and thread.is_alive():
            thread.join(timeout=3)


def main(argv=None):
    import argparse
    import ipaddress
    import sys

    parser = argparse.ArgumentParser(description="Run the read-only TabEx MCP server without a window")
    parser.add_argument("--root", required=True, help="directory accessible to MCP clients")
    parser.add_argument("--host", default="127.0.0.1", help="loopback IPv4 address (default: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=8765, help="TCP port (default: 8765)")
    args = parser.parse_args(argv)
    root = os.path.realpath(args.root)
    if not os.path.isdir(root):
        parser.error("--root must be an existing directory")
    try:
        host = ipaddress.ip_address(args.host)
    except ValueError:
        parser.error("--host must be a loopback IPv4 address")
    if not isinstance(host, ipaddress.IPv4Address) or not host.is_loopback:
        parser.error("--host must be a loopback IPv4 address")
    if not 1 <= args.port <= 65535:
        parser.error("--port must be between 1 and 65535")
    try:
        service = McpHttpService(
            args.host, args.port, os.environ.get("TABEX_MCP_TOKEN", ""),
            McpToolService(lambda: {"active_directory": root}),
        )
        service.start()
    except (OSError, ValueError) as error:
        print(f"MCP server start failed: {error}", file=sys.stderr, flush=True)
        return 1
    print(f"TabEx MCP listening at http://{args.host}:{args.port}/mcp", flush=True)
    try:
        threading.Event().wait()
    except KeyboardInterrupt:
        pass
    finally:
        service.stop()
    return 0
