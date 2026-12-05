"""Small standard-library MCP stdio transport for local integrations."""
from __future__ import annotations

import json
import os
import queue
import subprocess
import threading
from typing import Any, Callable


class MCPError(RuntimeError):
    def __init__(self, message: str, code: int | None = None):
        super().__init__(message)
        self.code = code


class MCPStdioClient:
    """One local MCP server process using the official newline-delimited stdio transport."""

    def __init__(self, command: list[str], *, timeout: float = 30):
        if not command or not all(isinstance(part, str) and part for part in command):
            raise ValueError("Для MCP-сервера нужна непустая команда")
        self.timeout = timeout
        self.command = list(command)
        self.protocol_version = "2025-11-25"
        self.modern = False
        self.client_info = {"name": "LocalFileManager", "version": "1.0"}
        self.client_capabilities = {}
        self._start_process()
        try:
            self._connect()
        except Exception:
            self.close()
            raise

    def _start_process(self):
        launch_options = {"creationflags": getattr(subprocess, "CREATE_NO_WINDOW", 0)} if os.name == "nt" else {}
        self.process = subprocess.Popen(
            self.command, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL, bufsize=0, **launch_options,
        )
        self._write_lock = threading.Lock()
        self._pending: dict[int, queue.Queue] = {}
        self._pending_lock = threading.Lock()
        self._next_id = 0
        self._reader = threading.Thread(target=self._read_messages, daemon=True)
        self._reader.start()

    def _connect(self):
        try:
            result = self._request("server/discover", {"_meta": {
                "io.modelcontextprotocol/protocolVersion": "2026-07-28",
                "io.modelcontextprotocol/clientInfo": self.client_info,
                "io.modelcontextprotocol/clientCapabilities": self.client_capabilities,
            }}, modern=False)
            if "2026-07-28" not in result.get("supportedVersions", []):
                raise MCPError("MCP-сервер не поддерживает современную версию протокола")
            self.modern = True
            self.protocol_version = "2026-07-28"
            return
        except MCPError as exc:
            if exc.code != -32601:
                raise
        # Older servers use the initialize handshake. Restart after the discovery probe
        # because some implementations close the stdio process on an unknown method.
        self.close()
        self._start_process()
        result = self._request("initialize", {
            "protocolVersion": "2025-11-25",
            "capabilities": self.client_capabilities,
            "clientInfo": self.client_info,
        }, modern=False)
        self.protocol_version = result.get("protocolVersion", "2025-11-25")
        self.notify("notifications/initialized", {})

    def _read_messages(self):
        try:
            while self.process.stdout:
                line = self.process.stdout.readline()
                if not line:
                    break
                try:
                    message = json.loads(line.decode("utf-8"))
                except (UnicodeError, json.JSONDecodeError):
                    continue
                request_id = message.get("id")
                if request_id is not None:
                    with self._pending_lock:
                        waiter = self._pending.get(request_id)
                    if waiter is not None:
                        waiter.put(message)
        finally:
            with self._pending_lock:
                waiters = list(self._pending.values())
            for waiter in waiters:
                waiter.put({"error": {"message": "MCP-сервер завершил работу"}})

    def _send(self, message: dict[str, Any]):
        if self.process.poll() is not None or not self.process.stdin:
            raise MCPError("MCP-сервер не запущен")
        data = (json.dumps(message, ensure_ascii=False, separators=(",", ":")) + "\n").encode("utf-8")
        with self._write_lock:
            self.process.stdin.write(data)
            self.process.stdin.flush()

    def _request(self, method: str, params: dict | None = None, *, modern=True):
        self._next_id += 1
        request_id = self._next_id
        waiter: queue.Queue = queue.Queue(maxsize=1)
        with self._pending_lock:
            self._pending[request_id] = waiter
        try:
            request_params = dict(params or {})
            if modern and self.modern:
                request_params.setdefault("_meta", {
                    "io.modelcontextprotocol/protocolVersion": self.protocol_version,
                    "io.modelcontextprotocol/clientInfo": self.client_info,
                    "io.modelcontextprotocol/clientCapabilities": self.client_capabilities,
                })
            self._send({"jsonrpc": "2.0", "id": request_id, "method": method, "params": request_params})
            try:
                response = waiter.get(timeout=self.timeout)
            except queue.Empty as exc:
                raise MCPError(f"Тайм-аут MCP-вызова: {method}") from exc
            if response.get("error"):
                error = response["error"]
                raise MCPError(str(error.get("message", "Ошибка MCP")), error.get("code"))
            result = response.get("result", {})
            if self.modern and isinstance(result, dict):
                result_type = result.get("resultType")
                if result_type is None:
                    raise MCPError("Современный MCP-сервер вернул ответ без обязательного resultType")
                if result_type != "complete":
                    raise MCPError(f"Тип ответа MCP не поддерживается: {result_type}")
            return result
        finally:
            with self._pending_lock:
                self._pending.pop(request_id, None)

    def request(self, method: str, params: dict | None = None):
        return self._request(method, params)

    def notify(self, method: str, params: dict | None = None):
        self._send({"jsonrpc": "2.0", "method": method, "params": params or {}})

    def list_tools(self):
        return self.request("tools/list").get("tools", [])

    def call_tool(self, name: str, arguments: dict):
        result = self.request("tools/call", {"name": name, "arguments": arguments})
        if result.get("isError"):
            text = "\n".join(item.get("text", "") for item in result.get("content", []) if item.get("type") == "text")
            raise MCPError(text or "MCP-инструмент сообщил об ошибке")
        return result

    def close(self):
        process = getattr(self, "process", None)
        if process is None:
            return
        if process.poll() is None:
            try:
                process.terminate()
                process.wait(timeout=2)
            except (OSError, subprocess.TimeoutExpired):
                try:
                    process.kill()
                    process.wait(timeout=2)
                except (OSError, subprocess.TimeoutExpired):
                    pass
        reader = getattr(self, "_reader", None)
        if reader and reader is not threading.current_thread():
            reader.join(timeout=1)
        for stream in (process.stdin, process.stdout, process.stderr):
            if stream:
                try: stream.close()
                except OSError: pass


def serve_stdio(dispatch: Callable[[str, dict], Any], tools: list[dict], *, name="LocalFileManager", version="1.0"):
    """Serve the MCP stdio transport. Protocol output is exclusively JSON-RPC on stdout."""
    import sys

    initialized = False
    modern_version = "2026-07-28"
    server_info = {"name": name, "version": version}
    def write_message(message):
        payload = (json.dumps(message, ensure_ascii=False, separators=(",", ":")) + "\n").encode("utf-8")
        sys.stdout.buffer.write(payload)
        sys.stdout.buffer.flush()
    for raw in sys.stdin.buffer:
        request = None
        try:
            request = json.loads(raw.decode("utf-8"))
            if not isinstance(request, dict) or request.get("jsonrpc") != "2.0":
                continue
            method, request_id = request.get("method"), request.get("id")
            params = request.get("params") or {}
            result = None
            error = None
            if method == "server/discover":
                result = {
                    "resultType": "complete",
                    "supportedVersions": [modern_version],
                    "capabilities": {"tools": {"listChanged": False}},
                    "_meta": {"io.modelcontextprotocol/serverInfo": server_info},
                    "ttlMs": 3_600_000,
                    "cacheScope": "public",
                }
            elif method == "initialize":
                initialized = True
                result = {
                    "protocolVersion": params.get("protocolVersion", "2025-11-25"),
                    "capabilities": {"tools": {"listChanged": False}},
                    "serverInfo": {"name": name, "version": version},
                }
            elif method == "notifications/initialized":
                continue
            elif method == "ping":
                result = {}
            elif not initialized and params.get("_meta", {}).get("io.modelcontextprotocol/protocolVersion") != modern_version:
                error = {"code": -32002, "message": "Сначала вызовите initialize"}
            elif method == "tools/list":
                if params.get("_meta", {}).get("io.modelcontextprotocol/protocolVersion") == modern_version:
                    result = {"tools": tools, "resultType": "complete", "ttlMs": 3_600_000, "cacheScope": "public", "_meta": {"io.modelcontextprotocol/serverInfo": server_info}}
                else:
                    result = {"tools": tools}
            elif method == "tools/call":
                result = dispatch(str(params.get("name", "")), params.get("arguments") or {})
                if params.get("_meta", {}).get("io.modelcontextprotocol/protocolVersion") == modern_version and isinstance(result, dict):
                    result.setdefault("_meta", {"io.modelcontextprotocol/serverInfo": server_info})
                    result["resultType"] = "complete"
            else:
                error = {"code": -32601, "message": "Метод MCP не поддерживается"}
            if request_id is not None:
                response = {"jsonrpc": "2.0", "id": request_id}
                if error is not None:
                    response["error"] = error
                else:
                    response["result"] = result
                write_message(response)
        except Exception as exc:
            if isinstance(request, dict) and request.get("id") is not None:
                write_message({"jsonrpc": "2.0", "id": request["id"], "error": {"code": -32603, "message": str(exc)}})

