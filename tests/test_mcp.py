import json
import sys
import tempfile
import types
import unittest
from pathlib import Path
from unittest.mock import patch

import mcp_server
import app
import file_data
from mcp_support import MCPStdioClient


class MCPTransportTests(unittest.TestCase):
    def test_current_stdio_discovery_and_tool_call(self):
        code = (
            "from mcp_support import serve_stdio; "
            "serve_stdio(lambda name,args:{'content':[{'type':'text','text':name+':'+str(args.get('value',''))}]}, "
            "[{'name':'echo','description':'Echo по-русски — локальный тест','inputSchema':{'type':'object','properties':{'value':{'type':'string'}}}}])"
        )
        client = MCPStdioClient([sys.executable, "-u", "-c", code], timeout=5)
        try:
            self.assertTrue(client.modern)
            self.assertEqual(client.protocol_version, "2026-07-28")
            discovered = client.request("server/discover")
            self.assertEqual(discovered["resultType"], "complete")
            tools = client.list_tools()
            listed = client.request("tools/list")
            self.assertEqual(listed["resultType"], "complete")
            self.assertEqual(listed["cacheScope"], "public")
            self.assertEqual(tools[0]["name"], "echo")
            self.assertIn("по-русски", tools[0]["description"])
            result = client.call_tool("echo", {"value": "local"})
            self.assertEqual(result["resultType"], "complete")
            self.assertEqual(result["content"][0]["text"], "echo:local")
        finally:
            client.close()

    def test_modern_client_rejects_missing_result_type(self):
        script = r'''import json,sys
for line in sys.stdin:
 m=json.loads(line); method=m.get("method"); rid=m.get("id")
 if method=="server/discover": result={"resultType":"complete","supportedVersions":["2026-07-28"],"capabilities":{},"ttlMs":1000,"cacheScope":"public"}
 elif method=="tools/list": result={"tools":[],"ttlMs":1000,"cacheScope":"public"}
 else: continue
 print(json.dumps({"jsonrpc":"2.0","id":rid,"result":result}),flush=True)
'''
        client = MCPStdioClient([sys.executable, "-u", "-c", script], timeout=5)
        try:
            with self.assertRaisesRegex(Exception, "без обязательного resultType"):
                client.list_tools()
        finally:
            client.close()

    def test_legacy_server_handshake_fallback(self):
        script = r'''import json,sys
for line in sys.stdin:
 m=json.loads(line); method=m.get("method"); rid=m.get("id")
 if method=="server/discover":
  print(json.dumps({"jsonrpc":"2.0","id":rid,"error":{"code":-32601,"message":"Method not found"}}),flush=True); break
 if method=="initialize":
  print(json.dumps({"jsonrpc":"2.0","id":rid,"result":{"protocolVersion":"2025-11-25","capabilities":{"tools":{}},"serverInfo":{"name":"legacy","version":"1"}}}),flush=True)
 elif method=="tools/list":
  print(json.dumps({"jsonrpc":"2.0","id":rid,"result":{"tools":[]}}),flush=True)
 elif method=="notifications/initialized": pass
'''
        client = MCPStdioClient([sys.executable, "-u", "-c", script], timeout=5)
        try:
            self.assertFalse(client.modern)
            self.assertEqual(client.protocol_version, "2025-11-25")
            self.assertEqual(client.list_tools(), [])
        finally:
            client.close()


class MCPFileScopeTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name) / "allowed"
        self.root.mkdir()
        self.data_dir = Path(self.temp.name) / "appdata"
        self.data_dir.mkdir()
        self.file = self.root / "note.txt"
        self.file.write_text("original\n", encoding="utf-8")
        self.roots_patch = patch.object(mcp_server, "_roots", return_value=[self.root.resolve()])
        self.data_patch = patch.object(mcp_server, "app_data", return_value=self.data_dir)
        self.roots_patch.start(); self.data_patch.start()

    def tearDown(self):
        self.roots_patch.stop(); self.data_patch.stop(); self.temp.cleanup()

    def test_file_tools_reject_paths_outside_selected_roots(self):
        outside = Path(self.temp.name) / "outside.txt"
        outside.write_text("private", encoding="utf-8")
        with self.assertRaises(PermissionError):
            mcp_server._dispatch("read_text_file", {"path": str(outside)})

    def test_read_returns_hash_for_change_detection(self):
        result = mcp_server._dispatch("read_text_file", {"path": str(self.file)})
        text = result["content"][0]["text"]
        self.assertIn("SHA256:", text)
        self.assertIn("original", text)

    def test_search_files_returns_only_selected_roots(self):
        sibling = Path(self.temp.name) / "allowed-archive"
        sibling.mkdir()
        (self.root / "mototour-plan.txt").write_text("selected result", encoding="utf-8")
        (sibling / "mototour-private.txt").write_text("unselected result", encoding="utf-8")
        index = file_data.Index(self.data_dir / "files.sqlite3")
        try:
            index.scan([str(self.root), str(sibling)], lambda _message: None)
        finally:
            index.db.close()

        text = mcp_server._dispatch("search_files", {"query": "mototour", "limit": 20})["content"][0]["text"]
        self.assertIn(str((self.root / "mototour-plan.txt").resolve()), text)
        self.assertNotIn(str((sibling / "mototour-private.txt").resolve()), text)
        self.assertNotIn("unselected result", text)

    def test_project_command_is_scoped_shell_free_and_reports_exit(self):
        from subprocess import CompletedProcess
        args = {"cwd": str(self.root), "argv": ["python.exe", "-m", "unittest"], "timeout_seconds": 45}
        with patch.object(mcp_server.shutil, "which", return_value=sys.executable), \
             patch.object(mcp_server.subprocess, "run", return_value=CompletedProcess(args["argv"], 0, "passed", "")) as run:
            result = mcp_server._dispatch("run_project_command", args)
        call = run.call_args.kwargs
        self.assertEqual(call["cwd"], str(self.root.resolve()))
        self.assertFalse(call["shell"])
        self.assertEqual(call["timeout"], 45)
        self.assertIn("Код выхода: 0", result["content"][0]["text"])
        self.assertIn("passed", result["content"][0]["text"])

    def test_project_command_rejects_outside_cwd_and_shell(self):
        outside = Path(self.temp.name) / "outside"
        outside.mkdir()
        with self.assertRaises(PermissionError):
            mcp_server._dispatch("run_project_command", {"cwd": str(outside), "argv": ["python.exe"]})
        with patch.object(mcp_server.shutil, "which", return_value=r"C:\Windows\System32\cmd.exe"):
            with self.assertRaises(PermissionError):
                mcp_server._dispatch("run_project_command", {"cwd": str(self.root), "argv": ["cmd.exe", "/c", "dir"]})

    def test_project_command_reports_timeout_and_output_truncation(self):
        from subprocess import CompletedProcess, TimeoutExpired
        args = {"cwd": str(self.root), "argv": ["python.exe", "-m", "unittest"], "timeout_seconds": 5}
        with patch.object(mcp_server.shutil, "which", return_value=sys.executable), \
             patch.object(mcp_server.subprocess, "run", side_effect=TimeoutExpired(args["argv"], 5, output=b"partial", stderr=b"wait")):
            timed_out = mcp_server._dispatch("run_project_command", args)["content"][0]["text"]
        self.assertIn("Тайм-аут после 5 с", timed_out)
        self.assertIn("partial", timed_out)
        with patch.object(mcp_server.shutil, "which", return_value=sys.executable), \
             patch.object(mcp_server.subprocess, "run", return_value=CompletedProcess(args["argv"], 0, "x" * (mcp_server.MAX_COMMAND_OUTPUT_CHARS + 1), "")):
            capped = mcp_server._dispatch("run_project_command", args)["content"][0]["text"]
        self.assertIn("вывод показан частично", capped)

    def test_edit_refusal_and_stale_hash_preserve_source(self):
        import hashlib
        digest = hashlib.sha256(self.file.read_bytes()).hexdigest()
        with patch.object(mcp_server, "_review_diff", return_value=False):
            result = mcp_server._dispatch("apply_reviewed_text_edit", {"path": str(self.file), "expected_sha256": digest, "new_text": "changed\n"})
        self.assertIn("отклонил", result["content"][0]["text"])
        self.assertEqual(self.file.read_text(encoding="utf-8"), "original\n")
        with self.assertRaisesRegex(RuntimeError, "изменился"):
            mcp_server._dispatch("apply_reviewed_text_edit", {"path": str(self.file), "expected_sha256": "0" * 64, "new_text": "changed\n"})

    def test_accepted_edit_creates_backup(self):
        import hashlib
        digest = hashlib.sha256(self.file.read_bytes()).hexdigest()
        with patch.object(mcp_server, "_review_diff", return_value=True):
            result = mcp_server._dispatch("apply_reviewed_text_edit", {"path": str(self.file), "expected_sha256": digest, "new_text": "changed\n"})
        self.assertIn("Резервная копия", result["content"][0]["text"])
        self.assertEqual(self.file.read_text(encoding="utf-8"), "changed\n")
        backups = list(self.root.glob("note.txt.backup-*"))
        self.assertEqual(len(backups), 1)
        self.assertEqual(backups[0].read_text(encoding="utf-8"), "original\n")


class ComputerControlTests(unittest.TestCase):
    class FakeUser32:
        def __init__(self): self.events = []
        def GetSystemMetrics(self, index): return 1920 if index == 0 else 1080
        def SetCursorPos(self, x, y): self.events.append(("move", x, y)); return 1
        def mouse_event(self, *args): self.events.append(("mouse", *args))
        def keybd_event(self, *args): self.events.append(("key", *args))

    def test_mouse_actions_are_bounded_and_use_requested_button(self):
        user32 = self.FakeUser32()
        with patch.object(mcp_server, "_windows_desktop", return_value=user32):
            result = mcp_server._computer_click({"x": 800, "y": 600, "button": "right"})
            self.assertIn("(800, 600)", result["content"][0]["text"])
            self.assertIn(("mouse", 0x0008, 0, 0, 0, 0), user32.events)
            with self.assertRaisesRegex(ValueError, "границ"):
                mcp_server._computer_click({"x": 1920, "y": 0, "button": "left"})

    def test_keyboard_text_is_unicode_and_keys_are_allowlisted(self):
        user32 = self.FakeUser32()
        with patch.object(mcp_server, "_windows_desktop", return_value=user32):
            mcp_server._computer_type_text({"text": "Яx"})
            scan_codes = [event[2] for event in user32.events if event[0] == "key" and event[3] & 0x0004]
            self.assertIn(ord("Я"), scan_codes)
            self.assertIn(ord("x"), scan_codes)
            with self.assertRaisesRegex(ValueError, "Управляющие символы"):
                mcp_server._computer_type_text({"text": "safe\x1b"})
            mcp_server._computer_press_keys({"keys": ["CTRL", "S"]})
            self.assertEqual(user32.events[-2][1], mcp_server._KEY_CODES["S"])
            self.assertEqual(user32.events[-1][1], mcp_server._KEY_CODES["CTRL"])
            with self.assertRaisesRegex(ValueError, "разрешённых"):
                mcp_server._computer_press_keys({"keys": ["CTRL", "UNKNOWN"]})

    def test_screenshot_is_encoded_as_mcp_png_content(self):
        class FakeImage:
            def save(self, output, format):
                self_format.append(format)
                output.write(b"png")
        self_format = []
        pil = types.ModuleType("PIL")
        image_grab = types.ModuleType("PIL.ImageGrab")
        image_grab.grab = lambda all_screens: FakeImage()
        pil.ImageGrab = image_grab
        with patch.object(mcp_server, "_windows_desktop"), patch.dict(sys.modules, {"PIL": pil, "PIL.ImageGrab": image_grab}):
            result = mcp_server._computer_screenshot()
        self.assertEqual(self_format, ["PNG"])
        self.assertEqual(result["content"][0]["type"], "image")
        self.assertEqual(result["content"][0]["mimeType"], "image/png")
        self.assertEqual(__import__("base64").b64decode(result["content"][0]["data"]), b"png")

    def test_computer_tools_are_offered_without_selected_file_roots(self):
        with patch.object(mcp_server, "_roots", return_value=[]), \
             patch.object(mcp_server, "_computer_click", return_value={"content": []}) as click:
            mcp_server._dispatch("computer_click", {"x": 10, "y": 20, "button": "left"})
            click.assert_called_once()
        names = {tool["name"] for tool in mcp_server.TOOLS}
        self.assertTrue({"computer_screenshot", "computer_click", "computer_type_text", "computer_press_keys"} <= names)


class MCPChatWorkflowTests(unittest.TestCase):
    def test_chat_asks_before_tool_and_returns_tool_result_to_local_model(self):
        image_bytes = b"local screenshot bytes"
        image_data = __import__("base64").b64encode(image_bytes).decode("ascii")
        class FakeMCPClient:
            called = []
            def __init__(self, _command): pass
            def list_tools(self):
                return [{"name": "read", "description": "Read selected data", "inputSchema": {"type": "object", "properties": {"path": {"type": "string"}}}}]
            def call_tool(self, name, arguments):
                self.called.append((name, arguments))
                return {"content": [{"type": "text", "text": "approved local result"}, {"type": "image", "data": image_data, "mimeType": "image/png"}]}
            def close(self): pass

        class FakeChat:
            def __init__(self): self.calls = []; self.seen_images = []
            def __call__(self, _directory, _model, messages, **_kwargs):
                self.calls.append([dict(message) for message in messages])
                for message in messages:
                    for image_path in message.get("_image_paths", []):
                        self.seen_images.append((image_path, Path(image_path).read_bytes()))
                if len(self.calls) == 1:
                    return '{"mcp_call":{"server":"local","tool":"read","arguments":{"path":"note.txt"}}}'
                return "Готово по локальным данным."

        with tempfile.TemporaryDirectory() as directory:
            data = Path(directory)
            fake_chat = FakeChat(); FakeMCPClient.called = []
            with patch.object(app, "app_data", return_value=data), \
                 patch.object(file_data, "app_data", return_value=data), \
                 patch.object(app, "discover_model_files", return_value={}), \
                 patch.object(app, "resolve_model_path", return_value=Path(directory) / "model.gguf"), \
                 patch.object(app, "resolve_multimodal_projector", return_value=Path(directory) / "mmproj.gguf"), \
                 patch.object(app.App, "_ensure_runtime", lambda _self: None), \
                 patch.object(app, "local_chat", side_effect=fake_chat), \
                 patch.object(app, "MCPStdioClient", FakeMCPClient), \
                 patch.object(app.messagebox, "askyesno", return_value=True) as approval, \
                 patch.object(app.messagebox, "showerror"), \
                 patch.object(app, "log_event"):
                window = app.App()
                window.withdraw()
                try:
                    window.config_data["mcp_servers"] = [{"name": "local", "command": ["local-mcp.exe"], "enabled": True}]
                    window.new_chat()
                    window.mcp_mode_var.set(True)
                    window._run_chat([{"role": "system", "content": "system"}, {"role": "user", "content": "read the file"}], "chat")
                    def finish_when_idle():
                        if window.chat_busy:
                            window.after(20, finish_when_idle)
                        else:
                            window.quit()
                    window.after(20, finish_when_idle)
                    window.mainloop()
                    self.assertFalse(window.chat_busy)
                    approval.assert_called_once()
                    self.assertEqual(FakeMCPClient.called, [("read", {"path": "note.txt"})])
                    self.assertIn("approved local result", fake_chat.calls[1][-1]["content"])
                    self.assertEqual(fake_chat.seen_images[0][1], image_bytes)
                    self.assertFalse(Path(fake_chat.seen_images[0][0]).exists(), "temporary MCP screenshot should be removed after the turn")
                    self.assertIn("Готово по локальным данным.", window.chat_history[-1]["content"])
                    self.assertIn("local/read: подтверждён", window.chat_history[-1]["content"])
                finally:
                    window.index.db.close()
                    window.destroy()

    def test_computer_tools_work_without_manual_mcp_server_setup(self):
        class FakeMCPClient:
            called = []
            commands = []
            def __init__(self, command): self.commands.append(command)
            def list_tools(self):
                return [
                    {"name": "computer_press_keys", "description": "Нажать одобренные клавиши", "inputSchema": {"type": "object", "properties": {"keys": {"type": "array"}}}},
                    {"name": "list_allowed_folders", "description": "Этот посторонний инструмент не должен подключиться", "inputSchema": {"type": "object", "properties": {}}},
                ]
            def call_tool(self, name, arguments):
                self.called.append((name, arguments))
                return {"content": [{"type": "text", "text": "Клавиши нажаты после подтверждения."}]}
            def close(self): pass

        class FakeChat:
            def __init__(self): self.calls = []
            def __call__(self, _directory, _model, messages, **_kwargs):
                self.calls.append([dict(message) for message in messages])
                if len(self.calls) == 1:
                    call = json.dumps({"mcp_call": {"server": "Встроенное управление компьютером", "tool": "computer_press_keys", "arguments": {"keys": ["CTRL", "L"]}}}, ensure_ascii=False)
                    return "Проверю адресную строку:\n```json\n" + call + "\n```"
                return "Готово."

        with tempfile.TemporaryDirectory() as directory:
            data = Path(directory)
            fake_chat = FakeChat(); FakeMCPClient.called = []; FakeMCPClient.commands = []
            with patch.object(app, "app_data", return_value=data), \
                 patch.object(file_data, "app_data", return_value=data), \
                 patch.object(app, "discover_model_files", return_value={}), \
                 patch.object(app, "resolve_model_path", return_value=Path(directory) / "model.gguf"), \
                 patch.object(app, "resolve_multimodal_projector", return_value=Path(directory) / "mmproj.gguf"), \
                 patch.object(app.App, "_ensure_runtime", lambda _self: None), \
                 patch.object(app, "local_chat", side_effect=fake_chat), \
                 patch.object(app, "MCPStdioClient", FakeMCPClient), \
                 patch.object(app.messagebox, "askyesno", return_value=True) as approval, \
                 patch.object(app.messagebox, "showerror"), \
                 patch.object(app, "log_event"):
                window = app.App(); window.withdraw()
                try:
                    window.config_data["mcp_servers"] = []
                    window.new_chat()
                    self.assertFalse(window.computer_tools_var.get())
                    window.computer_tools_var.set(True); window._computer_tools_changed()
                    window._run_chat([{"role": "system", "content": "system"}, {"role": "user", "content": "Открой адрес"}], "chat")
                    def finish_when_idle():
                        if window.chat_busy: window.after(20, finish_when_idle)
                        else: window.quit()
                    window.after(20, finish_when_idle); window.mainloop()
                    self.assertFalse(window.chat_busy)
                    self.assertEqual(FakeMCPClient.called, [("computer_press_keys", {"keys": ["CTRL", "L"]})])
                    self.assertIn("--mcp-server", FakeMCPClient.commands[0])
                    self.assertEqual(approval.call_count, 1)
                    catalog = next(message["content"] for message in fake_chat.calls[0] if message.get("role") == "system" and "Доступны инструменты" in message["content"])
                    self.assertIn("computer_press_keys", catalog)
                    self.assertNotIn("list_allowed_folders", catalog)
                    self.assertIn("Клавиши нажаты после подтверждения", fake_chat.calls[1][-1]["content"])
                    active_chat = next(chat for chat in window.chats if chat["id"] == window.active_chat_id)
                    self.assertTrue(active_chat["computer_tools"])
                    active_chat_id = window.active_chat_id
                    window.new_chat()
                    self.assertFalse(window.computer_tools_var.get(), "computer access must start off in every new chat")
                    window._activate_chat(active_chat_id)
                    self.assertTrue(window.computer_tools_var.get(), "computer access must follow the selected chat")
                finally:
                    window.index.db.close(); window.destroy()

    def test_project_command_arguments_are_shown_before_tool_execution(self):
        class FakeMCPClient:
            called = []
            def __init__(self, _command): pass
            def list_tools(self):
                return [{"name": "run_project_command", "description": "Run a project command", "inputSchema": {"type": "object", "properties": {}}}]
            def call_tool(self, name, arguments):
                self.called.append((name, arguments))
                return {"content": [{"type": "text", "text": "Код выхода: 0\nSTDOUT:\npassed"}]}
            def close(self): pass

        class FakeChat:
            def __init__(self, cwd): self.calls = []; self.cwd = cwd
            def __call__(self, _directory, _model, messages, **_kwargs):
                self.calls.append([dict(message) for message in messages])
                if len(self.calls) == 1:
                    call = {"cwd": self.cwd, "argv": ["python.exe", "-m", "unittest"], "timeout_seconds": 45}
                    return json.dumps({"mcp_call": {"server": "local", "tool": "run_project_command", "arguments": call}})
                return "Проверка завершилась успешно."

        with tempfile.TemporaryDirectory() as directory:
            data = Path(directory)
            fake_chat = FakeChat(directory); FakeMCPClient.called = []
            with patch.object(app, "app_data", return_value=data), \
                 patch.object(file_data, "app_data", return_value=data), \
                 patch.object(app, "discover_model_files", return_value={}), \
                 patch.object(app.App, "_ensure_runtime", lambda _self: None), \
                 patch.object(app, "local_chat", side_effect=fake_chat), \
                 patch.object(app, "MCPStdioClient", FakeMCPClient), \
                 patch.object(app.messagebox, "askyesno", return_value=True) as approval, \
                 patch.object(app.messagebox, "showerror"), \
                 patch.object(app, "log_event"):
                window = app.App(); window.withdraw()
                try:
                    window.config_data["mcp_servers"] = [{"name": "local", "command": ["local-mcp.exe"], "enabled": True}]
                    window.new_chat(); window.mcp_mode_var.set(True)
                    window._run_chat([{"role": "system", "content": "system"}, {"role": "user", "content": "Run project tests"}], "chat")
                    def finish_when_idle():
                        if window.chat_busy: window.after(20, finish_when_idle)
                        else: window.quit()
                    window.after(20, finish_when_idle); window.mainloop()
                    self.assertFalse(window.chat_busy)
                    self.assertTrue(FakeMCPClient.called, f"chat={window.chat_history!r}; model_calls={len(fake_chat.calls)}")
                    self.assertEqual(FakeMCPClient.called[0][0], "run_project_command")
                    self.assertEqual(FakeMCPClient.called[0][1]["argv"], ["python.exe", "-m", "unittest"])
                    approval.assert_called_once()
                    prompt = approval.call_args.args[1]
                    self.assertIn(json.dumps(directory), prompt)
                    self.assertIn('"-m"', prompt)
                    self.assertIn('"unittest"', prompt)
                    self.assertIn('"timeout_seconds": 45', prompt)
                finally:
                    window.index.db.close(); window.destroy()


if __name__ == "__main__":
    unittest.main()
