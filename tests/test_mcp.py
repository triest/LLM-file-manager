import sys
import tempfile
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
            tools = client.list_tools()
            self.assertEqual(tools[0]["name"], "echo")
            self.assertIn("по-русски", tools[0]["description"])
            result = client.call_tool("echo", {"value": "local"})
            self.assertEqual(result["content"][0]["text"], "echo:local")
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


class MCPChatWorkflowTests(unittest.TestCase):
    def test_chat_asks_before_tool_and_returns_tool_result_to_local_model(self):
        class FakeMCPClient:
            called = []
            def __init__(self, _command): pass
            def list_tools(self):
                return [{"name": "read", "description": "Read selected data", "inputSchema": {"type": "object", "properties": {"path": {"type": "string"}}}}]
            def call_tool(self, name, arguments):
                self.called.append((name, arguments))
                return {"content": [{"type": "text", "text": "approved local result"}]}
            def close(self): pass

        class FakeChat:
            def __init__(self): self.calls = []
            def __call__(self, _directory, _model, messages, **_kwargs):
                self.calls.append([dict(message) for message in messages])
                if len(self.calls) == 1:
                    return '{"mcp_call":{"server":"local","tool":"read","arguments":{"path":"note.txt"}}}'
                return "Готово по локальным данным."

        with tempfile.TemporaryDirectory() as directory:
            data = Path(directory)
            fake_chat = FakeChat(); FakeMCPClient.called = []
            with patch.object(app, "app_data", return_value=data), \
                 patch.object(file_data, "app_data", return_value=data), \
                 patch.object(app, "discover_model_files", return_value={}), \
                 patch.object(app.App, "_ensure_runtime", lambda _self: None), \
                 patch.object(app, "local_chat", side_effect=fake_chat), \
                 patch.object(app, "MCPStdioClient", FakeMCPClient), \
                 patch.object(app.messagebox, "askyesno", return_value=True) as approval, \
                 patch.object(app.messagebox, "showerror"):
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
                    self.assertIn("Готово по локальным данным.", window.chat_history[-1]["content"])
                    self.assertIn("local/read: подтверждён", window.chat_history[-1]["content"])
                finally:
                    window.index.db.close()
                    window.destroy()


if __name__ == "__main__":
    unittest.main()
