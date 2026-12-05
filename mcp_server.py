"""Read/search and reviewed text-edit tools exposed over local MCP stdio."""
from __future__ import annotations

import difflib
import hashlib
import os
import shutil
import tempfile
import tkinter as tk
from tkinter import ttk
from datetime import datetime
from pathlib import Path

from file_data import Index, app_data, is_plain_text_file, read_config, read_editable_text
from mcp_support import serve_stdio

MAX_OUTPUT_CHARS = 90_000
MAX_EDIT_CHARS = 75_000
SKIP_DIRS = {".git", "node_modules", "__pycache__", "$RECYCLE.BIN", "System Volume Information"}
EDITABLE_EXTS = {".txt", ".md", ".rst", ".csv", ".tsv", ".json", ".xml", ".html", ".htm", ".py", ".js", ".ts", ".css", ".log", ".ini", ".yaml", ".yml", ".toml", ".sql", ".sh", ".ps1", ".bat", ".cs", ".java", ".go", ".rs", ".c", ".h", ".cpp", ".hpp", ".jsx", ".tsx", ".vue", ".svelte", ".php", ".rb", ".swift", ".kt", ".properties", ".env"}

TOOLS = [
    {"name": "list_allowed_folders", "description": "Показать корневые папки, выбранные пользователем в приложении.", "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False}},
    {"name": "list_files", "description": "Перечислить файлы внутри выбранной пользователем папки. Путь должен оставаться внутри разрешённого корня.", "inputSchema": {"type": "object", "properties": {"path": {"type": "string"}, "limit": {"type": "integer", "minimum": 1, "maximum": 200}}, "required": ["path"], "additionalProperties": False}},
    {"name": "search_files", "description": "Найти имя или содержимое файлов только в выбранных папках.", "inputSchema": {"type": "object", "properties": {"query": {"type": "string", "minLength": 1}, "limit": {"type": "integer", "minimum": 1, "maximum": 30}}, "required": ["query"], "additionalProperties": False}},
    {"name": "read_text_file", "description": "Прочитать текстовый или исходный файл внутри выбранной папки (до 90 000 символов).", "inputSchema": {"type": "object", "properties": {"path": {"type": "string"}}, "required": ["path"], "additionalProperties": False}},
    {"name": "apply_reviewed_text_edit", "description": "Предложить замену существующего текстового или исходного файла. Пользователю будет показан diff; запись возможна только после явного подтверждения, с резервной копией. Удаление недоступно.", "inputSchema": {"type": "object", "properties": {"path": {"type": "string"}, "expected_sha256": {"type": "string", "description": "SHA-256 текущей версии, полученный чтением файла."}, "new_text": {"type": "string", "maxLength": 75000}}, "required": ["path", "expected_sha256", "new_text"], "additionalProperties": False}},
]


def _roots():
    result = []
    for raw in read_config().get("folders", []):
        try:
            path = Path(raw).expanduser().resolve(strict=True)
            if path.is_dir() and path not in result:
                result.append(path)
        except (OSError, RuntimeError, TypeError):
            continue
    return result


def _allowed_path(raw: str, roots: list[Path], *, strict=True) -> Path:
    if not isinstance(raw, str) or not raw.strip():
        raise ValueError("Укажите путь внутри выбранной пользователем папки")
    raw_path = Path(raw).expanduser()
    try:
        cursor = raw_path
        while cursor != cursor.parent:
            if cursor.is_symlink():
                raise PermissionError("Символические ссылки не поддерживаются MCP-инструментом")
            cursor = cursor.parent
        path = raw_path.resolve(strict=strict)
    except (OSError, RuntimeError) as exc:
        raise ValueError("Файл или папка недоступны") from exc
    if not any(path == root or root in path.parents for root in roots):
        raise PermissionError("Путь находится вне выбранных пользователем папок")
    return path


def _review_diff(path: Path, before: str, after: str) -> bool:
    root = tk.Tk()
    root.title(f"Проверка правки MCP — {path.name}")
    root.geometry("900x620")
    root.columnconfigure(0, weight=1); root.rowconfigure(1, weight=1)
    ttk.Label(root, text=f"Проверьте изменения для {path}. Исходник пока не менялся.", padding=10).grid(row=0, column=0, sticky="w")
    view = tk.Text(root, wrap="none", font=("Consolas", 10))
    view.grid(row=1, column=0, sticky="nsew", padx=10, pady=5)
    view.insert("1.0", "".join(difflib.unified_diff(before.splitlines(True), after.splitlines(True), fromfile=str(path), tofile=str(path) + " (предложение)")))
    view.configure(state="disabled")
    decision = {"accepted": False}
    buttons = ttk.Frame(root, padding=10); buttons.grid(row=2, column=0, sticky="e")
    ttk.Button(buttons, text="Отклонить", command=root.destroy).pack(side="right", padx=4)
    def accept():
        decision["accepted"] = True
        root.destroy()
    ttk.Button(buttons, text="Подтвердить и сохранить с backup", command=accept).pack(side="right", padx=4)
    root.mainloop()
    return decision["accepted"]


def _dispatch(name: str, args: dict):
    roots = _roots()
    if name == "list_allowed_folders":
        return {"content": [{"type": "text", "text": "\n".join(map(str, roots)) or "Папки не выбраны."}]}
    if not roots:
        raise PermissionError("Сначала выберите папку на вкладке «Файлы и поиск».")
    if name == "list_files":
        base = _allowed_path(args.get("path", ""), roots)
        if not base.is_dir():
            raise ValueError("Указанный путь не является папкой")
        limit = max(1, min(int(args.get("limit", 100)), 200))
        entries = []
        for item in sorted(base.iterdir(), key=lambda p: (not p.is_dir(), p.name.casefold())):
            if item.name in SKIP_DIRS:
                continue
            entries.append(("[папка] " if item.is_dir() else "[файл] ") + str(item))
            if len(entries) >= limit:
                break
        return {"content": [{"type": "text", "text": "\n".join(entries) or "Папка пуста."}]}
    if name == "search_files":
        query = str(args.get("query", "")).strip()
        if not query:
            raise ValueError("Поисковый запрос пуст")
        limit = max(1, min(int(args.get("limit", 20)), 30))
        index = Index(app_data() / "files.sqlite3")
        try:
            rows = index.search(query, limit=500)
        finally:
            index.db.close()
        found = []
        for path, _name, _ext, _size, _mtime, body in rows:
            try:
                candidate = Path(path).resolve(strict=True)
                if not any(candidate == root or root in candidate.parents for root in roots):
                    continue
            except (OSError, RuntimeError):
                continue
            excerpt = " ".join(str(body or "").split())[:500]
            found.append(f"{candidate}\n{excerpt}")
            if len(found) >= limit:
                break
        return {"content": [{"type": "text", "text": "\n\n".join(found) or "Совпадений нет. Индексируйте выбранные папки."}]}
    if name in {"read_text_file", "apply_reviewed_text_edit"}:
        path = _allowed_path(args.get("path", ""), roots)
        if not path.is_file() or path.suffix.casefold() not in EDITABLE_EXTS or not is_plain_text_file(path):
            raise ValueError("Поддерживаются только существующие текстовые и исходные файлы")
        if path.stat().st_size > MAX_OUTPUT_CHARS * 4:
            raise ValueError("Файл слишком большой для MCP-инструмента")
        original, encoding = read_editable_text(path)
        if len(original) > MAX_OUTPUT_CHARS:
            raise ValueError("Файл превышает лимит 90 000 символов")
        if name == "read_text_file":
            digest_before = hashlib.sha256(path.read_bytes()).hexdigest()
            original, encoding = read_editable_text(path)
            if hashlib.sha256(path.read_bytes()).hexdigest() != digest_before:
                raise RuntimeError("Файл изменился во время чтения. Прочитайте его ещё раз.")
            if len(original) > MAX_OUTPUT_CHARS:
                raise ValueError("Файл превышает лимит 90 000 символов")
            digest = digest_before
            return {"content": [{"type": "text", "text": f"SHA256: {digest}\n{original}"}]}
        edited = args.get("new_text")
        if not isinstance(edited, str) or len(edited) > MAX_EDIT_CHARS:
            raise ValueError("Новый текст должен быть строкой не длиннее 75 000 символов")
        current_hash = hashlib.sha256(path.read_bytes()).hexdigest()
        if current_hash.casefold() != str(args.get("expected_sha256", "")).casefold():
            raise RuntimeError("Файл изменился после чтения. Прочитайте его заново и подготовьте новую правку.")
        if not _review_diff(path, original, edited):
            return {"content": [{"type": "text", "text": "Пользователь отклонил правку. Файл не менялся."}]}
        if hashlib.sha256(path.read_bytes()).hexdigest() != current_hash:
            raise RuntimeError("Файл изменился во время проверки. Правка отменена.")
        backup = path.with_name(path.name + ".backup-" + datetime.now().strftime("%Y%m%d-%H%M%S-%f"))
        shutil.copy2(path, backup)
        if hashlib.sha256(backup.read_bytes()).hexdigest() != current_hash:
            raise RuntimeError(f"Файл изменился при создании резервной копии. Запись отменена; проверьте копию: {backup}")
        temp_path = None
        try:
            with tempfile.NamedTemporaryFile("w", encoding=encoding, newline="", dir=path.parent, prefix=f".{path.name}.", suffix=".tmp", delete=False) as stream:
                temp_path = Path(stream.name)
                stream.write(edited)
                stream.flush()
                os.fsync(stream.fileno())
            temp_path.replace(path)
        finally:
            if temp_path is not None and temp_path.exists():
                temp_path.unlink()
        index = Index(app_data() / "files.sqlite3")
        try:
            index.refresh_path(path)
        finally:
            index.db.close()
        return {"content": [{"type": "text", "text": f"Изменение принято и сохранено. Резервная копия: {backup}"}]}
    raise ValueError("Неизвестный MCP-инструмент")


def main():
    serve_stdio(_dispatch, TOOLS, name="LocalFileManager", version="1.0")

