"""Scoped file and explicitly approved project tools exposed over local MCP stdio."""
from __future__ import annotations

import difflib
import base64
import ctypes
from io import BytesIO
import hashlib
import os
import shutil
import subprocess
import tempfile
import tkinter as tk
from tkinter import ttk
from datetime import datetime
from pathlib import Path

from file_data import Index, app_data, is_plain_text_file, read_config, read_editable_text
from mcp_support import serve_stdio

MAX_OUTPUT_CHARS = 90_000
MAX_EDIT_CHARS = 75_000
MAX_COMMAND_CHARS = 6_000
MAX_COMMAND_OUTPUT_CHARS = 40_000
MAX_COMMAND_TIMEOUT_SECONDS = 300
MAX_COMPUTER_TEXT_CHARS = 2000
SKIP_DIRS = {".git", "node_modules", "__pycache__", "$RECYCLE.BIN", "System Volume Information"}
EDITABLE_EXTS = {".txt", ".md", ".rst", ".csv", ".tsv", ".json", ".xml", ".html", ".htm", ".py", ".js", ".ts", ".css", ".log", ".ini", ".yaml", ".yml", ".toml", ".sql", ".sh", ".ps1", ".bat", ".cs", ".java", ".go", ".rs", ".c", ".h", ".cpp", ".hpp", ".jsx", ".tsx", ".vue", ".svelte", ".php", ".rb", ".swift", ".kt", ".properties", ".env"}

TOOLS = [
    {"name": "list_allowed_folders", "description": "Показать корневые папки, выбранные пользователем в приложении.", "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False}},
    {"name": "list_files", "description": "Перечислить файлы внутри выбранной пользователем папки. Путь должен оставаться внутри разрешённого корня.", "inputSchema": {"type": "object", "properties": {"path": {"type": "string"}, "limit": {"type": "integer", "minimum": 1, "maximum": 200}}, "required": ["path"], "additionalProperties": False}},
    {"name": "search_files", "description": "Найти имя или содержимое файлов только в выбранных папках.", "inputSchema": {"type": "object", "properties": {"query": {"type": "string", "minLength": 1}, "limit": {"type": "integer", "minimum": 1, "maximum": 30}}, "required": ["query"], "additionalProperties": False}},
    {"name": "read_text_file", "description": "Прочитать текстовый или исходный файл внутри выбранной папки (до 90 000 символов).", "inputSchema": {"type": "object", "properties": {"path": {"type": "string"}}, "required": ["path"], "additionalProperties": False}},
    {"name": "apply_reviewed_text_edit", "description": "Предложить замену существующего текстового или исходного файла. Пользователю будет показан diff; запись возможна только после явного подтверждения, с резервной копией. Удаление недоступно.", "inputSchema": {"type": "object", "properties": {"path": {"type": "string"}, "expected_sha256": {"type": "string", "description": "SHA-256 текущей версии, полученный чтением файла."}, "new_text": {"type": "string", "maxLength": 75000}}, "required": ["path", "expected_sha256", "new_text"], "additionalProperties": False}},
    {"name": "run_project_command", "description": "Запустить одну указанную локальную команду в выбранной папке проекта. Используется shell=False; полный cwd, argv и timeout показываются пользователю для подтверждения перед запуском. stdout/stderr возвращаются как недоверенные данные.", "inputSchema": {"type": "object", "properties": {"cwd": {"type": "string"}, "argv": {"type": "array", "items": {"type": "string", "minLength": 1, "maxLength": 4096}, "minItems": 1, "maxItems": 64}, "timeout_seconds": {"type": "integer", "minimum": 1, "maximum": 300}}, "required": ["cwd", "argv", "timeout_seconds"], "additionalProperties": False}},
    {"name": "computer_screenshot", "description": "Сделать снимок главного экрана Windows. Показывается пользователю в подтверждении; изображение передаётся только локальной модели в этом чате.", "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False}},
    {"name": "computer_click", "description": "Нажать левую или правую кнопку мыши в указанной экранной точке Windows. Координаты и кнопка показываются пользователю до действия.", "inputSchema": {"type": "object", "properties": {"x": {"type": "integer", "minimum": 0}, "y": {"type": "integer", "minimum": 0}, "button": {"type": "string", "enum": ["left", "right"]}}, "required": ["x", "y", "button"], "additionalProperties": False}},
    {"name": "computer_type_text", "description": "Ввести указанный текст в активное окно Windows через клавиатуру (до 2 000 символов). Точный текст показывается пользователю перед действием.", "inputSchema": {"type": "object", "properties": {"text": {"type": "string", "maxLength": 2000}}, "required": ["text"], "additionalProperties": False}},
    {"name": "computer_press_keys", "description": "Нажать одну клавишу или сочетание до четырёх разрешённых клавиш Windows. Сочетание показывается пользователю перед действием.", "inputSchema": {"type": "object", "properties": {"keys": {"type": "array", "items": {"type": "string", "enum": ["CTRL", "ALT", "SHIFT", "WIN", "ENTER", "TAB", "ESC", "SPACE", "BACKSPACE", "DELETE", "UP", "DOWN", "LEFT", "RIGHT", "HOME", "END", "PAGEUP", "PAGEDOWN", "F1", "F2", "F3", "F4", "F5", "F6", "F7", "F8", "F9", "F10", "F11", "F12", *list("ABCDEFGHIJKLMNOPQRSTUVWXYZ")]}, "minItems": 1, "maxItems": 4}}, "required": ["keys"], "additionalProperties": False}},
]

_KEY_CODES = {
    "CTRL": 0x11, "ALT": 0x12, "SHIFT": 0x10, "WIN": 0x5B,
    "ENTER": 0x0D, "TAB": 0x09, "ESC": 0x1B, "SPACE": 0x20,
    "BACKSPACE": 0x08, "DELETE": 0x2E, "UP": 0x26, "DOWN": 0x28,
    "LEFT": 0x25, "RIGHT": 0x27, "HOME": 0x24, "END": 0x23,
    "PAGEUP": 0x21, "PAGEDOWN": 0x22,
    **{f"F{i}": 0x70 + i - 1 for i in range(1, 13)},
    **{letter: ord(letter) for letter in "ABCDEFGHIJKLMNOPQRSTUVWXYZ"},
}


def _windows_desktop():
    if os.name != "nt":
        raise RuntimeError("Управление экраном доступно только в Windows")
    return ctypes.windll.user32


def _computer_screenshot():
    _windows_desktop()
    try:
        from PIL import ImageGrab
    except ImportError as exc:
        raise RuntimeError("Для снимка экрана установите Pillow: python -m pip install Pillow") from exc
    image = ImageGrab.grab(all_screens=False)
    output = BytesIO()
    image.save(output, format="PNG")
    return {"content": [{"type": "image", "data": base64.b64encode(output.getvalue()).decode("ascii"), "mimeType": "image/png"}]}


def _computer_click(args):
    user32 = _windows_desktop()
    x, y = args.get("x"), args.get("y")
    if type(x) is not int or type(y) is not int:
        raise ValueError("Координаты мыши должны быть целыми числами")
    width, height = user32.GetSystemMetrics(0), user32.GetSystemMetrics(1)
    if not (0 <= x < width and 0 <= y < height):
        raise ValueError(f"Точка находится за границами основного экрана ({width}×{height})")
    button = args.get("button")
    flags = {"left": (0x0002, 0x0004), "right": (0x0008, 0x0010)}.get(button)
    if flags is None:
        raise ValueError("Кнопка мыши должна быть left или right")
    if not user32.SetCursorPos(x, y):
        raise RuntimeError("Windows не переместила указатель мыши")
    user32.mouse_event(flags[0], 0, 0, 0, 0)
    user32.mouse_event(flags[1], 0, 0, 0, 0)
    return {"content": [{"type": "text", "text": f"Нажата кнопка {button} в точке ({x}, {y}). Сделайте снимок экрана, чтобы проверить результат."}]}


def _computer_type_text(args):
    user32 = _windows_desktop()
    value = args.get("text")
    if isinstance(value, str):
        value = value.replace("\r\n", "\n").replace("\r", "\n")
    if not isinstance(value, str) or len(value) > MAX_COMPUTER_TEXT_CHARS or "\0" in value:
        raise ValueError(f"Текст должен содержать не более {MAX_COMPUTER_TEXT_CHARS} символов и не содержать NUL")
    if any(ord(char) < 32 and char not in "\n\t" for char in value):
        raise ValueError("Управляющие символы клавиатуры не поддерживаются; оставьте только переносы строк и табуляцию")
    for char in value:
        if char == "\n":
            user32.keybd_event(_KEY_CODES["ENTER"], 0, 0, 0)
            user32.keybd_event(_KEY_CODES["ENTER"], 0, 0x0002, 0)
            continue
        if char == "\t":
            user32.keybd_event(_KEY_CODES["TAB"], 0, 0, 0)
            user32.keybd_event(_KEY_CODES["TAB"], 0, 0x0002, 0)
            continue
        encoded = char.encode("utf-16-le", errors="surrogatepass")
        for offset in range(0, len(encoded), 2):
            scan = int.from_bytes(encoded[offset:offset + 2], "little")
            user32.keybd_event(0, scan, 0x0004, 0)
            user32.keybd_event(0, scan, 0x0004 | 0x0002, 0)
    return {"content": [{"type": "text", "text": f"В активное окно введено {len(value)} символов."}]}


def _computer_press_keys(args):
    user32 = _windows_desktop()
    keys = args.get("keys")
    if not isinstance(keys, list) or not 1 <= len(keys) <= 4 or any(not isinstance(key, str) or key not in _KEY_CODES for key in keys):
        raise ValueError("Укажите сочетание из 1–4 разрешённых клавиш")
    if len(set(keys)) != len(keys):
        raise ValueError("Одна клавиша не может повторяться в сочетании")
    pressed = []
    try:
        for key in keys:
            code = _KEY_CODES[key]
            user32.keybd_event(code, 0, 0, 0)
            pressed.append(code)
    finally:
        for code in reversed(pressed):
            user32.keybd_event(code, 0, 0x0002, 0)
    return {"content": [{"type": "text", "text": "Нажато сочетание: " + "+".join(keys)}]}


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


def _run_project_command(args: dict, roots: list[Path]):
    cwd = _allowed_path(args.get("cwd", ""), roots)
    if not cwd.is_dir():
        raise ValueError("Рабочий путь команды должен быть папкой внутри выбранного проекта")
    argv = args.get("argv")
    if (not isinstance(argv, list) or not argv or len(argv) > 64 or
            any(not isinstance(part, str) or not part or "\0" in part for part in argv)):
        raise ValueError("Команда должна быть списком из 1–64 непустых аргументов")
    if len(str(argv).encode("utf-8", errors="replace")) > MAX_COMMAND_CHARS:
        raise ValueError("Команда превышает 6 000 символов")
    try:
        timeout = int(args.get("timeout_seconds", 120))
    except (TypeError, ValueError) as exc:
        raise ValueError("Тайм-аут должен быть целым числом секунд") from exc
    if not 1 <= timeout <= MAX_COMMAND_TIMEOUT_SECONDS:
        raise ValueError(f"Тайм-аут должен быть от 1 до {MAX_COMMAND_TIMEOUT_SECONDS} секунд")

    raw_executable = argv[0]
    executable_path = Path(raw_executable).expanduser()
    if executable_path.is_absolute() or "/" in raw_executable or "\\" in raw_executable:
        if not executable_path.is_absolute():
            executable_path = cwd / executable_path
        executable = _allowed_path(str(executable_path), roots)
    else:
        located = shutil.which(raw_executable)
        if not located:
            raise ValueError(f"Исполняемая команда не найдена в PATH: {raw_executable}")
        executable = Path(located).resolve(strict=True)
    if executable.suffix.casefold() not in {".exe", ".com"}:
        raise PermissionError("Разрешён запуск только отдельного .exe или .com; shell-скрипты и batch-файлы не поддерживаются")
    if executable.stem.casefold() in {"cmd", "powershell", "pwsh", "bash", "sh", "zsh", "wscript", "cscript"}:
        raise PermissionError("Командные оболочки и shell-интерпретаторы через MCP не запускаются")
    argv = [str(executable), *argv[1:]]

    env = {key: value for key, value in os.environ.items()
           if key.upper() in {"PATH", "SYSTEMROOT", "WINDIR", "TEMP", "TMP", "USERPROFILE", "APPDATA", "LOCALAPPDATA"}}
    try:
        completed = subprocess.run(
            argv, cwd=str(cwd), env=env, shell=False, stdin=subprocess.DEVNULL,
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=timeout, check=False,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        exit_code = completed.returncode
        stdout, stderr = completed.stdout or "", completed.stderr or ""
        timed_out = False
    except subprocess.TimeoutExpired as exc:
        exit_code = None
        stdout = exc.stdout.decode("utf-8", errors="replace") if isinstance(exc.stdout, bytes) else (exc.stdout or "")
        stderr = exc.stderr.decode("utf-8", errors="replace") if isinstance(exc.stderr, bytes) else (exc.stderr or "")
        timed_out = True
    combined = ("STDOUT:\n" + stdout + "\nSTDERR:\n" + stderr).strip()
    truncated = len(combined) > MAX_COMMAND_OUTPUT_CHARS
    if truncated:
        combined = combined[:MAX_COMMAND_OUTPUT_CHARS]
    status = f"Тайм-аут после {timeout} с" if timed_out else f"Код выхода: {exit_code}"
    if truncated:
        status += f"; вывод показан частично (лимит {MAX_COMMAND_OUTPUT_CHARS} символов)"
    return {"content": [{"type": "text", "text": f"{status}\n\n{combined or 'Команда не вывела текст.'}"}]}


def _dispatch(name: str, args: dict):
    roots = _roots()
    if name == "computer_screenshot":
        return _computer_screenshot()
    if name == "computer_click":
        return _computer_click(args)
    if name == "computer_type_text":
        return _computer_type_text(args)
    if name == "computer_press_keys":
        return _computer_press_keys(args)
    if name == "list_allowed_folders":
        return {"content": [{"type": "text", "text": "\n".join(map(str, roots)) or "Папки не выбраны."}]}
    if not roots:
        raise PermissionError("Сначала выберите папку на вкладке «Файлы и поиск».")
    if name == "run_project_command":
        return _run_project_command(args, roots)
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
            rows = index.search(query, limit=500, roots=[str(root) for root in roots])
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

