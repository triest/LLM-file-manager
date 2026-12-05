"""Local configuration, document adapters, text extraction, and file index."""
from __future__ import annotations

import json
import logging
from logging.handlers import RotatingFileHandler
import os
import re
import sqlite3
import threading
import tempfile
import zipfile
import difflib
from pathlib import Path
from datetime import datetime
from html.parser import HTMLParser
import xml.etree.ElementTree as ET

MAX_TEXT = 500_000
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}
SUPPORTED = {".txt", ".md", ".rst", ".csv", ".tsv", ".json", ".xml", ".html", ".htm", ".py", ".js", ".ts", ".css", ".log", ".ini", ".yaml", ".yml", ".toml", ".rtf", ".docx", ".xlsx", ".xlsm", ".xls", ".xlsb", ".pptx", ".odt", ".ods", ".odp", ".pdf", ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".sql", ".sh", ".ps1", ".bat", ".cs", ".java", ".go", ".rs", ".c", ".h", ".cpp", ".hpp", ".jsx", ".tsx", ".vue", ".svelte", ".php", ".rb", ".swift", ".kt", ".properties", ".env"}
_APP_LOGGER = None

def app_data() -> Path:
    root = Path(os.environ.get("APPDATA", Path.home())) / "LocalFileManager"
    root.mkdir(parents=True, exist_ok=True)
    return root

def app_logger():
    global _APP_LOGGER
    if _APP_LOGGER is None:
        logger = logging.getLogger("local_file_manager")
        logger.setLevel(logging.INFO)
        logger.propagate = False
        if not logger.handlers:
            handler = RotatingFileHandler(app_data() / "app.log", maxBytes=2_000_000, backupCount=3, encoding="utf-8")
            handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
            logger.addHandler(handler)
        _APP_LOGGER = logger
    return _APP_LOGGER

def log_event(message: str, *, exc_info=False):
    try: app_logger().info(message, exc_info=exc_info)
    except OSError: pass

def read_config() -> dict:
    p = app_data() / "config.json"
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {"folders": [], "model": "qwen2.5:7b", "model_dir": str(Path("J:/OllamaModels"))}

def write_json_atomic(path: str | Path, value) -> None:
    """Replace a local JSON state file atomically from a flushed sibling temp file."""
    path = Path(path)
    encoded = json.dumps(value, ensure_ascii=False, indent=2).encode("utf-8")
    temporary_path = None
    try:
        with tempfile.NamedTemporaryFile("wb", prefix=f".{path.name}.", suffix=".tmp", dir=path.parent, delete=False) as stream:
            temporary_path = Path(stream.name)
            stream.write(encoded)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary_path, path)
        temporary_path = None
    finally:
        if temporary_path is not None:
            try: temporary_path.unlink()
            except OSError: pass

def write_config(config: dict) -> None:
    write_json_atomic(app_data() / "config.json", config)

def clean_html(source: str) -> str:
    class TextOnly(HTMLParser):
        def __init__(self):
            super().__init__(); self.parts = []
        def handle_data(self, data): self.parts.append(data)
    parser = TextOnly()
    parser.feed(source)
    return " ".join(parser.parts)

def xml_text(data: bytes) -> str:
    try:
        root = ET.fromstring(data)
        return " ".join(t.strip() for t in root.itertext() if t and t.strip())
    except ET.ParseError:
        return ""

def load_excel_workbook_for_edit(path: Path):
    """Load a spreadsheet into an editable workbook; legacy formats become XLSX data copies."""
    from openpyxl import Workbook, load_workbook
    ext = path.suffix.lower()
    if ext in {".xlsx", ".xlsm"}:
        return load_workbook(path, data_only=False, keep_vba=ext == ".xlsm")
    output = Workbook()
    if ext == ".xls":
        import xlrd
        source = xlrd.open_workbook(str(path), on_demand=True)
        sheets = source.sheets()
        if not sheets: return output
        output.active.title = sheets[0].name[:31] or "Sheet1"
        targets = [output.active]
        for sheet in sheets[1:]: targets.append(output.create_sheet(sheet.name[:31] or "Sheet"))
        for sheet, target in zip(sheets, targets):
            for row in range(sheet.nrows):
                for col in range(sheet.ncols):
                    cell = sheet.cell(row, col)
                    if cell.ctype != xlrd.XL_CELL_EMPTY:
                        target.cell(row + 1, col + 1).value = cell.value
        source.release_resources()
        return output
    if ext == ".xlsb":
        import pyxlsb
        from openpyxl.utils import get_column_letter
        with pyxlsb.open_workbook(str(path)) as source:
            for index, name in enumerate(source.sheets):
                target = output.active if index == 0 else output.create_sheet()
                target.title = (name[:31] or f"Sheet{index + 1}")
                with source.get_sheet(name) as sheet:
                    for row in sheet.rows():
                        for cell in row:
                            if cell.v is not None:
                                target.cell(cell.r + 1, cell.c + 1).value = cell.v
        return output
    raise ValueError(f"Формат {ext} нельзя редактировать как таблицу")

def excel_workbook_text(path: Path, max_chars=MAX_TEXT) -> str:
    """Create a bounded, cell-addressed local context for spreadsheet chat/editing."""
    from openpyxl.utils import get_column_letter
    ext = path.suffix.lower(); chunks = []; used = 0; nonempty = 0
    if ext in {".xlsx", ".xlsm"}:
        from openpyxl import load_workbook
        workbook = load_workbook(path, read_only=True, data_only=False, keep_vba=ext == ".xlsm")
        try:
            for sheet in workbook.worksheets:
                chunks.append(f"\n## Лист: {sheet.title}")
                max_row, max_col = min(sheet.max_row or 0, 10000), min(sheet.max_column or 0, 100)
                for row in sheet.iter_rows(max_row=max_row, max_col=max_col):
                    for cell in row:
                        if cell.value is None: continue
                        line = f"{cell.coordinate}: {cell.value}"
                        if used + len(line) > max_chars or nonempty >= 10000: return "\n".join(chunks) + "\n[контекст таблицы ограничен]"
                        chunks.append(line); used += len(line); nonempty += 1
        finally: workbook.close()
    elif ext == ".xls":
        import xlrd
        source = xlrd.open_workbook(str(path), on_demand=True)
        try:
            for sheet in source.sheets():
                chunks.append(f"\n## Лист: {sheet.name}")
                for row in range(min(sheet.nrows, 10000)):
                    for col in range(min(sheet.ncols, 100)):
                        value = sheet.cell_value(row, col)
                        if value in (None, ""): continue
                        line = f"{get_column_letter(col + 1)}{row + 1}: {value}"
                        if used + len(line) > max_chars or nonempty >= 10000: return "\n".join(chunks) + "\n[контекст таблицы ограничен]"
                        chunks.append(line); used += len(line); nonempty += 1
        finally: source.release_resources()
    elif ext == ".xlsb":
        import pyxlsb
        with pyxlsb.open_workbook(str(path)) as source:
            for name in source.sheets:
                chunks.append(f"\n## Лист: {name}")
                with source.get_sheet(name) as sheet:
                    for row in sheet.rows():
                        for cell in row:
                            if cell.v is None: continue
                            line = f"{get_column_letter(cell.c + 1)}{cell.r + 1}: {cell.v}"
                            if used + len(line) > max_chars or nonempty >= 10000: return "\n".join(chunks) + "\n[контекст таблицы ограничен]"
                            chunks.append(line); used += len(line); nonempty += 1
    return "\n".join(chunks)[:max_chars]

def validate_excel_operations(path: Path, plan: dict):
    from openpyxl.utils.cell import coordinate_to_tuple
    operations = plan.get("operations") if isinstance(plan, dict) else None
    if operations is None and isinstance(plan, dict) and isinstance(plan.get("cells"), dict):
        operations = []
        for address, entry in plan["cells"].items():
            if not isinstance(address, str) or "!" not in address: raise ValueError("Ячейка в плане должна иметь адрес Лист!A1")
            sheet, cell = address.rsplit("!", 1)
            value = entry.get("value") if isinstance(entry, dict) and set(entry) == {"value"} else entry
            operations.append({"sheet": sheet, "cell": cell, "value": value})
    if not isinstance(operations, list) or not operations or len(operations) > 2000:
        raise ValueError("Нужен список из 1–2000 точечных изменений ячеек")
    workbook = load_excel_workbook_for_edit(path)
    validated = []; seen = set()
    try:
        for operation in operations:
            if not isinstance(operation, dict) or set(operation) != {"sheet", "cell", "value"}:
                raise ValueError("Каждое изменение должно содержать только лист, ячейку и новое значение")
            sheet_name, coordinate, value = operation["sheet"], operation["cell"], operation["value"]
            if not isinstance(sheet_name, str) or sheet_name not in workbook.sheetnames:
                raise ValueError(f"Неизвестный лист: {sheet_name!r}")
            if not isinstance(coordinate, str): raise ValueError("Неверный адрес ячейки")
            row, col = coordinate_to_tuple(coordinate.upper())
            if row > 1_048_576 or col > 16_384: raise ValueError("Адрес ячейки выходит за границы Excel")
            key = (sheet_name, coordinate.upper())
            if key in seen: raise ValueError(f"Повторная правка ячейки {sheet_name}!{coordinate}")
            seen.add(key)
            if isinstance(value, (dict, list)) or value is None or not isinstance(value, (str, int, float, bool)):
                raise ValueError("Ячейка должна получить текст, число или логическое значение")
            if isinstance(value, str) and len(value) > 10000: raise ValueError("Значение ячейки превышает 10 000 символов")
            if isinstance(value, float) and (value != value or abs(value) == float("inf")): raise ValueError("Недопустимое число")
            old = workbook[sheet_name][coordinate.upper()].value
            if workbook[sheet_name][coordinate.upper()].__class__.__name__ == "MergedCell":
                raise ValueError(f"Ячейка {sheet_name}!{coordinate} входит в объединённый диапазон и недоступна для изменения")
            validated.append({"sheet": sheet_name, "cell": coordinate.upper(), "value": value, "old": old})
    finally: workbook.close()
    return validated

def write_excel_operations(source: Path, target: Path, operations: list[dict]):
    workbook = load_excel_workbook_for_edit(source)
    try:
        for operation in operations:
            if operation["sheet"] not in workbook.sheetnames: raise ValueError("Лист изменился после проверки")
            cell = workbook[operation["sheet"]][operation["cell"]]
            if cell.value != operation.get("old"):
                raise ValueError(f"Ячейка {operation['sheet']}!{operation['cell']} изменилась после предпросмотра; создайте правку заново")
            cell.value = operation["value"]
        workbook.save(target)
    finally: workbook.close()

def docx_paragraphs(path: Path):
    """Return stable paragraph ids and text from a Word document's text parts."""
    records = []
    with zipfile.ZipFile(path) as archive:
        names = sorted(n for n in archive.namelist() if re.fullmatch(r"word/(document|header\d+|footer\d+|footnotes|endnotes)\.xml", n))
        for name in names:
            root = ET.fromstring(archive.read(name))
            for index, paragraph in enumerate(root.iter(f"{{{W_NS}}}p")):
                text = "".join(node.text or "" for node in paragraph.iter(f"{{{W_NS}}}t"))
                if text.strip(): records.append({"id": len(records) + 1, "part": name, "index": index, "text": text})
    return records

def write_docx_edits(source: Path, target: Path, changes: list[dict]):
    """Rewrite selected paragraph text while retaining the rest of the DOCX package."""
    by_part = {}
    for change in changes: by_part.setdefault(change["part"], {})[change["index"]] = change.get("new_text", change["text"])
    with zipfile.ZipFile(source, "r") as original, zipfile.ZipFile(target, "w") as output:
        for info in original.infolist():
            data = original.read(info.filename)
            replacements = by_part.get(info.filename)
            if replacements:
                root = ET.fromstring(data); paragraphs = list(root.iter(f"{{{W_NS}}}p"))
                for index, new_text in replacements.items():
                    paragraph = paragraphs[index]
                    nodes = list(paragraph.iter(f"{{{W_NS}}}t"))
                    if nodes:
                        nodes[0].text = new_text
                        if new_text[:1].isspace() or new_text[-1:].isspace(): nodes[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                        for node in nodes[1:]: node.text = ""
                    else:
                        run = ET.SubElement(paragraph, f"{{{W_NS}}}r")
                        text_node = ET.SubElement(run, f"{{{W_NS}}}t"); text_node.text = new_text
                for prefix, quote, uri in re.findall(rb'xmlns(?::([A-Za-z_][\w.-]*))?=(["\'])(.*?)\2', original.read(info.filename)):
                    try: ET.register_namespace(prefix.decode("ascii") if prefix else "", uri.decode("utf-8"))
                    except ValueError: pass
                serialized = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                # Keep namespace declarations referenced only by mc:Ignorable values.
                old_open = re.search(rb"<[A-Za-z_][^>]*>", original.read(info.filename))
                new_open = re.search(rb"<[A-Za-z_][^>]*>", serialized)
                if old_open and new_open:
                    declarations = re.findall(rb'xmlns(?::[A-Za-z_][\w.-]*)?=["\'][^"\']+["\']', old_open.group(0))
                    missing = [d for d in declarations if d not in new_open.group(0)]
                    if missing:
                        insert_at = new_open.end() - (2 if new_open.group(0).endswith(b"/>") else 1)
                        serialized = serialized[:insert_at] + b" " + b" ".join(missing) + serialized[insert_at:]
                data = serialized
            output.writestr(info, data)

def read_editable_text(path: Path):
    raw = path.read_bytes()
    if raw.startswith(b"\xef\xbb\xbf"): encoding = "utf-8-sig"
    elif raw.startswith((b"\xff\xfe", b"\xfe\xff")): encoding = "utf-16"
    else:
        try: raw.decode("utf-8"); encoding = "utf-8"
        except UnicodeDecodeError: encoding = "cp1251"
    return raw.decode(encoding), encoding

def is_plain_text_file(path: Path):
    """Format-independent fallback for user supplied text and source files."""
    try:
        with path.open("rb") as stream: sample = stream.read(8192)
        if not sample: return True
        if sample.startswith((b"\xff\xfe", b"\xfe\xff", b"\xef\xbb\xbf")): return True
        if b"\0" in sample: return False
        try: decoded = sample.decode("utf-8")
        except UnicodeDecodeError: decoded = sample.decode("cp1251")
        visible = sum(char.isprintable() or char in "\r\n\t" for char in decoded)
        return visible / max(1, len(decoded)) >= 0.9
    except OSError: return False

def extract_text(path: Path) -> str:
    ext = path.suffix.lower()
    try:
        if ext in IMAGE_EXTS: return ""
        if ext in {".xlsx", ".xlsm", ".xls", ".xlsb"}: return excel_workbook_text(path)
        if ext in {".docx", ".pptx", ".odt", ".ods", ".odp"}:
            chunks = []
            with zipfile.ZipFile(path) as archive:
                names = archive.namelist()
                if ext == ".docx": names = [n for n in names if re.fullmatch(r"word/(document|header\d+|footer\d+|footnotes|endnotes)\.xml", n)]
                elif ext == ".pptx": names = [n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
                else: names = [n for n in names if re.fullmatch(r"content\.xml", n)]
                for name in names[:300]:
                    chunks.append(xml_text(archive.read(name)))
            return "\n".join(chunks)[:MAX_TEXT]
        if ext == ".pdf":
            try:
                from pypdf import PdfReader  # optional, installed by requirements.txt
                return "\n".join((page.extract_text() or "") for page in PdfReader(str(path)).pages[:100])[:MAX_TEXT]
            except ImportError:
                return "[Для извлечения текста из PDF установите компонент pypdf из папки приложения.]"
        raw = path.read_text(encoding="utf-8", errors="replace")
        if ext in {".html", ".htm"}: raw = clean_html(raw)
        elif ext == ".rtf": raw = re.sub(r"\\[a-z]+-?\d* ?|[{}]", " ", raw)
        return raw[:MAX_TEXT]
    except ImportError:
        return "[Для работы с Excel установите компоненты командой: python -m pip install -r requirements.txt]"
    except (OSError, ValueError, zipfile.BadZipFile, KeyError, RuntimeError):
        return ""

class Index:
    def __init__(self, database_path: Path | None = None):
        self.db = sqlite3.connect(database_path or app_data() / "files.sqlite3", check_same_thread=False)
        self.db.create_function("CASEFOLD", 1, search_fold)
        self.lock = threading.Lock()
        with self.db:
            self.db.execute("CREATE TABLE IF NOT EXISTS files(path TEXT PRIMARY KEY, name TEXT, ext TEXT, size INTEGER, mtime REAL, body TEXT)")

    def scan(self, folders: list[str], progress, cancel_event=None, progress_interval=250):
        found = 0
        visited = 0
        cancelled = False
        for folder in folders:
            if cancel_event is not None and cancel_event.is_set():
                cancelled = True
                break
            base = Path(folder)
            if not base.is_dir(): continue
            for root, dirs, files in os.walk(base):
                if cancel_event is not None and cancel_event.is_set():
                    cancelled = True
                    break
                skip_dirs = {"$recycle.bin", "system volume information", ".git", "node_modules", "__pycache__",
                             "windows", "program files", "program files (x86)", "programdata"}
                dirs[:] = [d for d in dirs if d.casefold() not in skip_dirs]
                for filename in files:
                    if cancel_event is not None and cancel_event.is_set():
                        cancelled = True
                        break
                    visited += 1
                    path = Path(root) / filename
                    try:
                        st = path.stat()
                        p = str(path.resolve())
                        with self.lock:
                            row = self.db.execute("SELECT size,mtime FROM files WHERE path=?", (p,)).fetchone()
                        if row == (st.st_size, st.st_mtime):
                            if visited % progress_interval == 0:
                                progress(f"Проверено файлов: {visited}; обновлено: {found}")
                            continue
                        # Keep metadata for every filename; avoid reading very large
                        # contents into the index or model context.
                        body = extract_text(path) if st.st_size <= 100_000_000 and path.suffix.lower() in SUPPORTED else ""
                        with self.lock, self.db:
                            self.db.execute("INSERT OR REPLACE INTO files VALUES(?,?,?,?,?,?)", (p, path.name, path.suffix.lower(), st.st_size, st.st_mtime, body))
                        found += 1
                        if visited % progress_interval == 0:
                            progress(f"Проверено файлов: {visited}; обновлено: {found}")
                    except (OSError, PermissionError): continue
            if cancelled: break
        state = "остановлено" if cancelled else "завершено"
        progress(f"Сканирование {state}. Проверено файлов: {visited}; обновлено: {found}")
        return {"visited": visited, "updated": found, "cancelled": cancelled}

    @staticmethod
    def _root_scope_sql(roots):
        if roots is None: return "", []
        clauses = []; params = []
        for raw_root in roots:
            try: root = search_fold(str(Path(raw_root).expanduser().resolve()).rstrip("\\/"))
            except (OSError, RuntimeError, TypeError, ValueError): continue
            prefix = root + os.sep
            clauses.append("(CASEFOLD(path)=? OR substr(CASEFOLD(path),1,?)=?)")
            params.extend((root, len(prefix), prefix))
        return (" AND (" + " OR ".join(clauses) + ")", params) if clauses else (" AND 0", [])

    @staticmethod
    def path_is_within_roots(path: str | Path, roots: list[str] | None) -> bool:
        if roots is None: return True
        try: candidate = Path(path).expanduser().resolve()
        except (OSError, RuntimeError, TypeError, ValueError): return False
        for raw_root in roots:
            try:
                root = Path(raw_root).expanduser().resolve()
                if candidate == root or root in candidate.parents: return True
            except (OSError, RuntimeError, TypeError, ValueError): continue
        return False

    def search(self, query: str, limit=300, roots=None):
        root_sql, root_args = self._root_scope_sql(roots)
        with self.lock:
            if not query.strip():
                rows = self.db.execute("SELECT path,name,ext,size,mtime,body FROM files WHERE 1=1" + root_sql + " ORDER BY mtime DESC LIMIT ?", (*root_args, limit)).fetchall()
            else:
                words = [w.strip() for w in query.split() if len(w.strip()) > 1][:8]
                clauses = " AND ".join(["(CASEFOLD(name) LIKE ? OR CASEFOLD(body) LIKE ? OR CASEFOLD(path) LIKE ?)"] * len(words))
                args = [v for word in words for v in (f"%{search_fold(word)}%", f"%{search_fold(word)}%", f"%{search_fold(word)}%")]
                rows = self.db.execute(f"SELECT path,name,ext,size,mtime,body FROM files WHERE {clauses}" + root_sql + " ORDER BY mtime DESC LIMIT ?", (*args, *root_args, limit)).fetchall() if words else []
        return rows

    def find_relevant(self, terms: list[str], limit=10, roots=None):
        if not terms: return []
        terms = list(dict.fromkeys(search_word_stem(term) for term in terms))[:12]
        # Match any query term; rank the results by how many terms and where they match.
        clauses = " OR ".join(["(CASEFOLD(name) LIKE ? OR CASEFOLD(body) LIKE ? OR CASEFOLD(path) LIKE ?)"] * len(terms))
        args = [value for term in terms for value in (f"%{term}%", f"%{term}%", f"%{term}%")]
        root_sql, root_args = self._root_scope_sql(roots)
        with self.lock:
            rows = self.db.execute(f"SELECT path,name,ext,size,mtime,body FROM files WHERE ({clauses})" + root_sql + " LIMIT 10000", (*args, *root_args)).fetchall()
        ranked = []
        for row in rows:
            path, name, ext, size, mtime, body = row
            filename = search_fold(name); full_path = search_fold(path); content = search_fold(body)
            score = 0
            for term in terms:
                if term in filename: score += 12
                elif term in full_path: score += 5
                elif term in content: score += 2
                else:
                    # Small edit-distance tolerance helps with typos such as мотопохожу.
                    tokens = re.findall(r"[\w.-]+", filename + " " + content[:20000], flags=re.UNICODE)
                    if any(len(token) >= 5 and difflib.SequenceMatcher(None, term, token).ratio() >= 0.78 for token in tokens):
                        score += 1
            if score: ranked.append((score, mtime, row))
        ranked.sort(key=lambda item: (item[0], item[1]), reverse=True)
        return [item[2] for item in ranked[:limit]]

    def semantic_candidates(self, terms: list[str], limit=60, roots=None):
        """Return a bounded lexical candidate pool for a local model to understand and rank."""
        root_sql, root_args = self._root_scope_sql(roots)
        terms = list(dict.fromkeys(search_word_stem(term) for term in (terms or [])))[:12]
        with self.lock:
            if terms:
                clauses = " OR ".join(["(CASEFOLD(name) LIKE ? OR CASEFOLD(body) LIKE ? OR CASEFOLD(path) LIKE ?)"] * len(terms))
                args = [value for term in terms for value in (f"%{term}%", f"%{term}%", f"%{term}%")]
                rows = self.db.execute(f"SELECT path,name,ext,size,mtime,body FROM files WHERE ({clauses})" + root_sql + " ORDER BY mtime DESC LIMIT ?", (*args, *root_args, limit)).fetchall()
            else:
                rows = []
            # Semantic descriptions often use different vocabulary from the user's query.
            # Fill the bounded pool with recent indexed documents from the same selected roots.
            if len(rows) < limit:
                seen = {row[0] for row in rows}
                extra = self.db.execute("SELECT path,name,ext,size,mtime,body FROM files WHERE 1=1" + root_sql + " ORDER BY mtime DESC LIMIT ?", (*root_args, limit * 4)).fetchall()
                rows.extend(row for row in extra if row[0] not in seen and len(rows) < limit)
        return rows

    def counts(self, roots=None):
        root_sql, root_args = self._root_scope_sql(roots)
        with self.lock:
            return self.db.execute("SELECT COUNT(*), COALESCE(SUM(size),0) FROM files WHERE 1=1" + root_sql, root_args).fetchone()

    def refresh_path(self, path: Path):
        st = path.stat(); p = str(path.resolve())
        body = extract_text(path) if path.suffix.lower() in SUPPORTED else ""
        with self.lock, self.db:
            self.db.execute("INSERT OR REPLACE INTO files VALUES(?,?,?,?,?,?)", (p, path.name, path.suffix.lower(), st.st_size, st.st_mtime, body))

    def relocate(self, old: Path, new: Path):
        st = new.stat(); p = str(new.resolve())
        body = extract_text(new) if new.suffix.lower() in SUPPORTED else ""
        with self.lock, self.db:
            cursor = self.db.execute("UPDATE files SET path=?,name=?,ext=?,size=?,mtime=?,body=? WHERE path=?", (p, new.name, new.suffix.lower(), st.st_size, st.st_mtime, body, str(old.resolve())))
            if cursor.rowcount == 0:
                self.db.execute("INSERT OR REPLACE INTO files VALUES(?,?,?,?,?,?)", (p, new.name, new.suffix.lower(), st.st_size, st.st_mtime, body))

def search_fold(value):
    return str(value or "").casefold().replace("ё", "е")

def search_word_stem(value):
    """Apply a small suffix stemmer so Russian case endings still match file content."""
    word = search_fold(value)
    for suffix in ("иями", "ями", "ами", "ого", "его", "ыми", "ими", "ому", "ему", "иях", "ах", "ях", "ов", "ев", "ей", "ам", "ям", "ом", "ем", "ой", "ый", "ий", "ые", "ие", "ая", "яя", "ое", "ее", "ую", "юю", "а", "я", "ы", "и", "у", "ю", "е", "о"):
        if word.endswith(suffix) and len(word) - len(suffix) >= 4:
            return word[:-len(suffix)]
    return word
