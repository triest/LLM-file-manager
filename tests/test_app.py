import json
import logging
import tempfile
import threading
import time
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

import app
import file_data


class TextAndSearchTests(unittest.TestCase):
    def test_json_state_write_replaces_file_atomically_and_preserves_unicode(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "state.json"
            path.write_text('{"old": true}', encoding="utf-8")
            file_data.write_json_atomic(path, {"ответ": "готово"})
            self.assertEqual(json.loads(path.read_text(encoding="utf-8")), {"ответ": "готово"})
            self.assertEqual(list(Path(directory).iterdir()), [path])

    def test_json_state_replace_failure_keeps_previous_file_and_cleans_temp(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "state.json"
            path.write_text('{"old": true}', encoding="utf-8")
            with patch.object(file_data.os, "replace", side_effect=OSError("replace failed")):
                with self.assertRaisesRegex(OSError, "replace failed"):
                    file_data.write_json_atomic(path, {"new": True})
            self.assertEqual(json.loads(path.read_text(encoding="utf-8")), {"old": True})
            self.assertEqual(list(Path(directory).iterdir()), [path])

    def test_default_model_directory_is_n_drive(self):
        self.assertEqual(str(app.DEFAULT_MODELS_DIR), "N:\\LLM-Models")

    def test_keyboard_layout_search_keeps_subject_terms(self):
        self.assertEqual(app.extract_file_search_query("Yfqlb nfv afqk c rjynhfrnfvb"), ["контрактами"])

    def test_keyboard_layout_search_preserves_literal_filename(self):
        terms = app.extract_file_search_query("Yfqlb nfv afqk contract-sample")
        self.assertIn("contract-sample", terms)

    def test_presentation_request_is_routed_to_local_file_search(self):
        terms = app.extract_file_search_query("Найди презентацию по мотопоходу")
        self.assertIn("мотопоходу", terms)
        self.assertIn("презентацию", terms)

    def test_motopohozh_request_is_understood_as_local_file_search(self):
        terms = app.extract_file_search_query("Найди презентацию по мотопохожу")
        self.assertIn("мотопохожу", terms)

    def test_find_request_does_not_need_known_file_type_or_filename(self):
        terms = app.extract_file_search_query("Найди фотографии какого-то договора")
        self.assertIn("фотографии", terms)
        self.assertIn("договора", terms)

    def test_local_drive_discovery_includes_removable_and_excludes_network_drives(self):
        class FakeKernel32:
            def GetLogicalDrives(self): return (1 << 2) | (1 << 3) | (1 << 4)
            def GetDriveTypeW(self, root): return {"C:\\": 3, "D:\\": 4, "E:\\": 2}[root]
        self.assertEqual(app.local_drive_roots(FakeKernel32()), ["C:\\", "E:\\"])

    def test_scan_prioritizes_working_folder_inside_selected_drive_without_dropping_drive(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory) / "drive"; root.mkdir()
            working = root / "Dropbox"; working.mkdir()
            other = Path(directory) / "other"; other.mkdir()
            roots = [str(root), str(other)]
            ordered = app.prioritize_scan_folders(roots, str(working))
            self.assertEqual(ordered, [str(working.resolve()), *roots])
            self.assertEqual(app.prioritize_scan_folders(roots, str(other)), roots)

    def test_index_search_and_relevant_results_are_limited_to_selected_roots(self):
        with tempfile.TemporaryDirectory() as directory:
            parent = Path(directory)
            selected = parent / "selected"
            sibling = parent / "selected-archive"
            selected.mkdir(); sibling.mkdir()
            selected_file = selected / "materials.txt"
            sibling_file = sibling / "old-materials.txt"
            selected_file.write_text("Презентация о мотопоходе", encoding="utf-8")
            sibling_file.write_text("Презентация о мотопоходе", encoding="utf-8")
            data = parent / "appdata"; data.mkdir()
            with patch.object(app, "app_data", return_value=data):
                index = app.Index()
                try:
                    index.scan([str(selected), str(sibling)], lambda _message: None)
                    relevant = index.find_relevant(["мотопоходу"], roots=[str(selected)])
                    rows = index.search("мотопоход", roots=[str(selected)])
                    count, _size = index.counts(roots=[str(selected)])
                    self.assertEqual([row[0] for row in relevant], [str(selected_file.resolve())])
                    self.assertEqual([row[0] for row in rows], [str(selected_file.resolve())])
                    self.assertEqual(count, 1)
                    self.assertFalse(app.Index.path_is_within_roots(sibling_file, [str(selected)]))
                finally:
                    index.db.close()

    def test_relevant_search_ranks_semantic_partial_and_typo_matches(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory) / "Dropbox"; root.mkdir()
            exact = root / "Презентация мотопоход.pptx"; exact.write_text("общие слайды", encoding="utf-8")
            about = root / "Путешествие.pptx"; about.write_text("Рассказ и фото из мотопохода", encoding="utf-8")
            data = Path(directory) / "appdata"; data.mkdir()
            with patch.object(app, "app_data", return_value=data):
                index = app.Index()
                try:
                    index.scan([str(root)], lambda _message: None)
                    rows = index.find_relevant(["презентацию", "мотопохожу"], roots=[str(root)])
                    self.assertEqual(rows[0][0], str(exact.resolve()))
                    # The typo itself need not make a lexical candidate; the semantic pool
                    # also includes a bounded set of recent documents from the selected root.
                    if str(about.resolve()) not in [row[0] for row in rows]:
                        rows = index.semantic_candidates(["презентацию", "мотопохожу"], roots=[str(root)])
                        self.assertIn(str(about.resolve()), [row[0] for row in rows])
                finally:
                    index.db.close()

    def test_semantic_candidate_search_is_bounded_and_root_scoped(self):
        with tempfile.TemporaryDirectory() as directory:
            parent = Path(directory); selected = parent / "Dropbox"; sibling = parent / "Dropbox-old"
            selected.mkdir(); sibling.mkdir()
            (selected / "slides.pptx").write_text("путешествие", encoding="utf-8")
            (sibling / "slides-old.pptx").write_text("путешествие", encoding="utf-8")
            data = parent / "appdata"; data.mkdir()
            with patch.object(app, "app_data", return_value=data):
                index = app.Index()
                try:
                    index.scan([str(selected), str(sibling)], lambda _message: None)
                    rows = index.semantic_candidates(["путешествие"], roots=[str(selected)])
                    self.assertEqual([row[1] for row in rows], ["slides.pptx"])
                finally:
                    index.db.close()

    def test_semantic_candidate_pool_includes_unmatched_files_for_topic_search(self):
        with tempfile.TemporaryDirectory() as directory:
            parent = Path(directory); selected = parent / "Dropbox"; selected.mkdir()
            target = selected / "IMG_1032.jpg"; target.write_text("Изображение", encoding="utf-8")
            unrelated = selected / "readme.txt"; unrelated.write_text("прочее", encoding="utf-8")
            data = parent / "appdata"; data.mkdir()
            with patch.object(app, "app_data", return_value=data):
                index = app.Index()
                try:
                    index.scan([str(selected)], lambda _message: None)
                    rows = index.semantic_candidates(["фотографии", "договора"], roots=[str(selected)])
                    self.assertIn(str(target.resolve()), [row[0] for row in rows])
                finally:
                    index.db.close()

    def test_text_extractors_handle_html_and_bad_office_archives(self):
        with tempfile.TemporaryDirectory() as directory:
            html = Path(directory) / "page.html"
            html.write_text("<title>Index</title><p>Привет &amp; мир</p>", encoding="utf-8")
            self.assertIn("Привет & мир", app.extract_text(html))
            broken = Path(directory) / "broken.docx"
            broken.write_text("not a zip", encoding="utf-8")
            self.assertEqual(app.extract_text(broken), "")

    def test_index_scans_selected_roots_and_finds_russian_terms(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory) / "selected"
            root.mkdir()
            (root / "контракт.txt").write_text("Договор поставки и сроки оплаты", encoding="utf-8")
            hidden = root / ".git"
            hidden.mkdir()
            (hidden / "secret.txt").write_text("Не индексировать", encoding="utf-8")
            data = Path(directory) / "data"
            data.mkdir()
            with patch.object(app, "app_data", return_value=data):
                index = app.Index()
                try:
                    progress = []
                    index.scan([str(root)], progress.append)
                    rows = index.find_relevant(["контрактами"])
                    self.assertEqual(len(rows), 1)
                    self.assertIn("контракт.txt", rows[0][1])
                    self.assertEqual(index.counts()[0], 1)
                    self.assertTrue(progress[-1].startswith("Сканирование завершено"))
                finally:
                    index.db.close()

    def test_index_reports_progress_for_unchanged_files(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory) / "selected"; root.mkdir()
            (root / "one.txt").write_text("hello", encoding="utf-8")
            data = Path(directory) / "data"; data.mkdir()
            with patch.object(app, "app_data", return_value=data):
                index = app.Index()
                try:
                    index.scan([str(root)], lambda _message: None)
                    progress = []
                    result = index.scan([str(root)], progress.append, progress_interval=1)
                    self.assertEqual(result, {"visited": 1, "updated": 0, "cancelled": False})
                    self.assertIn("Проверено файлов: 1", progress[0])
                    self.assertIn("завершено", progress[-1])
                finally:
                    index.db.close()

    def test_index_scan_can_be_cancelled_between_files(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory) / "selected"; root.mkdir()
            for name in ("one.txt", "two.txt", "three.txt"):
                (root / name).write_text(name, encoding="utf-8")
            data = Path(directory) / "data"; data.mkdir()
            with patch.object(app, "app_data", return_value=data):
                index = app.Index(); cancel = threading.Event(); progress = []
                try:
                    def report(message):
                        progress.append(message)
                        if message.startswith("Проверено файлов: 1"):
                            cancel.set()
                    result = index.scan([str(root)], report, cancel, progress_interval=1)
                    self.assertTrue(result["cancelled"])
                    self.assertEqual(result["visited"], 1)
                    self.assertTrue(progress[-1].startswith("Сканирование остановлено"))
                    self.assertEqual(index.counts()[0], 1)
                finally:
                    index.db.close()

    def test_large_files_keep_searchable_name_without_reading_content(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory) / "selected"
            root.mkdir()
            large = root / "presentation-mototour.txt"
            with large.open("wb") as stream:
                stream.truncate(100_000_001)
            data = Path(directory) / "data"
            data.mkdir()
            with patch.object(app, "app_data", return_value=data):
                index = app.Index()
                try:
                    index.scan([str(root)], lambda _message: None)
                    rows = index.search("presentation-mototour", roots=[str(root)])
                    self.assertEqual(len(rows), 1)
                    self.assertEqual(rows[0][5], "")
                finally:
                    index.db.close()

    def test_model_manifest_and_direct_gguf_discovery(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            manifest_path = root / "manifests" / "registry.ollama.ai" / "library" / "qwen2.5" / "7b"
            manifest_path.parent.mkdir(parents=True)
            blob = root / "blobs" / ("sha256-" + "a" * 64)
            blob.parent.mkdir()
            blob.write_bytes(b"gguf")
            manifest_path.write_text(json.dumps({"layers": [{"mediaType": "application/vnd.ollama.image.model", "digest": "sha256:" + "a" * 64}]}), encoding="utf-8")
            direct = root / "coder.gguf"
            direct.write_bytes(b"gguf")
            found = app.discover_model_files(root)
            self.assertEqual(found["qwen2.5:7b"], blob.resolve())
            self.assertEqual(found["coder"], direct.resolve())

    def test_multimodal_projector_is_not_listed_as_a_chat_model(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            model = root / "Qwen3.5-9B-Q4_K_M.gguf"
            projector = root / "mmproj-Qwen3.5-9B-bf16.gguf"
            model.write_bytes(b"model")
            projector.write_bytes(b"projector")
            self.assertEqual(app.discover_model_files(root), {"Qwen3.5-9B-Q4_K_M": model.resolve()})
            self.assertEqual(app.discover_model_files(projector), {})
            with patch.object(app, "_require_n_drive_model_path", side_effect=lambda path, *_args: Path(path).resolve()):
                with self.assertRaisesRegex(ValueError, "не может быть выбра.*самостоятельная модель"):
                    app.resolve_model_path(str(root), str(projector))

    def test_multimodal_projector_prefers_bf16_and_reports_missing(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            model = root / "Qwen3.5.gguf"
            model.write_bytes(b"model")
            f16 = root / "mmproj-Qwen3.5-f16.gguf"
            bf16 = root / "mmproj-Qwen3.5-bf16.gguf"
            f16.write_bytes(b"f16")
            bf16.write_bytes(b"bf16")
            with patch.object(app, "_require_n_drive_model_path", side_effect=lambda path, *_args: Path(path).resolve()):
                self.assertEqual(app.resolve_multimodal_projector(model), bf16.resolve())
                empty_root = root / "without-projector"
                empty_root.mkdir()
                missing_model = empty_root / "Qwen3.5.gguf"
                missing_model.write_bytes(b"model")
                with self.assertRaisesRegex(RuntimeError, "vision projector"):
                    app.resolve_multimodal_projector(missing_model)

    def test_split_gguf_is_listed_once_by_model_name(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            first = root / "Qwen4-35B-A3B-UD-IQ3_XXS-00001-of-00002.gguf"
            second = root / "Qwen4-35B-A3B-UD-IQ3_XXS-00002-of-00002.gguf"
            browser_stub = root / "gemma4-Q4_K_M.browser.part.gguf"
            incomplete = root / "unfinished.gguf.part"
            first.write_bytes(b"first shard")
            second.write_bytes(b"second shard")
            browser_stub.write_bytes(b"partial")
            incomplete.write_bytes(b"partial")
            found = app.discover_model_files(root)
            self.assertEqual(found, {"Qwen4-35B-A3B-UD-IQ3_XXS": first.resolve()})
            self.assertEqual(app.discover_model_files(second), {})
            self.assertIsNone(app.gguf_model_entry(browser_stub))
            self.assertIsNone(app.gguf_model_entry(incomplete))

    def test_duplicate_model_label_prefers_shallower_copy(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            label = "Qwen4-35B-A3B-VAL-APEX-NanoPlus-V3"
            direct = root / label / f"{label}-00001-of-00002.gguf"
            nested = root / "Qwen" / label / f"{label}-00001-of-00002.gguf"
            direct.parent.mkdir(parents=True); nested.parent.mkdir(parents=True)
            direct.write_bytes(b"nearest model copy")
            nested.write_bytes(b"nested model copy")
            found = app.discover_model_files(root)
            self.assertEqual(found[label], direct.resolve())

    def test_model_discovery_stays_inside_selected_model_folder(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            app_home = root / "home"
            downloads = root / "LM-Models"
            downloads.mkdir()
            model = downloads / "coder.gguf"
            model.write_bytes(b"gguf")
            settings = app_home / ".lmstudio" / "settings.json"
            settings.parent.mkdir(parents=True)
            settings.write_text(json.dumps({"downloadsFolder": str(downloads)}), encoding="utf-8")
            with patch.object(app.Path, "home", return_value=app_home):
                found = app.discover_model_files(root / "selected-models")
            self.assertEqual(found, {})

    def test_model_paths_are_restricted_to_n_drive(self):
        with tempfile.TemporaryDirectory() as directory:
            external_model = Path(directory) / "external.gguf"
            external_model.write_bytes(b"not a real model")
            with self.assertRaisesRegex(ValueError, "диске N:"):
                app.resolve_model_path(directory, "external")
            with self.assertRaisesRegex(ValueError, "Файл GGUF-модели"):
                app.resolve_model_path(r"N:\LLM-Models", str(external_model))
        accepted = app._require_n_drive_model_path(r"N:\LLM-Models")
        self.assertEqual(accepted.drive.upper(), "N:")


class ContextTests(unittest.TestCase):
    def test_image_generation_request_detection_is_explicit(self):
        self.assertTrue(app.is_image_generation_request("Сгенерируй изображение: лунный город"))
        self.assertTrue(app.is_image_generation_request("Нарисуй портрет в стиле акварели"))
        self.assertFalse(app.is_image_generation_request("Как нарисовать портрет?"))

    def test_image_generation_uses_local_comfy_api_and_selected_checkpoint(self):
        class Response:
            def __init__(self, payload): self.payload = payload
            def __enter__(self): return self
            def __exit__(self, *_args): pass
            def read(self): return self.payload
        replies = [
            Response(json.dumps({"CheckpointLoaderSimple": {"input": {"required": {"ckpt_name": [["chatrxl-uncensored-fp16.safetensors"]]}}}}).encode()),
            Response(b'{"prompt_id":"job-1"}'),
            Response(json.dumps({"job-1": {"outputs": {"7": {"images": [{"filename": "result.png", "type": "output"}]}}}}).encode()),
            Response(bytes([137]) + b"PNG\r\n\x1a\nimage"),
        ]
        with patch.object(app.urllib.request, "urlopen", side_effect=replies) as open_url, patch.object(app.time, "sleep"):
            image = app.comfy_generate_checkpoint_image("a quiet forest", base_url="http://127.0.0.1:8188", timeout=3)
        self.assertTrue(image.startswith(bytes([137]) + b"PNG"))
        body = json.loads(open_url.call_args_list[1].args[0].data)
        self.assertEqual(body["prompt"]["1"]["inputs"]["ckpt_name"], "chatrxl-uncensored-fp16.safetensors")
        self.assertEqual(body["prompt"]["2"]["inputs"]["text"], "a quiet forest")

    def test_image_generation_discovers_comfy_desktop_on_port_8000(self):
        class Response:
            def __init__(self, payload): self.payload = payload
            def __enter__(self): return self
            def __exit__(self, *_args): pass
            def read(self): return self.payload
        replies = [
            Response(json.dumps({"CheckpointLoaderSimple": {"input": {"required": {"ckpt_name": [["desktop.safetensors"]]}}}}).encode()),
            Response(b'{"prompt_id":"desktop-job"}'),
            Response(json.dumps({"desktop-job": {"outputs": {"7": {"images": [{"filename": "desktop.png", "type": "output"}]}}}}).encode()),
            Response(b"desktop-png"),
        ]
        with patch.object(app.urllib.request, "urlopen", side_effect=replies) as open_url, patch.object(app.time, "sleep"):
            image = app.comfy_generate_checkpoint_image("desktop test", timeout=3)
        self.assertEqual(image, b"desktop-png")
        self.assertTrue(open_url.call_args_list[0].args[0].startswith("http://127.0.0.1:8000/"))

    def test_image_generation_rejects_non_loopback_server(self):
        with self.assertRaisesRegex(ValueError, "только через локальный ComfyUI"):
            app.comfy_generate_checkpoint_image("prompt", base_url="https://example.com")

    def test_goal_mode_is_task_agnostic_and_tracks_verifiable_progress(self):
        instructions = app.goal_mode_instructions("Отладить программу")
        self.assertIn("Цель пользователя: Отладить программу", instructions)
        self.assertIn("статус цели", instructions)
        self.assertIn("проверяемого результата", instructions)
        self.assertIn("не имеет доступа к файловой системе", instructions)

    def test_goal_mode_asks_for_goal_when_empty(self):
        self.assertIn("сформулировать желаемый результат", app.goal_mode_instructions())

    def test_compaction_drops_old_runtime_errors_and_keeps_latest_request(self):
        messages = [
            {"role": "system", "content": "rules"},
            {"role": "user", "content": "old question " * 40},
            {"role": "assistant", "content": "Ошибка локальной модели: secret"},
            {"role": "user", "content": "current attachment content"},
        ]
        compacted, original, sent = app.compact_chat_messages(messages, max_chars=120)
        self.assertEqual(compacted[-1]["content"], "current attachment content")
        self.assertNotIn("secret", str(compacted))
        self.assertEqual(original, len("rules") + len("old question " * 40) + len("current attachment content"))
        self.assertLessEqual(sent, 120)

    def test_compaction_explains_overflow_without_truncating_current_message(self):
        current = "x" * 30
        with self.assertRaisesRegex(ValueError, "безопасного лимита"):
            app.compact_chat_messages([{"role": "user", "content": current}], max_chars=20)

    def test_extract_json_object_accepts_model_preface_and_markdown_fence(self):
        value = app.extract_json_object('Вызову инструмент по вашему запросу:\n```json\n{"mcp_call":{"server":"local","tool":"read_text_file","arguments":{"path":"README.md"}}}\n```')
        self.assertEqual(value, {"mcp_call": {"server": "local", "tool": "read_text_file", "arguments": {"path": "README.md"}}})

    def test_extract_json_array_accepts_qwen_search_reply_with_preface(self):
        value = app.extract_json_array('Результаты поиска:\n```json\n[{"id":1,"reason":"про мотопоход"}]\n```')
        self.assertEqual(value, [{"id": 1, "reason": "про мотопоход"}])

    def test_reasoning_markers_are_separated_from_final_answer(self):
        final, reasoning = app.split_model_reasoning("размышление [End thinking] готовый ответ")
        self.assertEqual(reasoning, "размышление")
        self.assertEqual(final, "готовый ответ")
        final, reasoning = app.split_model_reasoning("Thinking Process: private analysis\n</think>\n\n4")
        self.assertEqual(reasoning, "Thinking Process: private analysis")
        self.assertEqual(final, "4")
        final, reasoning = app.split_model_reasoning("The user asks in Russian. We should calculate 2 + 2. Answer: 4.4")
        self.assertEqual(reasoning, "The user asks in Russian. We should calculate 2 + 2.")
        self.assertEqual(final, "4.4")
        final, reasoning = app.split_model_reasoning("Answer: 42")
        self.assertEqual(final, "42")
        self.assertEqual(reasoning, "")
        self.assertEqual(app.split_model_reasoning("<channel|>BLUE7"), ("BLUE7", ""))
        qwen4 = ("The user asks to respond exactly READY. The system prompt says don't restate the request. "
                 "So answer: READY. The user asked for READY. So answer: READY.READY")
        final, reasoning = app.split_model_reasoning(qwen4)
        self.assertIn("The user asks", reasoning)
        self.assertEqual(final, "READY")

    def test_unmarked_qwen4_russian_monologue_is_not_shown_as_final_answer(self):
        response = (
            "Пользователь просит найти презентацию по мотопоходу. У меня нет прямого доступа к диску. "
            "Нужно честно сказать, что я не могу выполнить поиск по диску и предложить варианты.\n\n"
            "Отвечу на русском, кратко, предложу варианты.\n\n"
            "Стоит уточнить: у меня нет инструмента поиска. Значит, нужно попросить список файлов или путь."
        )
        final, reasoning = app.split_model_reasoning(response, "Найди презентацию по мотопоходу")
        self.assertEqual(final, "")
        self.assertEqual(reasoning, response)

    def test_saved_chat_reasoning_migration_is_safe_and_idempotent(self):
        legacy = (
            "The user asks in Russian. I should respond briefly.\n\nAnswer: 4"
        )
        history = [
            {"role": "user", "content": "Сколько будет 2+2?"},
            {"role": "assistant", "content": legacy},
            {"role": "assistant", "content": "Нашёл файлы в проиндексированных папках: x.txt", "kind": "result"},
            {"role": "assistant", "content": "Here is the report.\n\nAnswer: the key finding is 42."},
        ]
        changed, replacements = app.migrate_saved_chat_reasoning(history)
        self.assertTrue(changed)
        self.assertEqual(history[1]["content"], "4")
        self.assertIn("The user asks", history[1]["reasoning"])
        self.assertEqual(replacements[legacy], "4")
        self.assertEqual(history[2]["content"], "Нашёл файлы в проиндексированных папках: x.txt")
        self.assertNotIn("reasoning", history[3])
        self.assertEqual(history[3]["content"], "Here is the report.\n\nAnswer: the key finding is 42.")
        changed_again, _replacements = app.migrate_saved_chat_reasoning(history)
        self.assertFalse(changed_again)

    def test_qwen4_plain_exact_reply_announcement_separates_monologue(self):
        response = ("The user asks for an exact token. I should follow the request.\n\n"
                    "I'll respond with exactly that string.QWEN4_CUDA_OK")
        final, reasoning = app.split_model_reasoning(response)
        self.assertEqual(final, "QWEN4_CUDA_OK")
        self.assertIn("I should follow the request", reasoning)
        self.assertEqual(app.split_model_reasoning("I'll respond with exactly that string."),
                         ("I'll respond with exactly that string.", ""))

    def test_qwen4_repeated_exact_user_token_is_split_only_with_self_analysis(self):
        response = ('The user\'s message is "QWEN4_CUDA_OK". The system prompt says answer exactly.\n\n'
                    'So I should respond with "QWEN4_CUDA_OK". Wait, the instruction is harmless.\n\n'
                    "That's fine, harmless.QWEN4_CUDA_OK")
        final, reasoning = app.split_model_reasoning(response, "QWEN4_CUDA_OK")
        self.assertEqual(final, "QWEN4_CUDA_OK")
        self.assertIn("The user's message", reasoning)
        ordinary = "The token QWEN4_CUDA_OK is useful. QWEN4_CUDA_OK"
        self.assertEqual(app.split_model_reasoning(ordinary, "QWEN4_CUDA_OK"), (ordinary, ""))

    def test_integer_only_request_collapses_qwen_repeated_numeric_suffix(self):
        response = "17 × 23 = 391.391"
        self.assertEqual(
            app.split_model_reasoning(response, "Вычисли 17 × 23. Выведи одно целое число."),
            ("391", ""),
        )
        self.assertEqual(app.split_model_reasoning("1.5", "Ответь десятичным числом."), ("1.5", ""))
        self.assertEqual(app.split_model_reasoning("1.1", "Ответь целым числом."), ("1", ""))

    def test_chat_message_kind_distinguishes_answers_from_app_messages(self):
        self.assertEqual(app.chat_message_kind({"role": "assistant", "content": "READY"}), "answer")
        self.assertEqual(app.chat_message_kind({"role": "assistant", "content": "Ошибка локальной модели:\nCUDA"}), "error")
        self.assertEqual(app.chat_message_kind({"role": "assistant", "content": "Готовый файл сохранён:\nx.txt"}), "status")
        self.assertEqual(app.chat_message_kind({"role": "assistant", "content": "Нашёл файлы в проиндексированных папках"}), "result")


class DocumentEditTests(unittest.TestCase):
    def test_excel_edit_is_validated_written_and_detects_stale_preview(self):
        from openpyxl import Workbook, load_workbook

        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "source.xlsx"
            target = Path(directory) / "edited.xlsx"
            workbook = Workbook()
            workbook.active.title = "Смета"
            workbook.active["A1"] = "Старое"
            workbook.save(source)
            workbook.close()

            plan = {"operations": [{"sheet": "Смета", "cell": "A1", "value": "Новое"}]}
            validated = app.validate_excel_operations(source, plan)
            app.write_excel_operations(source, target, validated)
            result = load_workbook(target, data_only=False)
            try:
                self.assertEqual(result["Смета"]["A1"].value, "Новое")
            finally:
                result.close()

            workbook = load_workbook(source)
            workbook["Смета"]["A1"] = "Внешнее изменение"
            workbook.save(source)
            workbook.close()
            with self.assertRaisesRegex(ValueError, "изменилась после предпросмотра"):
                app.write_excel_operations(source, target, validated)

    def test_excel_rejects_duplicate_and_merged_cells(self):
        from openpyxl import Workbook

        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "source.xlsx"
            workbook = Workbook()
            workbook.active.merge_cells("A1:B1")
            workbook.save(source)
            workbook.close()
            duplicate = {"operations": [
                {"sheet": "Sheet", "cell": "C1", "value": 1},
                {"sheet": "Sheet", "cell": "c1", "value": 2},
            ]}
            with self.assertRaisesRegex(ValueError, "Повторная правка"):
                app.validate_excel_operations(source, duplicate)
            merged = {"operations": [{"sheet": "Sheet", "cell": "B1", "value": 1}]}
            with self.assertRaisesRegex(ValueError, "объединённый диапазон"):
                app.validate_excel_operations(source, merged)

    def test_docx_rewrite_preserves_other_package_parts(self):
        document_xml = (f'<w:document xmlns:w="{app.W_NS}"><w:body><w:p><w:r><w:t>До</w:t></w:r>'
                        '<w:r><w:t> правки</w:t></w:r></w:p></w:body></w:document>').encode()
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "source.docx"
            target = Path(directory) / "target.docx"
            with zipfile.ZipFile(source, "w") as archive:
                archive.writestr("word/document.xml", document_xml)
                archive.writestr("custom/data.bin", b"preserve")
            paragraphs = app.docx_paragraphs(source)
            self.assertEqual(paragraphs[0]["text"], "До правки")
            app.write_docx_edits(source, target, [{**paragraphs[0], "new_text": "После"}])
            with zipfile.ZipFile(target) as archive:
                self.assertEqual(archive.read("custom/data.bin"), b"preserve")
            self.assertEqual(app.docx_paragraphs(target)[0]["text"], "После")


class RuntimeTests(unittest.TestCase):
    def test_embedded_mcp_uses_console_python_when_app_runs_pythonw(self):
        with tempfile.TemporaryDirectory() as directory:
            runtime = Path(directory)
            (runtime / "pythonw.exe").touch()
            (runtime / "python.exe").touch()
            script = runtime / "app.py"
            script.touch()
            command = app.embedded_mcp_server_command(runtime / "pythonw.exe", script)
        self.assertEqual(command[0], str(runtime / "python.exe"))
        self.assertEqual(command[1:], [str(script), "--mcp-server"])

    def _run_fake_runtime(self, returncode=0, stdout="Проверочный ответ\nExiting...", stderr="", model_name="test-model", include_image=False, error_sink=None, context_tokens=65_536):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        model_path = Path(temp.name) / (model_name + ".gguf")
        model_path.write_bytes(b"fake model")
        multimodal_path = Path(temp.name) / "llama-cli.exe"
        image_path = Path(temp.name) / "sample.png"
        image_path.write_bytes(b"fake image")
        projector_path = Path(temp.name) / "mmproj-bf16.gguf"
        projector_path.write_bytes(b"fake projector")
        commands = []
        logs = []

        class FakeProcess:
            def __init__(self, command, **_kwargs):
                commands.append(command)
                self.returncode = returncode

            def poll(self):
                return self.returncode

            def communicate(self, **_kwargs):
                return stdout, stderr

            def kill(self):
                self.returncode = -9

            def terminate(self):
                self.returncode = -15

        run_result = __import__("subprocess").CompletedProcess([], 0, "CUDA0: NVIDIA GPU\n", "")
        app._INFERENCE_STOP.clear()
        self.addCleanup(app._INFERENCE_STOP.clear)
        messages = [{"role": "user", "content": "safe test question"}]
        if include_image:
            messages[-1]["_image_paths"] = [str(image_path)]
        with patch.object(app, "runtime_chat_executable", return_value=Path("llama-completion.exe")), \
             patch.object(app, "runtime_multimodal_executable", return_value=multimodal_path), \
             patch.object(app, "resolve_multimodal_projector", return_value=projector_path), \
             patch.object(app, "resolve_model_path", return_value=model_path), \
             patch.object(app, "read_config", return_value={"context_tokens": context_tokens}), \
             patch.object(app, "app_data", return_value=Path(temp.name) / "appdata"), \
             patch.object(app, "runtime_environment", return_value={}), \
             patch.object(app.subprocess, "run", return_value=run_result), \
             patch.object(app.subprocess, "Popen", side_effect=FakeProcess), \
             patch.object(app, "log_event", side_effect=logs.append):
            try:
                answer = app.local_chat(temp.name, model_name, messages, timeout=2)
            except RuntimeError as error:
                answer = None
                if error_sink is not None: error_sink.append(str(error))
        return answer, commands, logs

    def test_runtime_explicitly_uses_cuda_and_preserved_context_configuration(self):
        answer, commands, _logs = self._run_fake_runtime()
        self.assertEqual(answer, "Проверочный ответ")
        args = commands[0]
        self.assertEqual(args[args.index("-dev") + 1], "CUDA0")
        self.assertEqual(args[args.index("-c") + 1], "65536")
        self.assertEqual(args[args.index("--rope-scaling") + 1], "yarn")
        self.assertEqual(args[args.index("--rope-scale") + 1], "2")
        self.assertEqual(args[args.index("--yarn-orig-ctx") + 1], "32768")
        self.assertEqual(args[args.index("-ctk") + 1], "q4_0")
        self.assertEqual(args[args.index("-ctv") + 1], "q4_0")
        self.assertEqual(args[args.index("-fa") + 1], "on")

    def test_selected_model_context_caps_native_context_and_keeps_cuda(self):
        with patch.object(app, "read_gguf_metadata", return_value={"architecture": "qwen3moe", "context_length": 262_144}):
            answer, commands, logs = self._run_fake_runtime(model_name="Qwen3-Coder-30B-A3B-Q3_K_M", context_tokens=16_384)
        args = commands[0]
        self.assertEqual(answer, "Проверочный ответ")
        self.assertEqual(args[args.index("-c") + 1], "16384")
        self.assertEqual(args[args.index("-dev") + 1], "CUDA0")
        self.assertEqual(args[args.index("-ngl") + 1], "999")
        self.assertNotIn("--rope-scaling", args)
        self.assertIn("context_tokens=16384", "\n".join(logs))

    def test_invalid_context_setting_uses_default_cap(self):
        self.assertEqual(app.selected_context_limit({"context_tokens": 12_345}), app.CUDA_CONTEXT_TOKENS)
        self.assertEqual(app.selected_context_limit({"context_tokens": "8192"}), 8_192)
        self.assertEqual(app.selected_context_limit({}), app.CUDA_CONTEXT_TOKENS)

    def test_qwen4_keeps_compute_layers_on_cuda_and_streams_ple_from_cpu_buffer(self):
        answer, commands, logs = self._run_fake_runtime(model_name="Qwen4-35B-A3B-VAL-APEX-NanoPlus-V3")
        args = commands[0]
        self.assertEqual(answer, "Проверочный ответ")
        self.assertEqual(args[args.index("-dev") + 1], "CUDA0")
        self.assertEqual(args[args.index("-ngl") + 1], "999")
        self.assertEqual(args[args.index("-ot") + 1], "per_layer_token_embd=CPU")
        self.assertEqual(args[args.index("--load-mode") + 1], "mmap")
        self.assertEqual(args[args.index("--lazy-mode") + 1], "on")
        self.assertEqual(args[args.index("--reasoning") + 1], "off")
        self.assertEqual(args[args.index("--reasoning-budget") + 1], "0")
        self.assertEqual(args[args.index("--reasoning-format") + 1], "deepseek")
        self.assertIn("--jinja", args)
        self.assertNotIn("--rope-scaling", args)
        self.assertIn("rope_scaling=native", "\n".join(logs))

    def test_gemma4_uses_jinja_template_and_native_rope(self):
        answer, commands, logs = self._run_fake_runtime(model_name="gemma4-12b-coder-Q4_K_M")
        args = commands[0]
        self.assertEqual(answer, "Проверочный ответ")
        self.assertIn("--jinja", args)
        self.assertNotIn("--rope-scaling", args)
        self.assertIn("rope_scaling=native", "\n".join(logs))

    def test_qwen35_uses_jinja_template_and_native_rope(self):
        metadata = {"architecture": "qwen35", "context_length": 262_144}
        with patch.object(app, "read_gguf_metadata", return_value=metadata):
            answer, commands, logs = self._run_fake_runtime(model_name="Qwen3.5-9B-Q4_K_M")
        args = commands[0]
        self.assertEqual(answer, "Проверочный ответ")
        self.assertIn("--jinja", args)
        self.assertEqual(args[args.index("--reasoning") + 1], "off")
        self.assertEqual(args[args.index("--reasoning-budget") + 1], "0")
        self.assertEqual(args[args.index("--reasoning-format") + 1], "deepseek")
        self.assertNotIn("--rope-scaling", args)
        self.assertEqual(args[args.index("-c") + 1], "65536")
        self.assertIn("rope_scaling=native", "\n".join(logs))

    def test_attached_image_uses_local_cuda_cli_and_projector(self):
        answer, commands, _logs = self._run_fake_runtime(include_image=True, model_name="Qwen3.5-9B-Q4_K_M")
        args = commands[0]
        self.assertEqual(answer, "Проверочный ответ")
        self.assertEqual(Path(args[0]).name, "llama-cli.exe")
        self.assertEqual(Path(args[args.index("--mmproj") + 1]).name, "mmproj-bf16.gguf")
        self.assertEqual(args[args.index("--mmproj-device") + 1], "CUDA0")
        self.assertEqual(Path(args[args.index("--image") + 1]).name, "sample.png")
        self.assertEqual(args[args.index("--image-max-tokens") + 1], "4096")
        self.assertEqual(args[args.index("-dev") + 1], "CUDA0")
        self.assertEqual(args[args.index("-ngl") + 1], "999")
        self.assertIn("--single-turn", args)
        self.assertNotIn("--conversation", args)

    def test_attached_images_enforce_a_four_image_limit(self):
        with tempfile.TemporaryDirectory() as directory:
            paths = []
            for index in range(5):
                path = Path(directory) / f"image-{index}.png"
                path.write_bytes(b"image")
                paths.append(str(path))
            messages = [{"role": "user", "content": "compare these images", "_image_paths": paths}]
            with self.assertRaisesRegex(ValueError, "не больше четырёх изображений"):
                app.local_chat("N:\\LLM-Models", "model", messages)

    def test_attached_image_paths_are_validated_before_model_startup(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            unsupported = root / "not-an-image.txt"
            unsupported.write_text("text", encoding="utf-8")
            message = [{"role": "user", "content": "inspect", "_image_paths": [str(unsupported)]}]
            with self.assertRaisesRegex(ValueError, "поддерживаются изображения"):
                app.local_chat("N:\\LLM-Models", "model", message)

            oversized = root / "oversized.png"
            with oversized.open("wb") as stream:
                stream.truncate(20_000_001)
            message[0]["_image_paths"] = [str(oversized)]
            with self.assertRaisesRegex(ValueError, "больше 20 МБ"):
                app.local_chat("N:\\LLM-Models", "model", message)

    def test_runtime_uses_per_model_context_metadata(self):
        metadata = {"architecture": "test", "context_length": 8192}
        with patch.object(app, "read_gguf_metadata", return_value=metadata):
            answer, commands, _logs = self._run_fake_runtime()
        self.assertEqual(answer, "Проверочный ответ")
        args = commands[0]
        self.assertEqual(args[args.index("-c") + 1], "16384")
        self.assertEqual(args[args.index("--yarn-orig-ctx") + 1], "8192")

    def test_runtime_errors_do_not_write_model_or_prompt_text_to_logs(self):
        secret = "SENSITIVE-ATTACHMENT-TEXT"
        _answer, _commands, logs = self._run_fake_runtime(returncode=2, stdout=secret, stderr=secret)
        self.assertNotIn(secret, "\n".join(logs))
        self.assertTrue(any("LLM_REQUEST_ERROR" in entry for entry in logs))

    def test_cuda_allocation_failure_has_actionable_message_without_cpu_fallback(self):
        errors = []
        answer, commands, _logs = self._run_fake_runtime(
            returncode=1,
            stderr="failed to fit params to free device memory: n_gpu_layers already set by user to 999, abort",
            model_name="Qwen3-Coder-30B-A3B-Q3_K_M",
            error_sink=errors,
        )
        self.assertIsNone(answer)
        self.assertIn("выберите более лёгкую GGUF", errors[0])
        self.assertIn("не переводились на CPU", errors[0])
        self.assertEqual(commands[0][commands[0].index("-ngl") + 1], "999")


class TkWorkflowTests(unittest.TestCase):
    def test_all_chat_tabs_send_and_attachments_remain_complete(self):
        import tkinter as tk

        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        data = Path(temp.name) / "appdata"
        data.mkdir()
        original_handlers = list(logging.getLogger("local_file_manager").handlers)
        app._APP_LOGGER = None

        class FakeLocalChat:
            calls = []
            slow_request_started = threading.Event()
            release_slow_request = threading.Event()

            def __call__(self, _models_dir, _model, messages, **_kwargs):
                self.calls.append(messages)
                if messages[-1]["content"] == "slow flow":
                    self.slow_request_started.set()
                    self.release_slow_request.wait(5)
                return "reply"

        fake_chat = FakeLocalChat()
        try:
            with patch.object(app, "app_data", return_value=data), \
                 patch.object(file_data, "app_data", return_value=data), \
                 patch.object(app, "discover_model_files", return_value={}), \
                 patch.object(app.App, "_ensure_runtime", lambda _self: None), \
                 patch.object(app, "local_chat", side_effect=fake_chat), \
                 patch.object(app.messagebox, "showerror"):
                window = app.App()
                try:
                    window.withdraw()
                    self.assertEqual(len(window.main_notebook.tabs()), 4)
                    window.files_chat_display.configure(state="normal")
                    window.files_chat_display.delete("1.0", "end")
                    window.files_chat_display.insert("1.0", "Копируемый ответ")
                    window.files_chat_display.tag_add("sel", "1.0", "1.end")
                    window.files_chat_display.configure(state="disabled")
                    window.copy_text_selection(window.files_chat_display)
                    self.assertEqual(window.clipboard_get(), "Копируемый ответ")
                    window.copy_text_all(window.files_chat_display)
                    self.assertEqual(window.clipboard_get(), "Копируемый ответ")
                    scan_started = threading.Event()
                    priority_folder = Path(temp.name) / "Dropbox"
                    priority_folder.mkdir()
                    window.config_data["chat_working_dir"] = str(priority_folder)
                    def blocked_scan(_folders, progress, cancel_event):
                        scan_started.set()
                        cancel_event.wait(2)
                        progress("Сканирование остановлено. Проверено файлов: 0; обновлено: 0")
                    window.config_data["folders"] = [temp.name]
                    with patch.object(window.index, "scan", side_effect=blocked_scan) as scan_mock:
                        window.scan()
                        self.assertTrue(scan_started.wait(1))
                        self.assertEqual(scan_mock.call_args.args[0][0], str(priority_folder.resolve()))
                        self.assertEqual(window.scan_button.label, "Остановить")
                        window.scan()
                        self.assertTrue(window.scan_cancel_event.is_set())
                        self.assertEqual(scan_mock.call_count, 1)
                        window.scan_thread.join(2)
                        self.assertFalse(window.scan_thread.is_alive())
                        window._poll()
                        self.assertEqual(window.scan_button.label, "Сканировать")
                    legacy_response = "The user asks in Russian. I should answer simply.\n\nAnswer: 4"
                    legacy_chat = {
                        "id": "legacy-reasoning-chat", "title": "Старый чат", "history": [
                            {"role": "user", "content": "Сколько будет 2+2?"},
                            {"role": "assistant", "content": legacy_response},
                        ],
                        "attachments": [], "mode": "Обычный чат", "last_answer": legacy_response,
                    }
                    window.chats.append(legacy_chat)
                    window._activate_chat(legacy_chat["id"])
                    self.assertEqual(window.chat_history[-1]["content"], "4")
                    self.assertIn("The user asks", window.chat_history[-1]["reasoning"])
                    self.assertEqual(window.last_assistant_answer, "4")
                    persisted = json.loads((data / "chats.json").read_text(encoding="utf-8"))
                    migrated = next(chat for chat in persisted if chat["id"] == legacy_chat["id"])
                    self.assertEqual(migrated["history"][-1]["content"], "4")
                    self.assertEqual(migrated["last_answer"], "4")
                    window.chat_history = [{"role": "assistant", "content": "READY"}]
                    window._render_chat()
                    self.assertIn("Ответ", window.chat_display.get("1.0", "end"))
                    self.assertNotIn("Размышления модели", window.chat_display.get("1.0", "end"))
                    window.chat_history = [{"role": "assistant", "content": "READY", "reasoning": "Промежуточный разбор"}]
                    window._render_chat()
                    rendered = window.chat_display.get("1.0", "end")
                    self.assertIn("Размышления модели", rendered)
                    self.assertIn("Промежуточный разбор", rendered)
                    self.assertIn("Ответ", rendered)
                    window.chat_history = [{"role": "assistant", "content": "Ошибка локальной модели:\nCUDA", "kind": "error"}]
                    window._render_chat()
                    rendered = window.chat_display.get("1.0", "end")
                    self.assertIn("Ошибка", rendered)
                    self.assertNotIn("Ответ", rendered)
                    window.chat_history = [{"role": "assistant", "content": "Готовый файл сохранён:\nx.txt", "kind": "status"}]
                    window._render_chat()
                    rendered = window.chat_display.get("1.0", "end")
                    self.assertIn("Статус", rendered)
                    self.assertNotIn("Ответ", rendered)
                    window.chat_history = []
                    window.new_chat()
                    unmarked = (
                        "Пользователь просит найти файл. У меня нет прямого доступа к диску. "
                        "Отвечу на русском. Стоит уточнить: у меня нет инструмента поиска."
                    )
                    window._chat_done(unmarked, "chat", None, None,
                                      request_chat_id=window.active_chat_id,
                                      user_request="Найди презентацию")
                    rendered = window.chat_display.get("1.0", "end")
                    self.assertIn("Размышления модели", rendered)
                    self.assertIn("Модель не сформировала отдельный ответ", rendered)
                    self.assertIn(unmarked, rendered)
                    window.chat_history = []
                    self.assertEqual(window.context_var.get(), "65 536")
                    window.context_var.set("16 384")
                    window._context_changed()
                    self.assertEqual(window.config_data["context_tokens"], 16_384)
                    self.assertEqual(app.read_config()["context_tokens"], 16_384)
                    window.context_var.set("65 536")
                    window._context_changed()
                    window.new_chat()

                    for tab, message, mode in ((window.chat_tab, "chat flow", "Обычный чат"),
                                               (window.files_tab, "files flow", "Обычный чат"),
                                               (window.cursor_tab, "cursor flow", "Режим Cursor"),
                                               (window.chat_tab, "goal flow", "Режим цели")):
                        window.main_notebook.select(tab)
                        window.update()
                        window.new_chat()
                        window.chat_mode_var.set(mode)
                        if mode == "Режим цели":
                            window.goal_var.set("Подтвердить работу режима цели")
                        window.chat_input.delete("1.0", "end")
                        window.chat_input.insert("1.0", message)
                        window.send_chat()
                        deadline = time.monotonic() + 8

                        def finish_when_ready():
                            if not window.chat_busy or time.monotonic() >= deadline:
                                window.quit()
                            else:
                                window.after(10, finish_when_ready)

                        window.after(10, finish_when_ready)
                        window.mainloop()
                        self.assertFalse(window.chat_busy, f"chat did not finish: {message}")
                        self.assertEqual(window.chat_history[-1]["content"], "reply")

                    window.main_notebook.select(window.chat_tab)
                    window.update()
                    window.new_chat()
                    originating_id = window.active_chat_id
                    window.chat_input.insert("1.0", "slow flow")
                    window.send_chat()

                    def switch_during_generation():
                        if fake_chat.slow_request_started.is_set():
                            window.new_chat()
                            fake_chat.release_slow_request.set()
                            return
                        window.after(10, switch_during_generation)

                    window.after(10, switch_during_generation)
                    deadline = time.monotonic() + 8

                    def finish_slow_request():
                        if not window.chat_busy or time.monotonic() >= deadline:
                            window.quit()
                        else:
                            window.after(10, finish_slow_request)

                    window.after(10, finish_slow_request)
                    window.mainloop()
                    origin_chat = next(item for item in window.chats if item["id"] == originating_id)
                    self.assertTrue(origin_chat["unread"])
                    self.assertEqual(origin_chat["history"][-1]["content"], "reply")
                    window._activate_chat(originating_id)
                    self.assertFalse(origin_chat["unread"])

                    self.assertIn("Подтвердить работу режима цели", fake_chat.calls[3][0]["content"])

                    window.main_notebook.select(window.chat_tab)
                    window.update()
                    window.new_chat()
                    with patch.object(window, "_run_image_generation") as image_generation:
                        window.chat_input.insert("1.0", "Сгенерируй изображение: лунный город")
                        window.send_chat()
                        image_generation.assert_called_once_with("Сгенерируй изображение: лунный город")

                    window.main_notebook.select(window.files_tab)
                    window.update()
                    searchable = Path(temp.name) / "контракт.txt"
                    searchable.write_text("договор поставки; презентация о мотопоходе", encoding="utf-8")
                    window.config_data["folders"] = [str(Path(temp.name).resolve())]
                    window.model_catalog = {"test-local-model": Path(temp.name) / "test-local-model.gguf"}
                    window.index.refresh_path(searchable)
                    window.new_chat()
                    window.files_chat_input.insert("1.0", "Найди презентацию по мотопоходу")
                    call_count = len(fake_chat.calls)
                    with patch.object(window, "_run_chat") as semantic_search:
                        window.send_chat()
                    self.assertEqual(len(fake_chat.calls), call_count)
                    semantic_search.assert_called_once_with(
                        [{"role": "user", "content": "Найди презентацию по мотопоходу"}], purpose="file_search")
                    self.assertEqual(window._semantic_search_candidates[0][1], "контракт.txt")
                    result_row = window._semantic_search_candidates[0]
                    window._file_search_done([(result_row, "совпадает по теме")], window.active_chat_id, "Найди презентацию по мотопоходу")
                    self.assertEqual(window.chat_history[-1]["kind"], "result")
                    self.assertIn("контракт.txt", window.chat_history[-1]["content"])
                    self.assertEqual(window.tree.item("0", "text"), "контракт.txt")
                    window.copy_selected_file_path()
                    self.assertEqual(window.clipboard_get(), str(searchable.resolve()))

                    window.main_notebook.select(window.chat_tab)
                    window.update()
                    window.new_chat()
                    self.assertEqual(len(fake_chat.calls), 5)
                    self.assertEqual(len({id(window.main_chat_input), id(window.files_chat_input), id(window.cursor_chat_input)}), 3)

                    small = Path(temp.name) / "small.txt"
                    small.write_text("complete attachment", encoding="utf-8")
                    ok, reason = window._attach_path(small)
                    self.assertTrue(ok, reason)
                    window.chat_history = [{"role": "user", "content": "question"}]
                    messages = window._chat_messages()
                    self.assertIn("complete attachment", messages[-1]["content"])
                    self.assertNotIn("complete attachment", messages[0]["content"])

                    window.config_data["folders"] = [str(Path(temp.name).resolve())]
                    drive_root = str(Path(temp.name).resolve().anchor)
                    with patch.object(app, "local_drive_roots", return_value=[drive_root]), patch.object(window, "scan") as scan:
                        window.add_all_local_drives()
                    self.assertEqual(window.config_data["folders"], [drive_root])
                    scan.assert_called_once_with()

                    large = Path(temp.name) / "too-large.txt"
                    large.write_text("x" * (app.MAX_REQUEST_CHARS + 1), encoding="utf-8")
                    ok, reason = window._attach_path(large)
                    self.assertFalse(ok)
                    self.assertIn("не обрезано и не прикреплено", reason)
                    self.assertFalse(any(item["path"] == str(large.resolve()) for item in window.chat_attachments))
                    window.chat_attachments = [{"name": "old.txt", "path": str(small), "text": "partial", "truncated": True}]
                    window.chat_input.insert("1.0", "do not send partial file")
                    calls_before_partial = len(fake_chat.calls)
                    with patch.object(app.messagebox, "showerror"):
                        window.send_chat()
                    self.assertEqual(len(fake_chat.calls), calls_before_partial)
                    self.assertEqual(window.chat_input.get("1.0", "end-1c"), "do not send partial file")
                    window.chat_attachments = []

                    source = Path(temp.name) / "reviewed.txt"
                    source.write_text("before", encoding="utf-8")
                    window._show_edit_preview(source, "before", "after", "text")
                    preview = next(child for child in window.winfo_children() if isinstance(child, tk.Toplevel))
                    self.assertEqual(source.read_text(encoding="utf-8"), "before")
                    preview.destroy()

                    class FakePreview:
                        destroyed = False

                        def destroy(self):
                            self.destroyed = True

                    fake_preview = FakePreview()
                    with patch.object(app.messagebox, "askyesno", return_value=True), \
                         patch.object(app.messagebox, "showinfo"):
                        window._replace_with_backup(source, "after", fake_preview, "text")
                    backups = list(Path(temp.name).glob("reviewed.txt.backup-*"))
                    self.assertEqual(source.read_text(encoding="utf-8"), "after")
                    self.assertEqual(len(backups), 1)
                    self.assertEqual(backups[0].read_text(encoding="utf-8"), "before")
                    self.assertTrue(fake_preview.destroyed)

                    save_target = Path(temp.name) / "saved-answer.md"
                    save_target.write_text("existing content", encoding="utf-8")
                    window.last_assistant_answer = "model answer"
                    with patch.object(app.filedialog, "asksaveasfilename", return_value=str(save_target)), \
                         patch.object(app.messagebox, "askyesno", return_value=True), \
                         patch.object(app.messagebox, "showinfo") as show_saved:
                        window.save_chat_answer()
                    answer_backups = list(Path(temp.name).glob("saved-answer.md.backup-*"))
                    self.assertEqual(save_target.read_text(encoding="utf-8"), "model answer")
                    self.assertEqual(len(answer_backups), 1)
                    self.assertEqual(answer_backups[0].read_text(encoding="utf-8"), "existing content")
                    self.assertIn(str(answer_backups[0]), show_saved.call_args.args[1])

                    save_target.write_text("keep this", encoding="utf-8")
                    with patch.object(app.filedialog, "asksaveasfilename", return_value=str(save_target)), \
                         patch.object(app.messagebox, "askyesno", return_value=False):
                        window.save_chat_answer()
                    self.assertEqual(save_target.read_text(encoding="utf-8"), "keep this")

                    with patch.object(app.filedialog, "asksaveasfilename", return_value=str(save_target)), \
                         patch.object(app.messagebox, "askyesno", return_value=True), \
                         patch.object(app.shutil, "copy2", side_effect=OSError("backup failed")), \
                         patch.object(app.messagebox, "showerror") as backup_error:
                        window.save_chat_answer()
                    self.assertEqual(save_target.read_text(encoding="utf-8"), "keep this")
                    self.assertIn("исходный файл не изменён", backup_error.call_args.args[1])
                finally:
                    window.index.db.close()
                    window.destroy()
        finally:
            logger = logging.getLogger("local_file_manager")
            for handler in list(logger.handlers):
                if handler not in original_handlers:
                    logger.removeHandler(handler)
                    handler.close()
            app._APP_LOGGER = None


class CursorEditorTests(unittest.TestCase):
    def test_symbol_parser_finds_python_definitions(self):
        symbols = app.App._parse_cursor_symbols(
            "sample.py", "class Worker:\n    def run(self):\n        pass\n"
        )
        self.assertIn((1, "class", "Worker"), symbols)
        self.assertIn((2, "function", "run"), symbols)

    def test_editor_save_preserves_newlines_and_creates_backup(self):
        import tkinter as tk

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            appdata = root / "appdata"
            appdata.mkdir()
            project = root / "project"
            project.mkdir()
            source = project / "sample.py"
            source.write_bytes(b"first\r\nsecond")
            original_handlers = list(logging.getLogger("local_file_manager").handlers)
            app._APP_LOGGER = None
            try:
                with patch.object(app, "app_data", return_value=appdata), \
                     patch.object(file_data, "app_data", return_value=appdata), \
                     patch.object(app, "discover_model_files", return_value={}), \
                     patch.object(app.App, "_ensure_runtime", lambda _self: None):
                    window = app.App()
                    try:
                        window.withdraw()
                        window.chat_project_dirs = [str(project)]
                        window.open_cursor_file(source)
                        key = str(source.resolve())
                        record = window.cursor_open_files[key]
                        record["editor"].insert("end-1c", " changed")
                        window.update()
                        self.assertTrue(record.get("dirty"))
                        window.save_cursor_file()
                        self.assertEqual(source.read_bytes(), b"first\r\nsecond changed")
                        backups = list(project.glob("sample.py.backup-*"))
                        self.assertEqual(len(backups), 1)
                        self.assertEqual(backups[0].read_bytes(), b"first\r\nsecond")
                        self.assertFalse(record.get("dirty"))
                    finally:
                        window.index.db.close()
                        window.destroy()
            finally:
                logger = logging.getLogger("local_file_manager")
                for handler in list(logger.handlers):
                    if handler not in original_handlers:
                        logger.removeHandler(handler)
                        handler.close()
                app._APP_LOGGER = None

    def test_editor_refuses_file_outside_connected_projects(self):
        import tkinter as tk

        with tempfile.TemporaryDirectory() as directory:
            base = Path(directory)
            appdata = base / "appdata"
            appdata.mkdir()
            project = base / "project"
            project.mkdir()
            outside = base / "private.txt"
            outside.write_text("private", encoding="utf-8")
            original_handlers = list(logging.getLogger("local_file_manager").handlers)
            app._APP_LOGGER = None
            try:
                with patch.object(app, "app_data", return_value=appdata), \
                     patch.object(file_data, "app_data", return_value=appdata), \
                     patch.object(app, "discover_model_files", return_value={}), \
                     patch.object(app.App, "_ensure_runtime", lambda _self: None), \
                     patch.object(app.messagebox, "showwarning") as warning:
                    window = app.App()
                    try:
                        window.withdraw()
                        window.chat_project_dirs = [str(project)]
                        window.open_cursor_file(outside)
                        self.assertNotIn(str(outside.resolve()), window.cursor_open_files)
                        warning.assert_called_once()
                    finally:
                        window.index.db.close()
                        window.destroy()
            finally:
                logger = logging.getLogger("local_file_manager")
                for handler in list(logger.handlers):
                    if handler not in original_handlers:
                        logger.removeHandler(handler)
                        handler.close()
                app._APP_LOGGER = None

    def test_application_shutdown_closes_active_mcp_clients(self):
        with tempfile.TemporaryDirectory() as directory:
            appdata = Path(directory) / "appdata"
            appdata.mkdir()
            original_handlers = list(logging.getLogger("local_file_manager").handlers)
            app._APP_LOGGER = None

            class FakeMCPClient:
                closed = False

                def close(self):
                    self.closed = True

            client = FakeMCPClient()
            try:
                with patch.object(app, "app_data", return_value=appdata), \
                     patch.object(file_data, "app_data", return_value=appdata), \
                     patch.object(app, "discover_model_files", return_value={}), \
                     patch.object(app.App, "_ensure_runtime", lambda _self: None), \
                     patch.object(app, "stop_local_inference") as stop_inference:
                    window = app.App()
                    window.withdraw()
                    window._active_mcp_clients.add(client)
                    window._close_app()
                    self.assertTrue(client.closed)
                    self.assertTrue(window._closing)
                    stop_inference.assert_called_once_with()
                    with self.assertRaisesRegex(app.sqlite3.ProgrammingError, "closed"):
                        window.index.db.execute("SELECT 1")
            finally:
                logger = logging.getLogger("local_file_manager")
                for handler in list(logger.handlers):
                    if handler not in original_handlers:
                        logger.removeHandler(handler)
                        handler.close()
                app._APP_LOGGER = None


if __name__ == "__main__":
    unittest.main()
