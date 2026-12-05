import struct
import tempfile
import unittest
from pathlib import Path

from gguf_metadata import inference_context_settings, read_gguf_metadata


def _gguf_string(value):
    raw = value.encode("utf-8")
    return struct.pack("<Q", len(raw)) + raw


def _write_fixture(path, entries, version=3):
    with path.open("wb") as stream:
        stream.write(b"GGUF" + struct.pack("<IQQ", version, 0, len(entries)))
        for key, value_type, value in entries:
            stream.write(_gguf_string(key) + struct.pack("<I", value_type))
            if value_type == 8:
                stream.write(_gguf_string(value))
            elif value_type == 4:
                stream.write(struct.pack("<I", value))
            elif value_type == 6:
                stream.write(struct.pack("<f", value))


class GGUFMetadataTests(unittest.TestCase):
    def test_reads_model_architecture_context_and_rope_fields(self):
        with tempfile.TemporaryDirectory() as directory:
            model = Path(directory) / "fixture.gguf"
            _write_fixture(model, [
                ("general.architecture", 8, "qwen3"),
                ("general.name", 8, "Qwen3 Coder test"),
                ("qwen3.context_length", 4, 32768),
                ("qwen3.rope.scaling.type", 8, "yarn"),
                ("qwen3.rope.scaling.factor", 6, 4.0),
                ("qwen3.rope.scaling.original_context_length", 4, 8192),
            ])
            result = read_gguf_metadata(model)
        self.assertEqual(result["architecture"], "qwen3")
        self.assertEqual(result["name"], "Qwen3 Coder test")
        self.assertEqual(result["context_length"], 32768)
        self.assertEqual(result["rope_scaling_type"], "yarn")
        self.assertEqual(result["rope_scaling_factor"], 4.0)
        self.assertEqual(result["rope_original_context_length"], 8192)

    def test_rejects_non_gguf_and_incomplete_header(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "not-gguf"
            path.write_bytes(b"not a model")
            with self.assertRaisesRegex(ValueError, "не является GGUF"):
                read_gguf_metadata(path)
            path.write_bytes(b"GGUF\x03")
            with self.assertRaises(ValueError):
                read_gguf_metadata(path)

    def test_context_is_bounded_and_yarn_uses_model_original_context(self):
        self.assertEqual(inference_context_settings({"context_length": 32768}), (65536, "yarn scale=2 orig_ctx=32768"))
        self.assertEqual(inference_context_settings({"context_length": 8192}), (16384, "yarn scale=2 orig_ctx=8192"))
        self.assertEqual(inference_context_settings({"context_length": 32768, "rope_original_context_length": 8192}), (16384, "yarn scale=2 orig_ctx=8192"))
        self.assertEqual(inference_context_settings({"context_length": 131072}), (65536, "native"))
        self.assertEqual(inference_context_settings({"context_length": 131072, "rope_scaling_type": "yarn"}), (65536, "native"))
        self.assertEqual(inference_context_settings({}, native_rope=True), (65536, "native"))


if __name__ == "__main__":
    unittest.main()
