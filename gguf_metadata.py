"""Read the small GGUF header fields needed to choose a safe context size."""
from __future__ import annotations

import struct
from pathlib import Path


_FIXED_TYPES = {
    0: ("B", 1), 1: ("b", 1), 2: ("H", 2), 3: ("h", 2),
    4: ("I", 4), 5: ("i", 4), 6: ("f", 4), 7: ("?", 1),
    10: ("Q", 8), 11: ("q", 8), 12: ("d", 8),
}
_KEEP_EXACT = {"general.architecture", "general.name"}
_KEEP_SUFFIXES = (".context_length", ".rope.scaling.type", ".rope.scaling.factor", ".rope.scaling.original_context_length")
_MAX_HEADER_STRING = 256 * 1024 * 1024
_MAX_SELECTED_STRING = 2 * 1024 * 1024


def _read_exact(stream, size: int) -> bytes:
    if size < 0 or size > _MAX_HEADER_STRING:
        raise ValueError("GGUF header field is too large")
    data = stream.read(size)
    if len(data) != size:
        raise ValueError("GGUF header is incomplete")
    return data


def _u32(stream) -> int:
    return struct.unpack("<I", _read_exact(stream, 4))[0]


def _u64(stream) -> int:
    return struct.unpack("<Q", _read_exact(stream, 8))[0]


def _read_string(stream, *, keep=True):
    length = _u64(stream)
    if length > _MAX_HEADER_STRING:
        raise ValueError("GGUF string field is too large")
    if keep:
        if length > _MAX_SELECTED_STRING:
            raise ValueError("Selected GGUF metadata string is too large")
        return _read_exact(stream, length).decode("utf-8", errors="replace")
    stream.seek(length, 1)
    return None


def _skip_value(stream, value_type: int):
    if value_type in _FIXED_TYPES:
        stream.seek(_FIXED_TYPES[value_type][1], 1)
        return None
    if value_type == 8:
        return _read_string(stream, keep=False)
    if value_type == 9:
        element_type = _u32(stream)
        count = _u64(stream)
        if count > 100_000_000:
            raise ValueError("GGUF metadata array is too large")
        if element_type == 8:
            for _ in range(count):
                _read_string(stream, keep=False)
        elif element_type in _FIXED_TYPES:
            stream.seek(count * _FIXED_TYPES[element_type][1], 1)
        else:
            raise ValueError("Unsupported nested GGUF metadata array")
        return None
    raise ValueError(f"Unsupported GGUF metadata type: {value_type}")


def _read_value(stream, value_type: int, keep: bool):
    if value_type == 8:
        return _read_string(stream, keep=keep)
    if value_type in _FIXED_TYPES:
        fmt, size = _FIXED_TYPES[value_type]
        data = _read_exact(stream, size) if keep else None
        if not keep:
            stream.seek(size, 1)
            return None
        return struct.unpack("<" + fmt, data)[0]
    return _skip_value(stream, value_type)


def read_gguf_metadata(path: str | Path) -> dict:
    """Return architecture, model name, context length, and available RoPE fields."""
    path = Path(path)
    file_size = path.stat().st_size
    metadata = {}
    with path.open("rb") as stream:
        if _read_exact(stream, 4) != b"GGUF":
            raise ValueError("Файл не является GGUF")
        version = _u32(stream)
        if version not in {2, 3, 4}:
            raise ValueError(f"Неподдерживаемая версия GGUF: {version}")
        _tensor_count = _u64(stream)
        item_count = _u64(stream)
        if item_count > 1_000_000:
            raise ValueError("Слишком много полей метаданных GGUF")
        for _ in range(item_count):
            key = _read_string(stream)
            value_type = _u32(stream)
            keep = key in _KEEP_EXACT or any(key.endswith(suffix) for suffix in _KEEP_SUFFIXES)
            value = _read_value(stream, value_type, keep)
            if keep:
                metadata[key] = value
            if stream.tell() > file_size:
                raise ValueError("GGUF metadata points beyond the end of the file")

    architecture = metadata.get("general.architecture")
    result = {"version": version, "architecture": architecture, "name": metadata.get("general.name")}
    if architecture:
        for output_key, suffix in (
            ("context_length", ".context_length"),
            ("rope_scaling_type", ".rope.scaling.type"),
            ("rope_scaling_factor", ".rope.scaling.factor"),
            ("rope_original_context_length", ".rope.scaling.original_context_length"),
        ):
            value = metadata.get(architecture + suffix)
            if value is not None:
                result[output_key] = value
    return result


def inference_context_settings(metadata: dict, max_tokens: int = 65_536, default_original_context: int = 32_768, *, native_rope: bool = False) -> tuple[int, str]:
    """Choose an app-bounded context and only apply YaRN to an unscaled short context."""
    try:
        native_context = int(metadata.get("context_length") or 0)
    except (TypeError, ValueError):
        native_context = 0
    rope_type = str(metadata.get("rope_scaling_type") or "").strip().casefold()
    if native_rope or (rope_type and rope_type not in {"none", "null", "false"}):
        return min(max_tokens, native_context) if native_context > 0 else max_tokens, "native"
    if native_context <= 0:
        return max_tokens, f"yarn scale=2 orig_ctx={default_original_context}"
    if native_context > default_original_context:
        return min(max_tokens, native_context), "native"
    try:
        declared_original = int(metadata.get("rope_original_context_length") or 0)
    except (TypeError, ValueError):
        declared_original = 0
    original_context = min(native_context, declared_original) if declared_original > 0 else native_context
    original_context = max(1, original_context)
    return min(max_tokens, original_context * 2), f"yarn scale=2 orig_ctx={original_context}"
