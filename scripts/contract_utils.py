#!/usr/bin/env python3
"""Shared helpers for preserving heterogeneous case output_contract declarations."""

from __future__ import annotations

from typing import Any

_CONTRACT_METADATA = {
    "$schema", "$id", "title", "description", "type", "required", "properties",
    "fields", "additionalProperties", "definitions", "$defs",
}


def contract_descriptors(contract: Any) -> dict[str, Any]:
    """Return field -> descriptor for direct maps and JSON-Schema-like contracts."""
    if isinstance(contract, list):
        out: dict[str, Any] = {}
        for item in contract:
            if isinstance(item, str):
                out[item] = {}
            elif isinstance(item, dict):
                name = item.get("name") or item.get("key") or item.get("field")
                if name:
                    out[str(name)] = item
        return out

    if not isinstance(contract, dict):
        return {}

    out: dict[str, Any] = {}
    properties = contract.get("properties")
    if isinstance(properties, dict):
        out.update(properties)
    fields = contract.get("fields")
    if isinstance(fields, dict):
        out.update(fields)
    elif isinstance(fields, list):
        out.update(contract_descriptors(fields))

    required = contract.get("required")
    if isinstance(required, list):
        for key in required:
            if isinstance(key, str):
                out.setdefault(key, {})

    # A direct map uses each non-metadata key as an output field. If a schema-like
    # declaration is present, do not mistake schema metadata for output fields.
    schema_like = any(k in contract for k in ("properties", "fields", "required", "$schema"))
    if not schema_like:
        for key, descriptor in contract.items():
            if key not in _CONTRACT_METADATA:
                out[key] = descriptor
    else:
        for key, descriptor in contract.items():
            if key not in _CONTRACT_METADATA and not key.startswith("$"):
                out.setdefault(key, descriptor)
    return out


def required_contract_fields(contract: Any) -> list[str]:
    """Preserve declaration order and remove duplicate field names."""
    return list(contract_descriptors(contract).keys())


def field_search_text(field: str, descriptor: Any) -> str:
    parts = [field]
    if isinstance(descriptor, str):
        parts.append(descriptor)
    elif isinstance(descriptor, dict):
        for key in ("title", "description", "format", "contentMediaType", "media_type", "type"):
            value = descriptor.get(key)
            if isinstance(value, (str, int, float)):
                parts.append(str(value))
            elif isinstance(value, list):
                parts.extend(str(v) for v in value)
    return " ".join(parts).lower()


def classify_contract_artifact(field: str, descriptor: Any = None) -> str | None:
    """Map common contract names/descriptions to a real pipeline artifact.

    Unknown fields deliberately return None: the Agent must supply their scientific
    content rather than receiving a fabricated value from a filename heuristic.
    """
    name = field.lower().strip()
    text = field_search_text(field, descriptor)
    descriptor_type = descriptor.get("type") if isinstance(descriptor, dict) else None
    if descriptor_type in ("object", "array") and not any(t in name for t in ("path", "file", "dir")):
        return None

    if name in ("status", "sources", "uncertainties", "change_log", "case_id"):
        return None
    if any(token in name for token in ("count", "minutes", "seconds", "duration", "ratio", "score")):
        return None
    if "speaker_notes" in text or "speaker-notes" in text or "讲稿" in text or "演讲备注" in text:
        return "speaker_notes"
    if "evidence" in text or "证据映射" in text or "证据" in name:
        return "evidence_map"
    if "qa" in name or "q&a" in text or "问答" in text:
        return "qa_prep"
    if "outline" in text or "handoff" in text:
        return "outline"
    if "render" in text or "change_log" in name or "changelog" in name:
        return "render_log"
    if "contact_sheet" in text:
        return "contact_sheet"
    if "pdf" in text:
        return "pdf"
    if "png" in text or "preview" in text or "预览" in text:
        return "previews"
    if "source_index" in text:
        return "source_index"
    if "plan" in name and any(t in text for t in ("path", "file", "json", "路径", "文件")):
        return "plan"
    if (
        "pptx" in text or "powerpoint" in text or "演示文稿" in text
        or name in ("presentation", "deck", "slides", "slide_deck", "editable_deck")
        or (("presentation" in name or "deck" in name) and descriptor_type != "number")
    ):
        return "presentation"
    if "notes" in name and any(t in name for t in ("path", "file", "artifact")):
        return "speaker_notes"
    return None
