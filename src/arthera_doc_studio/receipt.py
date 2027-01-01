"""Proof-of-Work receipt helpers for verifiable document operations.

Pure standard-library SHA-256 receipt generation and verification matching the
Arthera Proof-of-Work contract used across Aria Code.
"""

from __future__ import annotations

import hashlib
import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Any


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _canonical_receipt_hash(payload: dict[str, Any]) -> str:
    unsigned = {k: v for k, v in payload.items() if k != "receipt_sha256"}
    canonical = json.dumps(unsigned, sort_keys=True, separators=(",", ":"), ensure_ascii=False)
    return hashlib.sha256(canonical.encode("utf-8")).hexdigest()


def _file_entry(path: Path) -> dict[str, Any]:
    resolved = path.resolve()
    return {
        "path": str(resolved),
        "bytes": resolved.stat().st_size,
        "sha256": sha256_file(resolved),
    }


def build_doc_receipt(
    operation: str,
    output_path: str | Path,
    *,
    input_path: str | Path | None = None,
    details: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Build a signed (SHA-256) Proof-of-Work receipt for a document operation."""
    out_entry = _file_entry(Path(output_path))
    in_entry = _file_entry(Path(input_path)) if input_path is not None else None
    changed = True if in_entry is None else in_entry["sha256"] != out_entry["sha256"]
    receipt: dict[str, Any] = {
        "schema_version": 1,
        "kind": "doc_proof",
        "operation": str(operation),
        "created_at": datetime.now(timezone.utc).isoformat(),
        "input": in_entry,
        "output": out_entry,
        "changed": changed,
        "details": dict(details or {}),
    }
    receipt["receipt_sha256"] = _canonical_receipt_hash(receipt)
    return receipt


def verify_doc_receipt(receipt: dict[str, Any]) -> dict[str, Any]:
    """Verify receipt integrity and confirm the output artifact matches its recorded hash."""
    mismatches: list[str] = []
    expected_hash = receipt.get("receipt_sha256")
    computed_hash = _canonical_receipt_hash(receipt)
    receipt_hash_ok = isinstance(expected_hash, str) and expected_hash == computed_hash
    if not receipt_hash_ok:
        mismatches.append("receipt_sha256 mismatch")

    output = receipt.get("output")
    output_hash_ok = False
    if isinstance(output, dict) and isinstance(output.get("path"), str) and isinstance(output.get("sha256"), str):
        out_path = Path(output["path"])
        if not out_path.is_file():
            mismatches.append(f"output file missing: {out_path}")
        else:
            actual_sha = sha256_file(out_path)
            output_hash_ok = actual_sha == output["sha256"]
            if not output_hash_ok:
                mismatches.append(f"output sha256 mismatch: {out_path}")
    else:
        mismatches.append("missing output descriptor")

    return {
        "valid": receipt_hash_ok and output_hash_ok and not mismatches,
        "receipt_hash_ok": receipt_hash_ok,
        "output_hash_ok": output_hash_ok,
        "mismatches": mismatches,
    }
