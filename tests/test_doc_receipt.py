from __future__ import annotations

from pathlib import Path

from arthera_doc_studio.receipt import build_doc_receipt, verify_doc_receipt


def test_build_and_verify_doc_receipt_detects_tampering(tmp_path: Path) -> None:
    src = tmp_path / "before.docx"
    dst = tmp_path / "after.docx"
    src.write_bytes(b"original-bytes")
    dst.write_bytes(b"updated-bytes")

    receipt = build_doc_receipt(
        "docx_replace_text",
        dst,
        input_path=src,
        details={"replacements": 2},
    )
    assert receipt["kind"] == "doc_proof"
    assert receipt["changed"] is True
    assert receipt["details"] == {"replacements": 2}

    ok = verify_doc_receipt(receipt)
    assert ok["valid"] is True
    assert ok["receipt_hash_ok"] is True
    assert ok["output_hash_ok"] is True
    assert ok["mismatches"] == []

    # Tamper with output file -> output_hash_ok must fail
    dst.write_bytes(b"tampered-bytes")
    bad_file = verify_doc_receipt(receipt)
    assert bad_file["valid"] is False
    assert bad_file["receipt_hash_ok"] is True
    assert bad_file["output_hash_ok"] is False

    # Restore file, tamper with receipt metadata -> receipt_hash_ok must fail
    dst.write_bytes(b"updated-bytes")
    tampered = dict(receipt, operation="other_op")
    bad_meta = verify_doc_receipt(tampered)
    assert bad_meta["valid"] is False
    assert bad_meta["receipt_hash_ok"] is False
    assert bad_meta["output_hash_ok"] is True
