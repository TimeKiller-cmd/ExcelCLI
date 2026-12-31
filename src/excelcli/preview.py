"""Preview and apply deterministic workbook edits against a file snapshot."""

import hashlib
import json
from io import BytesIO
from pathlib import Path

from .ir import open_book
from .patch_xlsx import ConflictError, atomic_save, edit


def patch(path, ops_path, apply=None):
    path = Path(path).absolute()
    ops = json.loads(Path(ops_path).read_text(encoding="utf-8-sig"))
    if not isinstance(ops, list) or not all(isinstance(op, dict) for op in ops):
        raise ValueError("ops must be a JSON array of operation objects")
    snapshot = path.read_bytes()
    digest = hashlib.sha256(snapshot).hexdigest()
    binding = json.dumps([str(path.resolve(strict=True)), digest, ops], sort_keys=True, allow_nan=False)
    token = hashlib.sha256(binding.encode("utf-8")).hexdigest()
    if apply is not None and apply != token:
        raise ConflictError("Preview token mismatch; preview the current workbook and ops again")
    with BytesIO(snapshot) as stream:
        book = open_book(stream)
        try:
            changes = [edit(book, op) for op in ops]
            if apply is not None and ops:
                digest = atomic_save(book, path, expected=digest)
        finally:
            book.close()
    return {"op": "patch", "preview_token": token, "applied": apply is not None,
            "workbook_hash": digest, "changes": changes}
