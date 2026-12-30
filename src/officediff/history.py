"""Git-style snapshot history for tracked documents.

Storage layout (standard library only; content addressed so identical saves are
stored once)::

    <data_dir>/blobs/<ab>/<sha256>   raw document bytes
    <data_dir>/docs/<doc_id>.json    {doc_id, key, name, kind, versions:[...]}

A document is identified by a ``doc_key`` (host + document URL) hashed into a
short ``doc_id``. ``versions`` is append-only: v1 is created automatically on
first sight (baseline), later versions are appended on explicit commit.
Pruning keeps the newest ``keep_versions`` per document and enforces a global
byte budget; orphan blobs are garbage collected.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import threading
from datetime import datetime
from pathlib import Path
from typing import Any

__all__ = ["History", "HistoryError", "doc_id_for"]

_ID_RE = re.compile(r"^[0-9a-f]{16}$")


class HistoryError(ValueError):
    """Invalid tracking request (unknown version, missing doc, ...)."""


def doc_id_for(key: str) -> str:
    return hashlib.sha256(key.encode("utf-8")).hexdigest()[:16]


class History:
    def __init__(self, data_dir, *, keep_versions: int = 20,
                 max_total_bytes: int = 512 * 1024 * 1024):
        self.dir = Path(data_dir).expanduser()
        self.blobs = self.dir / "blobs"
        self.docs = self.dir / "docs"
        self.keep_versions = max(1, int(keep_versions))
        self.max_total_bytes = max(1024, int(max_total_bytes))
        self._lock = threading.Lock()
        self.blobs.mkdir(parents=True, exist_ok=True)
        self.docs.mkdir(parents=True, exist_ok=True)
        self._drop_session_docs()

    # -- helpers -----------------------------------------------------------
    @staticmethod
    def digest(data: bytes) -> str:
        return hashlib.sha256(data).hexdigest()

    @staticmethod
    def _now() -> str:
        return datetime.now().astimezone().isoformat(timespec="seconds")

    def _blob_path(self, digest: str) -> Path:
        return self.blobs / digest[:2] / digest

    def _meta_path(self, doc_id: str) -> Path:
        return self.docs / f"{doc_id}.json"

    def _load(self, doc_id: str) -> dict[str, Any] | None:
        if not _ID_RE.fullmatch(doc_id):
            return None
        path = self._meta_path(doc_id)
        if not path.is_file():
            return None
        try:
            meta = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return None
        if not isinstance(meta, dict) or not isinstance(meta.get("versions"), list):
            return None
        return meta

    def _save(self, meta: dict[str, Any]) -> None:
        path = self._meta_path(meta["doc_id"])
        tmp = path.with_name(path.name + f".{os.getpid()}.tmp")
        tmp.write_text(json.dumps(meta, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, path)

    def _all_metas(self) -> list[dict[str, Any]]:
        metas = []
        for path in sorted(self.docs.glob("*.json")):
            meta = self._load(path.stem)
            if meta is not None:
                metas.append(meta)
        return metas

    # -- blobs -------------------------------------------------------------
    def _put_blob(self, data: bytes) -> str:
        digest = self.digest(data)
        path = self._blob_path(digest)
        try:
            if path.stat().st_size == len(data):
                return digest
        except OSError:
            pass
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.with_name(path.name + f".{os.getpid()}.tmp")
        tmp.write_bytes(data)
        os.replace(tmp, path)
        return digest

    def read_blob(self, digest: str) -> bytes:
        try:
            return self._blob_path(digest).read_bytes()
        except OSError as exc:
            raise HistoryError("版本内容已不存在（可能被清理），请重新检查文档") from exc

    # -- documents ---------------------------------------------------------
    def get_by_key(self, key: str) -> dict[str, Any] | None:
        with self._lock:
            return self._load(doc_id_for(key))

    def create(self, key: str, name: str, kind: str, data: bytes) -> tuple[dict[str, Any], bool]:
        """Return (meta, created); stores data as v1 when the document is new."""
        with self._lock:
            doc_id = doc_id_for(key)
            meta = self._load(doc_id)
            if meta is not None:
                return meta, False
            entry = {"v": 1, "hash": self._put_blob(data), "size": len(data),
                     "created_at": self._now()}
            meta = {"doc_id": doc_id, "key": key, "name": name, "kind": kind, "versions": [entry]}
            self._save(meta)
            self._enforce_budget()
            return self._load(doc_id) or meta, True

    def commit(self, key: str, name: str, kind: str, data: bytes
               ) -> tuple[dict[str, Any], dict[str, Any] | None, bool]:
        """Append data as a new version when it differs from head.

        Returns (meta, previous_head_entry or None, created_document).
        """
        with self._lock:
            doc_id = doc_id_for(key)
            meta = self._load(doc_id)
            if meta is None:
                entry = {"v": 1, "hash": self._put_blob(data), "size": len(data),
                         "created_at": self._now()}
                meta = {"doc_id": doc_id, "key": key, "name": name, "kind": kind,
                        "versions": [entry]}
                self._save(meta)
                self._enforce_budget()
                return self._load(doc_id) or meta, None, True
            head = meta["versions"][-1]
            digest = self.digest(data)
            if digest == head["hash"]:
                return meta, None, False
            self._put_blob(data)
            entry = {"v": head["v"] + 1, "hash": digest, "size": len(data),
                     "created_at": self._now()}
            meta["versions"].append(entry)
            if len(meta["versions"]) > self.keep_versions:
                meta["versions"] = meta["versions"][-self.keep_versions:]
            self._save(meta)
            self._gc()
            self._enforce_budget()
            return self._load(doc_id) or meta, head, False

    def version(self, meta: dict[str, Any], v: int) -> dict[str, Any]:
        for entry in meta["versions"]:
            if entry["v"] == v:
                return entry
        raise HistoryError(f"版本 v{v} 不存在")

    def forget(self, key: str) -> bool:
        with self._lock:
            path = self._meta_path(doc_id_for(key))
            if not path.is_file():
                return False
            try:
                path.unlink()
            except OSError:
                return False
            self._gc()
            return True

    # -- housekeeping ------------------------------------------------------
    def _drop_session_docs(self) -> None:
        """Unsaved documents use ephemeral session keys; drop leftovers on start."""
        changed = False
        for meta in self._all_metas():
            if str(meta.get("key", "")).startswith("session|"):
                try:
                    self._meta_path(meta["doc_id"]).unlink()
                    changed = True
                except OSError:
                    pass
        if changed:
            self._gc()

    def _blob_total(self) -> int:
        total = 0
        for path in self.blobs.glob("*/*"):
            try:
                total += path.stat().st_size
            except OSError:
                pass
        return total

    def _gc(self) -> None:
        referenced: set[str] = set()
        for meta in self._all_metas():
            for entry in meta.get("versions", []):
                referenced.add(str(entry.get("hash", "")))
        for path in self.blobs.glob("*/*"):
            if path.is_file() and path.name not in referenced and not path.name.endswith(".tmp"):
                try:
                    path.unlink()
                except OSError:
                    pass
        for folder in self.blobs.iterdir():
            if not folder.is_dir():
                continue
            try:
                if next(folder.iterdir(), None) is None:
                    folder.rmdir()
            except OSError:
                pass

    def _enforce_budget(self) -> None:
        if self._blob_total() <= self.max_total_bytes:
            return
        for _ in range(1000):
            if self._blob_total() <= self.max_total_bytes:
                break
            candidates: list[tuple[str, str, int]] = []
            for meta in self._all_metas():
                versions = meta.get("versions", [])
                if len(versions) <= 1:
                    continue
                # never drop the newest version (head) of a document
                for entry in versions[:-1]:
                    candidates.append((str(entry.get("created_at", "")), meta["doc_id"], entry["v"]))
            if not candidates:
                break
            candidates.sort()
            _, doc_id, v = candidates[0]
            meta = self._load(doc_id)
            if meta is None:
                break
            kept = [entry for entry in meta["versions"] if entry["v"] != v]
            if not kept:
                break
            meta["versions"] = kept
            self._save(meta)
        self._gc()
