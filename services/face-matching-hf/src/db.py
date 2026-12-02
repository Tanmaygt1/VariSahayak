import json
import logging
import os
import threading
from datetime import datetime, timezone
from typing import Any

from pymongo import ASCENDING, MongoClient
from pymongo.errors import PyMongoError

from .config import settings

logger = logging.getLogger("varisahayak-face.db")


class DatabaseError(RuntimeError):
    pass


class MongoFaceRepository:
    """MongoDB repository dedicated to face embeddings.

    MongoDB is intentionally external to the main VARI Sahayak application.
    The service stores one document per application record and never stores
    raw face images.
    """

    def __init__(self) -> None:
        try:
            self.client = MongoClient(
                settings.mongo_uri,
                serverSelectionTimeoutMS=settings.mongo_server_selection_timeout_ms,
                connectTimeoutMS=settings.mongo_connect_timeout_ms,
            )
            self.db = self.client[settings.mongo_db]
            self.collection = self.db[settings.mongo_collection]
            self.collection.create_index(
                [(settings.mongo_record_id_field, ASCENDING)], unique=True
            )
            logger.info(
                "MongoDB repository configured: db=%s collection=%s",
                settings.mongo_db,
                settings.mongo_collection,
            )
        except Exception as exc:
            raise DatabaseError("Could not initialize MongoDB repository") from exc

    def health(self) -> bool:
        try:
            self.client.admin.command("ping")
            return True
        except PyMongoError as exc:
            raise DatabaseError("Could not reach MongoDB") from exc

    def get_candidates(
        self, record_ids: list[str] | None = None, photo_type: str | None = None
    ) -> list[dict[str, Any]]:
        query: dict[str, Any] = {}
        if record_ids:
            query[settings.mongo_record_id_field] = {"$in": [str(x) for x in record_ids]}
        if photo_type is not None:
            query["photo_type"] = photo_type

        projection = {
            "_id": 0,
            settings.mongo_record_id_field: 1,
            "embedding": 1,
            "metadata": 1,
            "photo_type": 1,
        }

        try:
            rows = self.collection.find(query, projection).limit(settings.mongo_max_candidates)
            candidates: list[dict[str, Any]] = []
            for row in rows:
                embedding = row.get("embedding")
                if not isinstance(embedding, list) or not embedding:
                    continue
                candidates.append(
                    {
                        "record_id": str(row.get(settings.mongo_record_id_field)),
                        "embedding": embedding,
                        "metadata": row.get("metadata"),
                        "photo_type": row.get("photo_type"),
                    }
                )
            return candidates
        except PyMongoError as exc:
            logger.error("Failed to load face candidates: %s", exc)
            raise DatabaseError("Could not read face embeddings from MongoDB") from exc

    def upsert_embedding(
        self,
        record_id: str,
        embedding: list[float],
        metadata: Any = None,
        photo_type: str | None = None,
    ) -> str:
        if not record_id:
            raise DatabaseError("record_id is required")

        document = {
            settings.mongo_record_id_field: str(record_id),
            "embedding": [float(value) for value in embedding],
            "embedding_model": settings.model_name,
            "updated_at": datetime.now(timezone.utc),
        }
        if metadata is not None:
            document["metadata"] = metadata
        if photo_type is not None:
            document["photo_type"] = photo_type

        try:
            result = self.collection.update_one(
                {settings.mongo_record_id_field: str(record_id)},
                {"$set": document, "$setOnInsert": {"created_at": datetime.now(timezone.utc)}},
                upsert=True,
            )
            return "updated" if result.matched_count else "inserted"
        except PyMongoError as exc:
            logger.error("Failed to store embedding for %s: %s", record_id, exc)
            raise DatabaseError("Could not save face embedding to MongoDB") from exc


class LocalFaceRepository:
    """Single-file JSON store used when no MongoDB is configured (free hosting).

    Same three methods as MongoFaceRepository. Holds only record ids, embeddings and the
    id/enum metadata process-face sends, never images. Needs a single gunicorn worker.
    """

    def __init__(self, path: str) -> None:
        self.path = path
        self.lock = threading.Lock()
        self.rows: dict[str, dict[str, Any]] = {}
        try:
            os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
            if os.path.exists(path):
                with open(path, encoding="utf-8") as fh:
                    self.rows = json.load(fh)
        except (OSError, ValueError) as exc:
            logger.warning("Starting with an empty local face store: %s", exc)
            self.rows = {}
        logger.info("Local face store at %s (%d records)", path, len(self.rows))

    def health(self) -> bool:
        return True

    def get_candidates(
        self, record_ids: list[str] | None = None, photo_type: str | None = None
    ) -> list[dict[str, Any]]:
        wanted = {str(x) for x in record_ids} if record_ids else None
        with self.lock:
            rows = list(self.rows.values())
        out = []
        for row in rows:
            if wanted is not None and row["record_id"] not in wanted:
                continue
            if photo_type is not None and row.get("photo_type") != photo_type:
                continue
            out.append({k: row.get(k) for k in ("record_id", "embedding", "metadata", "photo_type")})
        return out[: settings.mongo_max_candidates]

    def upsert_embedding(
        self,
        record_id: str,
        embedding: list[float],
        metadata: Any = None,
        photo_type: str | None = None,
    ) -> str:
        if not record_id:
            raise DatabaseError("record_id is required")
        row = {
            "record_id": str(record_id),
            "embedding": [float(v) for v in embedding],
            "embedding_model": settings.model_name,
            "metadata": metadata,
            "photo_type": photo_type,
            "updated_at": datetime.now(timezone.utc).isoformat(),
        }
        with self.lock:
            existed = str(record_id) in self.rows
            self.rows[str(record_id)] = row
            try:
                tmp = self.path + ".tmp"
                with open(tmp, "w", encoding="utf-8") as fh:
                    json.dump(self.rows, fh)
                os.replace(tmp, self.path)
            except OSError as exc:
                raise DatabaseError("Could not save face embedding locally") from exc
        return "updated" if existed else "inserted"


def make_repository():
    """MongoDB when MONGO_URI is set, otherwise the local JSON store."""
    if settings.mongo_uri:
        return MongoFaceRepository()
    return LocalFaceRepository(os.getenv("FACE_STORE_PATH", "/tmp/face-store/faces.json"))
