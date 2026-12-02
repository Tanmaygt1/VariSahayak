import os
from dataclasses import dataclass

from dotenv import load_dotenv

load_dotenv()


def _bool(name: str, default: bool) -> bool:
    value = os.getenv(name)
    if value is None:
        return default
    return value.strip().lower() in {"1", "true", "yes", "y", "on"}


@dataclass(frozen=True)
class Settings:
    model_name: str = os.getenv("FACE_MODEL", "Facenet")
    registration_detector: str = os.getenv("FACE_REGISTRATION_DETECTOR", "opencv")
    recognition_detector: str = os.getenv("FACE_RECOGNITION_DETECTOR", "retinaface")

    match_tolerance: float = float(os.getenv("FACE_MATCH_TOLERANCE", "0.40"))
    max_content_length: int = int(os.getenv("MAX_CONTENT_LENGTH", str(12 * 1024 * 1024)))
    max_images_per_registration: int = int(os.getenv("MAX_IMAGES_PER_REGISTRATION", "5"))
    augmentations_per_photo: int = int(os.getenv("AUGMENTATIONS_PER_PHOTO", "8"))

    api_key: str = os.getenv("FACE_API_KEY", "")
    require_api_key: bool = _bool("REQUIRE_API_KEY", True)

    mongo_uri: str = os.getenv("MONGO_URI", "")
    mongo_db: str = os.getenv("MONGO_DB", "varisahayak_faces")
    mongo_collection: str = os.getenv("MONGO_COLLECTION", "face_embeddings")
    mongo_record_id_field: str = os.getenv("MONGO_RECORD_ID_FIELD", "record_id")
    mongo_server_selection_timeout_ms: int = int(os.getenv("MONGO_SERVER_SELECTION_TIMEOUT_MS", "5000"))
    mongo_connect_timeout_ms: int = int(os.getenv("MONGO_CONNECT_TIMEOUT_MS", "10000"))
    mongo_max_candidates: int = int(os.getenv("MONGO_MAX_CANDIDATES", "10000"))

    port: int = int(os.getenv("PORT", "8080"))
    log_level: str = os.getenv("LOG_LEVEL", "INFO")


settings = Settings()


def validate_startup_config() -> None:
    missing = []

    if not settings.mongo_db:
        missing.append("MONGO_DB")
    if not settings.mongo_collection:
        missing.append("MONGO_COLLECTION")
    if not settings.mongo_record_id_field:
        missing.append("MONGO_RECORD_ID_FIELD")

    if settings.require_api_key and not settings.api_key:
        missing.append("FACE_API_KEY (or set REQUIRE_API_KEY=false for a trusted private service)")

    if missing:
        raise RuntimeError(
            "Missing required environment configuration: " + ", ".join(missing)
        )
