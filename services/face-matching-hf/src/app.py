import logging
import time
from functools import wraps
from typing import Callable

from flask import Flask, jsonify, request

from .config import settings, validate_startup_config
from .db import DatabaseError, make_repository
from .face_engine import BadImage, FaceValidationError, decode_base64_image, decode_image, embeddings_for_registration, recognize, warm_up

logging.basicConfig(
    level=getattr(logging, settings.log_level.upper(), logging.INFO),
    format="%(asctime)s %(levelname)s %(name)s %(message)s",
)
logger = logging.getLogger("varisahayak-face")

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = settings.max_content_length

repo = make_repository()


def require_api_key(view: Callable):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not settings.require_api_key:
            return view(*args, **kwargs)

        supplied = request.headers.get("X-API-Key", "")
        if not supplied or supplied != settings.api_key:
            return jsonify({"error": "Unauthorized"}), 401

        return view(*args, **kwargs)

    return wrapped


def _read_image() :
    content_type = request.content_type or ""

    if content_type.startswith("multipart/form-data"):
        uploaded = request.files.get("image")
        if uploaded is None:
            raise BadImage("multipart field 'image' is required")
        return decode_image(uploaded.read())

    data = request.get_json(silent=True) or {}
    encoded = data.get("image_base64") or data.get("image")
    return decode_base64_image(encoded)


@app.errorhandler(413)
def payload_too_large(_error):
    return jsonify({"error": "Image payload is too large"}), 413


@app.errorhandler(Exception)
def unhandled_error(error):
    logger.exception("Unhandled request error")
    return jsonify({"error": "Internal server error"}), 500


@app.get("/")
def root():
    return jsonify(
        {
            "service": "VARI Sahayak Face Recognition Service",
            "version": "1.0.0",
            "ui": False,
        }
    )


@app.get("/health")
def health():
    started = time.perf_counter()
    try:
        repo.health()
        db_ok = True
    except DatabaseError:
        db_ok = False

    return jsonify(
        {
            "status": "ok" if db_ok else "degraded",
            "model": settings.model_name,
            "database": ("mongodb" if settings.mongo_uri else "local") if db_ok else "unavailable",
            "latency_ms": round((time.perf_counter() - started) * 1000, 2),
        }
    ), (200 if db_ok else 503)


@app.post("/v1/face/register")
@require_api_key
def register_face():
    """Generate one averaged embedding and attach it to an existing app row.

    Request:
      multipart/form-data:
        record_id=<existing row id>
        image=<file> (repeatable field)
        metadata=<optional JSON string>

    Or JSON:
      {
        "record_id": "...",
        "images": ["data:image/jpeg;base64,..."],
        "metadata": {...}
      }

    The API stores only the embedding; raw images are not persisted.
    """
    content_type = request.content_type or ""
    metadata = None

    photo_type = None
    if content_type.startswith("multipart/form-data"):
        record_id = (request.form.get("record_id") or "").strip()
        metadata_raw = request.form.get("metadata")
        if metadata_raw:
            try:
                import json
                metadata = json.loads(metadata_raw)
            except json.JSONDecodeError:
                return jsonify({"error": "metadata must be valid JSON"}), 400

        photo_type = request.form.get("photo_type")
        files = request.files.getlist("image")
        if not record_id:
            return jsonify({"error": "record_id is required"}), 400
        if not files:
            return jsonify({"error": "At least one image is required"}), 400

        if len(files) > settings.max_images_per_registration:
            return jsonify({"error": f"Maximum {settings.max_images_per_registration} images per registration"}), 400

        images = [decode_image(f.read()) for f in files]
    else:
        data = request.get_json(silent=True) or {}
        record_id = str(data.get("record_id") or "").strip()
        encoded_images = data.get("images") or []
        if not isinstance(encoded_images, list):
            return jsonify({"error": "images must be an array"}), 400
        if len(encoded_images) > settings.max_images_per_registration:
            return jsonify({"error": f"Maximum {settings.max_images_per_registration} images per registration"}), 400
        if not record_id or not encoded_images:
            return jsonify({"error": "record_id and images are required"}), 400
        metadata = data.get("metadata")
        photo_type = data.get("photo_type")
        images = [decode_base64_image(value) for value in encoded_images]

    embeddings = []
    rejected = 0

    for image in images:
        try:
            embeddings.append(embeddings_for_registration(image))
        except FaceValidationError:
            rejected += 1
        except Exception as exc:
            logger.warning("Registration image failed: %s", exc)
            rejected += 1

    if not embeddings:
        return jsonify(
            {
                "error": "No valid single-face image was found",
                "images_rejected": rejected,
            }
        ), 400

    # Average the per-photo averaged embeddings, preserving the prototype's
    # behavior while allowing 1-5 reference images.
    import numpy as np
    final_embedding = np.mean(np.asarray(embeddings, dtype=np.float64), axis=0).tolist()

    try:
        operation = repo.upsert_embedding(record_id, final_embedding, metadata, photo_type=photo_type)
    except DatabaseError as exc:
        return jsonify({"error": str(exc)}), 503

    return jsonify(
        {
            "record_id": record_id,
            "operation": operation,
            "images_used": len(embeddings),
            "images_rejected": rejected,
            "embedding_model": settings.model_name,
            "stored_raw_image": False,
        }
    )


@app.post("/v1/face/match")
@require_api_key
def match_faces():
    """Detect faces and match them against embeddings stored in the app DB.

    Optional JSON fields:
      record_ids: array of row IDs to limit candidate search
      threshold: override distance threshold for this request
      top_k: maximum matches returned per detected face
    """
    image = _read_image()
    data = (request.get_json(silent=True) or {}) if not (request.content_type or "").startswith("multipart/form-data") else {}

    record_ids = data.get("record_ids")
    if record_ids is not None and not isinstance(record_ids, list):
        return jsonify({"error": "record_ids must be an array"}), 400

    photo_type = data.get("photo_type")

    try:
        candidates = repo.get_candidates(record_ids, photo_type=photo_type)
        result = recognize(image, candidates)
    except DatabaseError as exc:
        return jsonify({"error": str(exc)}), 503
    except BadImage as exc:
        return jsonify({"error": str(exc)}), 400

    return jsonify(
        {
            **result,
            "match_tolerance": settings.match_tolerance,
            "candidate_count": len(candidates),
            "embedding_model": settings.model_name,
        }
    )


@app.post("/v1/face/detect")
@require_api_key
def detect_faces():
    """Optional diagnostic endpoint: returns face locations only, never embeddings."""
    image = _read_image()

    from .face_engine import represent_faces

    objects = represent_faces(
        image,
        settings.recognition_detector,
        enforce_detection=False,
    )

    faces = []
    for index, obj in enumerate(objects, start=1):
        area = obj.get("facial_area") or {}
        faces.append(
            {
                "face_index": index,
                "face_location": {
                    "top": int(area.get("y", 0)),
                    "left": int(area.get("x", 0)),
                    "right": int(area.get("x", 0) + area.get("w", 0)),
                    "bottom": int(area.get("y", 0) + area.get("h", 0)),
                },
            }
        )

    return jsonify({"total_faces_detected": len(faces), "faces": faces})


if __name__ == "__main__":
    validate_startup_config()
    warm_up()
    app.run(host="0.0.0.0", port=settings.port, debug=False, threaded=True)
