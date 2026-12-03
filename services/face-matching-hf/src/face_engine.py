import base64
import binascii
import logging
from typing import Any

import cv2
import numpy as np
from deepface import DeepFace

from .config import settings

logger = logging.getLogger("varisahayak-face")


class BadImage(ValueError):
    """Input image is missing, malformed, or cannot be decoded."""


class FaceValidationError(ValueError):
    """Image does not satisfy the face-count requirement."""


MAX_SIDE = 960


def decode_image(data: bytes) -> np.ndarray:
    if not data:
        raise BadImage("Image data is empty")

    array = np.frombuffer(data, dtype=np.uint8)
    image = cv2.imdecode(array, cv2.IMREAD_COLOR)
    if image is None:
        raise BadImage("Could not decode image bytes")

    # Phone photos arrive at 2-3 megapixels. Face detection gains nothing from that, but
    # its image pyramid costs memory in proportion, which on an 8 GB laptop is the
    # difference between answering and being killed mid-request.
    longest = max(image.shape[:2])
    if longest > MAX_SIDE:
        scale = MAX_SIDE / longest
        image = cv2.resize(image, None, fx=scale, fy=scale, interpolation=cv2.INTER_AREA)

    # Preserve the behavior of the supplied prototype: face processing uses
    # grayscale converted back to 3-channel BGR.
    gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
    return cv2.cvtColor(gray, cv2.COLOR_GRAY2BGR)


def decode_base64_image(value: str) -> np.ndarray:
    if not isinstance(value, str) or not value.strip():
        raise BadImage("image_base64 is required")

    encoded = value.split(",", 1)[1] if "," in value else value
    try:
        raw = base64.b64decode(encoded, validate=True)
    except (binascii.Error, ValueError) as exc:
        raise BadImage("Invalid base64 image data") from exc

    return decode_image(raw)


def represent_faces(image: np.ndarray, detector_backend: str, enforce_detection: bool):
    try:
        return DeepFace.represent(
            img_path=image,
            model_name=settings.model_name,
            detector_backend=detector_backend,
            enforce_detection=enforce_detection,
        )
    except ValueError:
        return []


def _augment_variants(image: np.ndarray) -> list[np.ndarray]:
    h, w = image.shape[:2]
    variants: list[np.ndarray] = [
        cv2.flip(image, 1),
    ]

    for angle in (12, -12):
        matrix = cv2.getRotationMatrix2D((w / 2, h / 2), angle, 1.0)
        variants.append(
            cv2.warpAffine(
                image,
                matrix,
                (w, h),
                borderMode=cv2.BORDER_REFLECT101,
            )
        )

    variants.extend(
        [
            cv2.convertScaleAbs(image, alpha=1.0, beta=30),
            cv2.convertScaleAbs(image, alpha=1.0, beta=-30),
            cv2.convertScaleAbs(image, alpha=1.25, beta=0),
            cv2.convertScaleAbs(image, alpha=0.8, beta=0),
        ]
    )

    crop_ratio = 0.88
    ch, cw = max(1, int(h * crop_ratio)), max(1, int(w * crop_ratio))
    y0, x0 = (h - ch) // 2, (w - cw) // 2
    cropped = image[y0:y0 + ch, x0:x0 + cw]
    variants.append(cv2.resize(cropped, (w, h)))

    return variants[: settings.augmentations_per_photo]


def embeddings_for_registration(image: np.ndarray) -> list[float]:
    objects = represent_faces(
        image,
        settings.registration_detector,
        enforce_detection=True,
    )
    if not objects:
        raise FaceValidationError("Registration image must contain a detectable face")

    # Phone photos taken in a crowd often catch a bystander in the background. The
    # subject is the largest face in the frame, so register that one.
    def _area(item):
        box = item.get("facial_area", {})
        return box.get("w", 0) * box.get("h", 0)

    embeddings = [max(objects, key=_area)["embedding"]]

    for variant in _augment_variants(image):
        try:
            objects = represent_faces(
                variant,
                settings.registration_detector,
                enforce_detection=False,
            )
            if not objects:
                continue

            best = max(
                objects,
                key=lambda item: (
                    item.get("facial_area", {}).get("w", 0)
                    * item.get("facial_area", {}).get("h", 0)
                ),
            )
            embeddings.append(best["embedding"])
        except Exception as exc:  # DeepFace/OpenCV may raise several exception types.
            logger.warning("Skipping augmentation: %s", exc)

    average = np.mean(np.asarray(embeddings, dtype=np.float64), axis=0)
    return average.tolist()


def recognize(image: np.ndarray, candidates: list[dict[str, Any]]) -> dict[str, Any]:
    objects = represent_faces(
        image,
        settings.recognition_detector,
        enforce_detection=True,
    )

    matched = []
    unmatched = []

    for face in objects:
        encoding = np.asarray(face["embedding"], dtype=np.float64)
        area = face.get("facial_area") or {}

        top = int(area.get("y", 0))
        left = int(area.get("x", 0))
        right = left + int(area.get("w", 0))
        bottom = top + int(area.get("h", 0))

        best_distance = 999.0
        best = None

        for candidate in candidates:
            try:
                stored = np.asarray(candidate["embedding"], dtype=np.float64)
            except (TypeError, ValueError):
                continue

            distance = cosine_distance(stored, encoding)
            if distance < best_distance:
                best_distance = distance
                best = candidate

        location = {
            "top": top,
            "right": right,
            "bottom": bottom,
            "left": left,
        }

        if best is not None and best_distance <= settings.match_tolerance:
            ratio = min(max(best_distance / settings.match_tolerance, 0.0), 1.0)
            confidence = round((1 - ratio * 0.5) * 100, 1)

            matched.append(
                {
                    "record_id": best.get("record_id"),
                    "metadata": best.get("metadata"),
                    "confidence": confidence,
                    "distance": round(best_distance, 6),
                    "face_location": location,
                }
            )
        else:
            unmatched.append(
                {
                    "distance": None if best is None else round(best_distance, 6),
                    "face_location": location,
                }
            )

    return {
        "matched": matched,
        "unmatched": unmatched,
        "total_faces_detected": len(objects),
    }


def cosine_distance(a: np.ndarray, b: np.ndarray) -> float:
    if a.shape != b.shape:
        return 999.0

    norm_a = np.linalg.norm(a)
    norm_b = np.linalg.norm(b)
    if norm_a == 0 or norm_b == 0:
        return 999.0

    return float(1.0 - (np.dot(a, b) / (norm_a * norm_b)))


def warm_up() -> None:
    logger.info("Loading %s model...", settings.model_name)
    DeepFace.build_model(settings.model_name)
    logger.info("Face model loaded")
