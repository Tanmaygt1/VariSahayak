# VARI Sahayak face-matching service for a free Hugging Face Docker Space (CPU basic).
# Same API as the Cloud Run build (/v1/face/register, /match, /detect with X-API-Key).
FROM python:3.10-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PIP_NO_CACHE_DIR=1 \
    TF_CPP_MIN_LOG_LEVEL=2 \
    TF_USE_LEGACY_KERAS=1 \
    PORT=7860 \
    DEEPFACE_HOME=/home/user \
    FACE_STORE_PATH=/home/user/store/faces.json

RUN apt-get update \
    && apt-get install -y --no-install-recommends libglib2.0-0 libgl1 libgomp1 ca-certificates \
    && rm -rf /var/lib/apt/lists/*

# Spaces run the container as uid 1000.
RUN useradd -m -u 1000 user
WORKDIR /home/user/app

COPY requirements.txt .
RUN pip install --upgrade pip && pip install -r requirements.txt

COPY --chown=user . .
USER user

# Bake both model weights into the image so the first request does not download them.
RUN python -c "from deepface import DeepFace; import numpy as np; \
DeepFace.build_model('Facenet'); \
DeepFace.extract_faces(np.zeros((160,160,3),dtype='uint8'), detector_backend='retinaface', enforce_detection=False)"

EXPOSE 7860
CMD ["gunicorn", "-c", "gunicorn.conf.py", "wsgi:app"]
