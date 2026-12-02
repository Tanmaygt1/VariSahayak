---
title: VARI Sahayak Face Matching
emoji: 🙏
colorFrom: indigo
colorTo: yellow
sdk: docker
app_port: 7860
pinned: false
---

Face-matching service for the VARI Sahayak Lost & Found desk. Called only by the
`process-face` Supabase edge function with an `X-API-Key` header.

Space secret: `FACE_API_KEY`. Without `MONGO_URI` it keeps embeddings in a local JSON file
(no images are stored), which resets if the Space is rebuilt.
