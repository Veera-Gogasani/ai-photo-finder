"""
Cloud face index — runs in GitHub Actions (see .github/workflows/face-index.yml).

Reads the event photos through the Cloudflare photo API, finds every face (YuNet + tiles), turns each
into a 512-number code with the compressed AuraFace model, and uploads the codes (not the photos)
to the Cloudflare photo API. Incremental: only photos not indexed yet are processed, so the hourly
run takes seconds once the folder is done. The web app downloads this index and compares a
colleague's selfie with it in the browser, using the very same model file.

Env: PHOTO_API_URL, ENGINE_KEY (GitHub secret), MODEL_DIR (public/engine), TIME_BUDGET_MIN.
"""
from __future__ import annotations

import base64
import json
import os
import sys
import time

import httpx
import numpy as np

os.environ.setdefault("MODEL_DIR", os.path.join(os.path.dirname(__file__), "..", "public", "engine"))
os.environ.setdefault("RECOGNISER_FILE", "auraface_int8.onnx")
from face_engine import FaceEngine, decode_image  # noqa: E402

API = (os.environ.get("PHOTO_API_URL") or "https://ai-photo-finder-api.gogasani2009.workers.dev").rstrip("/")
KEY = os.environ.get("ENGINE_KEY", "")
BUDGET = float(os.environ.get("TIME_BUDGET_MIN", "100")) * 60
MODEL = "auraface_int8_v1"


def pack(emb: np.ndarray) -> tuple[str, str]:
    """Per-face int8 codes (4x smaller than float32; error far below matching precision)."""
    scale = np.maximum(np.abs(emb).max(axis=1), 1e-8) / 127.0
    q = np.round(emb / scale[:, None]).clip(-127, 127).astype(np.int8)
    return base64.b64encode(q.tobytes()).decode(), base64.b64encode(scale.astype(np.float32).tobytes()).decode()


def unpack(emb_b64: str, scale_b64: str) -> np.ndarray:
    q = np.frombuffer(base64.b64decode(emb_b64), dtype=np.int8).reshape(-1, 512).astype(np.float32)
    return q * np.frombuffer(base64.b64decode(scale_b64), dtype=np.float32)[:, None]


def auth_headers() -> dict:
    """In GitHub Actions: a fresh GitHub identity token (no stored secret). Elsewhere: the engine key."""
    url, tok = os.environ.get("ACTIONS_ID_TOKEN_REQUEST_URL"), os.environ.get("ACTIONS_ID_TOKEN_REQUEST_TOKEN")
    if url and tok:
        r = httpx.get(url, params={"audience": "ai-photo-finder-api"}, headers={"Authorization": f"bearer {tok}"}, timeout=30)
        r.raise_for_status()
        return {"Authorization": f"Bearer {r.json()['value']}"}
    return {"X-Engine-Key": KEY}


def main() -> int:
    if not KEY and not os.environ.get("ACTIONS_ID_TOKEN_REQUEST_URL"):
        print("No ENGINE_KEY and not running in GitHub Actions with id-token permission", file=sys.stderr)
        return 1
    t0 = time.time()
    eng = FaceEngine()
    print(f"model {eng.model_name}, runner {eng.runner}, normalisation {eng.mean}/{eng.std}", flush=True)
    http = httpx.Client(timeout=90)
    listing = http.get(f"{API}/api/photos").json()["photos"]
    ids = {p["id"] for p in listing}

    # Existing index (keep photos that still exist; restart if the model changed).
    photos: dict[str, int] = {}
    faces: list[list] = []
    emb = np.zeros((0, 512), np.float32)
    r = http.get(f"{API}/api/faceindex")
    had_index = r.status_code == 200
    if had_index:
        old = r.json()
        if old.get("model") == MODEL:
            e = unpack(old["emb"], old["scale"])
            keep = [n for n, f in enumerate(old["faces"]) if f[0] in ids]
            faces = [old["faces"][n] for n in keep]
            emb = e[keep] if keep else emb
            photos = {k: v for k, v in old["photos"].items() if k in ids}
    todo = [p for p in listing if p["id"] not in photos]
    print(f"{len(listing)} photos, {len(photos)} already indexed, {len(todo)} to do", flush=True)

    def upload() -> None:
        e64, s64 = pack(emb) if len(emb) else ("", "")
        body = json.dumps({"v": 1, "model": MODEL, "updatedAt": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
                           "total": len(listing), "photos": photos, "faces": faces, "emb": e64, "scale": s64}, separators=(",", ":"))
        meta = json.dumps({"model": MODEL, "photos": len(photos), "faces": len(faces), "total": len(listing)})
        res = http.post(f"{API}/api/faceindex", content=body.encode(), headers={**auth_headers(), "X-Index-Meta": meta, "Content-Type": "application/json"})
        print(f"uploaded {len(photos)} photos / {len(faces)} faces ({len(body)/1e6:.1f} MB): {res.status_code}", flush=True)
        res.raise_for_status()

    done_since_upload = 0
    for k, p in enumerate(todo, 1):
        if time.time() - t0 > BUDGET:
            print("time budget reached; the next run continues", flush=True)
            break
        try:
            r = http.get(f"{API}/api/thumb/{p['id']}", params={"size": "c1600x1600"})
            if r.status_code != 200:
                r = http.get(f"{API}/api/thumb/{p['id']}", params={"size": "large"})
            r.raise_for_status()
            img = decode_image(r.content)
            found = eng.analyse(img)
            h, w = img.shape[:2]
            for f in found:
                x, y, fw, fh = f.box
                faces.append([p["id"], round(x / w, 4), round(y / h, 4), round(fw / w, 4), round(fh / h, 4)])
            if found:
                emb = np.vstack([emb, np.stack([f.embedding for f in found])])
            photos[p["id"]] = len(found)
            done_since_upload += 1
        except Exception as ex:  # retried on the next run
            print("skip", p.get("name"), ex, flush=True)
        if k % 25 == 0:
            print(f"{k}/{len(todo)}  ({(time.time()-t0)/k:.1f}s per photo)", flush=True)
        if done_since_upload >= 100:
            upload()
            done_since_upload = 0
    if done_since_upload or not had_index:
        upload()
    return 0


if __name__ == "__main__":
    sys.exit(main())
