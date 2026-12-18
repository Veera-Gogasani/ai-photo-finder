"""
AI Photo Finder — instant search server.

  1. Builds a face index of every event photo ONCE (and adds new photos every 20 minutes),
     reading the photos through the existing Cloudflare photo API — no Microsoft sign-in here.
  2. Answers selfie searches in about a second: the selfie is analysed in memory and compared
     with the index. Selfies are never written to disk.

The index (face codes + boxes, no photos) is stored on this computer only, in ./data.
Run with:  python server.py        (see Start-AI-Photo-Engine.bat for the one-click version)
"""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import httpx
import numpy as np
import uvicorn
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware

from face_engine import FaceEngine, decode_image

HERE = Path(__file__).parent
DATA = Path(os.environ.get("DATA_DIR", HERE / "data"))
PHOTO_API = os.environ.get("PHOTO_API_URL", "https://ai-photo-finder-api.gogasani2009.workers.dev").rstrip("/")
PORT = int(os.environ.get("PORT", "8765"))
ALLOWED_ORIGINS = os.environ.get("ALLOWED_ORIGINS", "https://veera-gogasani.github.io,http://localhost:5173,http://127.0.0.1:5175").split(",")
RESCAN_SECONDS = int(os.environ.get("RESCAN_SECONDS", "1200"))
WORKERS = int(os.environ.get("INDEX_WORKERS", "0"))  # 0 = automatic

# Cosine-similarity bands for ArcFace-style 512-D codes (different people sit near 0).
STRONG, LIKELY, REVIEW = 0.45, 0.33, 0.25
EXPAND_FROM = 0.55  # matches at least this sure seed the face group

DATA.mkdir(parents=True, exist_ok=True)


class _Tee:
    """Copies everything printed to the window into data/engine.log, so problems can be diagnosed."""

    def __init__(self, stream, path: Path) -> None:
        self.stream, self.file = stream, open(path, "a", encoding="utf-8", buffering=1)

    def write(self, s: str) -> int:
        try:
            self.stream.write(s)
        except Exception:
            pass
        self.file.write(s)
        return len(s)

    def flush(self) -> None:
        try:
            self.stream.flush()
        except Exception:
            pass
        self.file.flush()

    def fileno(self) -> int:
        return self.stream.fileno()

    def isatty(self) -> bool:
        try:
            return self.stream.isatty()
        except Exception:
            return False

    def __getattr__(self, name):  # encoding, errors, etc. come from the real stream
        return getattr(self.stream, name)


if __name__ == "__main__":
    import faulthandler

    sys.stdout = _Tee(sys.stdout, DATA / "engine.log")
    sys.stderr = _Tee(sys.stderr, DATA / "engine.log")
    faulthandler.enable(open(DATA / "crash.log", "a", encoding="utf-8"), all_threads=True)
    print(f"\n=== start {time.strftime('%Y-%m-%d %H:%M:%S')}  python {sys.version.split()[0]} ===", flush=True)

engine = FaceEngine()
state_lock = threading.Lock()
state = {"indexing": False, "done": 0, "total": 0, "failed": 0, "last_scan": None, "error": None, "public_url": None}


class Index:
    """Face codes for every indexed photo. Saved as data/index.npz + data/index.json."""

    def __init__(self) -> None:
        self.emb = np.zeros((0, 512), np.float32)
        self.faces: list[dict] = []  # {pid, i, box:[x,y,w,h] relative, s}
        self.photos: dict[str, dict] = {}  # pid -> {name, folderPath, w, h, n}
        self._load()

    def _load(self) -> None:
        try:
            meta = json.loads((DATA / "index.json").read_text("utf-8"))
            emb = np.load(DATA / "index.npz")["emb"].astype(np.float32)
            if meta.get("model") == engine.model_name and len(meta["faces"]) == len(emb):
                self.emb, self.faces, self.photos = emb, meta["faces"], meta["photos"]
        except Exception:
            pass

    def save(self) -> None:
        tmp = DATA / "index.tmp.npz"
        np.savez_compressed(tmp, emb=self.emb.astype(np.float16))
        tmp.replace(DATA / "index.npz")
        (DATA / "index.json").write_text(json.dumps({"model": engine.model_name, "faces": self.faces, "photos": self.photos}), "utf-8")

    def add(self, pid: str, info: dict, faces, w: int, h: int) -> None:
        with state_lock:
            self.photos[pid] = {**info, "w": w, "h": h, "n": len(faces)}
            if faces:
                self.emb = np.vstack([self.emb, np.stack([f.embedding for f in faces])])
                for i, f in enumerate(faces):
                    x, y, fw, fh = f.box
                    self.faces.append({"pid": pid, "i": i, "box": [round(x / w, 4), round(y / h, 4), round(fw / w, 4), round(fh / h, 4)], "s": round(f.score, 3)})


index = Index()


def scan_photos() -> None:
    """Indexes every photo not indexed yet. Safe to call repeatedly."""
    with state_lock:
        if state["indexing"]:
            return
        state.update(indexing=True, error=None)
    try:
        with httpx.Client(timeout=60) as http:
            listing = http.get(f"{PHOTO_API}/api/photos").json()["photos"]
            todo = [p for p in listing if p["id"] not in index.photos]
            with state_lock:
                state.update(total=len(listing), done=len(listing) - len(todo), failed=0)

            def work(p: dict) -> None:
                try:
                    r = http.get(f"{PHOTO_API}/api/thumb/{p['id']}", params={"size": "c1600x1600"})
                    if r.status_code != 200:
                        r = http.get(f"{PHOTO_API}/api/thumb/{p['id']}", params={"size": "large"})
                    r.raise_for_status()
                    img = decode_image(r.content)
                    faces = engine.analyse(img)
                    index.add(p["id"], {"name": p["name"], "folderPath": p["folderPath"]}, faces, img.shape[1], img.shape[0])
                except Exception as e:  # keep going; the photo is retried on the next scan
                    with state_lock:
                        state["failed"] += 1
                    print("skip", p.get("name"), e, flush=True)
                with state_lock:
                    state["done"] += 1
                    if state["done"] % 25 == 0:
                        index.save()
                        print(f"Indexed {state['done']} of {state['total']} photos", flush=True)

            workers = WORKERS or (2 if engine.runner == "onnxruntime" else 1)
            with ThreadPoolExecutor(workers) as pool:
                list(pool.map(work, todo))
            index.save()
    except Exception as e:
        with state_lock:
            state["error"] = str(e)
        print("scan failed:", e, flush=True)
    finally:
        with state_lock:
            state.update(indexing=False, last_scan=time.strftime("%Y-%m-%d %H:%M:%S"))


def rescan_loop() -> None:
    while True:
        scan_photos()
        time.sleep(RESCAN_SECONDS)


app = FastAPI(title="AI Photo Finder engine", docs_url=None, redoc_url=None)
app.add_middleware(CORSMiddleware, allow_origins=ALLOWED_ORIGINS, allow_methods=["GET", "POST"], allow_headers=["*"])


@app.get("/api/health")
def health():
    with state_lock:
        return {
            "ok": True,
            "model": engine.model_name,
            "indexed": len(index.photos),
            "faces": len(index.faces),
            "indexing": state["indexing"],
            "done": state["done"],
            "total": state["total"],
            "failed": state["failed"],
            "lastScan": state["last_scan"],
            "error": state["error"],
            "bands": {"strong": STRONG, "likely": LIKELY, "review": REVIEW},
        }


@app.post("/api/match")
async def match(
    selfies: list[UploadFile] = File(...),
    positives: str = Form("[]"),  # face keys "pid#i" the employee confirmed as "Me"
    negatives: str = Form("[]"),  # face keys marked "Not me"
):
    if len(selfies) > 3:
        raise HTTPException(400, "Up to 3 reference photos")
    refs = []
    for up in selfies:
        data = await up.read()
        if len(data) > 15 * 1024 * 1024:
            raise HTTPException(413, "Photo too large")
        try:
            img = decode_image(data, 1280)
        except Exception:
            raise HTTPException(400, "Could not read that photo")
        faces = engine.analyse(img, tiles=False)
        if not faces:
            raise HTTPException(422, "No face found in a reference photo. Use a clear, front-facing photo.")
        refs.append(max(faces, key=lambda f: f.box[2] * f.box[3]).embedding)
    with state_lock:
        emb, faces = index.emb, list(index.faces)
        photos = dict(index.photos)
    if not len(emb):
        return {"matches": [], "indexed": 0}
    key = {f"{f['pid']}#{f['i']}": n for n, f in enumerate(faces)}
    pos = [key[k] for k in json.loads(positives) if k in key][:50]
    neg = [key[k] for k in json.loads(negatives) if k in key][:200]
    R = np.stack(refs + [emb[p] for p in pos])
    pid_of = np.array([f["pid"] for f in faces])
    nsim = (emb @ emb[neg].T).max(axis=1) if neg else None

    def score(ref_matrix: np.ndarray) -> np.ndarray:
        s = (emb @ ref_matrix.T).max(axis=1)  # best similarity to any reference / confirmed face
        if nsim is not None:
            s = np.where(nsim > s + 0.02, -1.0, s)  # closer to a "Not me" face -> someone else
        return s

    sims = score(R)
    via = np.zeros(len(sims), dtype=bool)  # True = found through the face group
    # Face-group expansion (Google Photos / Immich style): the most confident matches become extra
    # references, so side-on or partly hidden faces that resemble your OTHER event photos are found.
    for _ in range(2):
        conf = [n for n in np.argsort(-sims)[:25] if sims[n] >= EXPAND_FROM]
        # one face per photo, and never the face already counted
        seen, extra = set(), []
        for n in conf:
            if pid_of[n] not in seen:
                seen.add(pid_of[n])
                extra.append(n)
        if len(extra) < 2:
            break
        G = emb[extra]
        g = np.sort(emb @ G.T, axis=1)[:, -2:].mean(axis=1)  # must resemble at least TWO group faces
        if nsim is not None:
            g = np.where(nsim > g + 0.02, -1.0, g)
        cand = np.minimum(g * 0.97, STRONG - 0.001)  # group evidence tops out at "likely"
        lifted = (cand > sims) & (cand >= LIKELY)  # only ever raises a score
        via |= lifted
        sims = np.where(lifted, cand, sims)
    best: dict[str, tuple[float, int]] = {}
    for n in np.nonzero(sims >= REVIEW)[0]:
        f = faces[n]
        s = float(sims[n])
        if f["pid"] not in best or s > best[f["pid"]][0]:
            best[f["pid"]] = (s, n)
    out = []
    for pid, (s, n) in best.items():
        f = faces[n]
        band = "strong" if s >= STRONG else "likely" if s >= LIKELY else "review"
        out.append({"id": pid, "face": f"{pid}#{f['i']}", "score": round(s, 4), "band": band, "box": f["box"], "faces": photos.get(pid, {}).get("n", 0), "group": bool(via[n])})
    out.sort(key=lambda m: -m["score"])
    return {"matches": out, "indexed": len(photos), "faces": len(faces)}


# ---------- public link (Cloudflare quick tunnel) + registration with the photo API ----------
def register(url: str) -> None:
    keyfile = HERE / "engine.key"
    if not keyfile.exists():
        print("No engine.key - the web app won't find this server automatically.", flush=True)
        return
    try:
        r = httpx.post(f"{PHOTO_API}/api/engine", json={"url": url}, headers={"X-Engine-Key": keyfile.read_text().strip()}, timeout=20)
        print("Registered with the web app:" if r.status_code == 200 else f"Registration failed ({r.status_code}):", url, flush=True)
    except Exception as e:
        print("Registration failed:", e, flush=True)


def start_tunnel() -> None:
    exe = shutil.which("cloudflared") or str(HERE / ("cloudflared.exe" if os.name == "nt" else "cloudflared"))
    if not Path(exe).exists():
        print("cloudflared not found - the server works on this computer only.", flush=True)
        return
    while True:
        proc = subprocess.Popen([exe, "tunnel", "--no-autoupdate", "--url", f"http://127.0.0.1:{PORT}"], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True)
        for line in proc.stdout:  # type: ignore[union-attr]
            m = re.search(r"https://[a-z0-9-]+\.trycloudflare\.com", line)
            if m and state["public_url"] != m.group(0):
                state["public_url"] = m.group(0)
                print("Public link:", m.group(0), flush=True)
                time.sleep(3)
                register(m.group(0))
        proc.wait()
        print("Tunnel stopped; restarting in 10 s", flush=True)
        time.sleep(10)


if __name__ == "__main__":
    threading.Thread(target=rescan_loop, daemon=True).start()
    if "--no-tunnel" not in sys.argv:
        threading.Thread(target=start_tunnel, daemon=True).start()
    print(f"AI Photo Finder engine on http://127.0.0.1:{PORT}  (model: {engine.model_name}, runner: {engine.runner})", flush=True)
    try:
        uvicorn.run(app, host="127.0.0.1", port=PORT, log_level="warning")
    except BaseException as e:
        import traceback

        traceback.print_exc()
        print("Engine stopped:", repr(e), flush=True)
        raise
    print("Web server stopped.", flush=True)
