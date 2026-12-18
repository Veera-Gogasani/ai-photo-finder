"""
AI Photo Finder — server face engine.

  Detector   : OpenCV YuNet (MIT licence) — fast, finds small faces, gives 5 landmarks.
               Large photos are also checked in overlapping tiles so faces at the back of
               group photos are not missed.
  Recogniser : AuraFace v1 (Apache-2.0, ArcFace-style ResNet-100, 512-D) — allowed for
               commercial use. Faces are aligned on 5 points to the standard 112x112 ArcFace
               template; each face is read normally and mirrored, and the two are averaged.

Any ArcFace-compatible ONNX model works (set RECOGNISER_FILE). Similarity is cosine (−1..1).
"""
from __future__ import annotations

import os
import threading
import urllib.request
from dataclasses import dataclass
from pathlib import Path

import cv2
import numpy as np

try:  # onnxruntime is faster; OpenCV's own runner is the fallback (works on every Python version)
    import onnxruntime as ort

    ort.set_default_logger_severity(3)  # hide harmless shape warnings
except Exception:  # pragma: no cover
    ort = None

MODEL_DIR = Path(os.environ.get("MODEL_DIR", Path(__file__).parent / "models"))
YUNET_FILE = "face_detection_yunet_2023mar.onnx"
YUNET_URL = "https://github.com/opencv/opencv_zoo/raw/main/models/face_detection_yunet/" + YUNET_FILE
RECOGNISER_FILE = os.environ.get("RECOGNISER_FILE", "auraface_glintr100.onnx")
RECOGNISER_URL = os.environ.get("RECOGNISER_URL", "https://huggingface.co/fal/AuraFace-v1/resolve/main/glintr100.onnx")

# Standard ArcFace 112x112 five-point template (eyes, nose tip, mouth corners).
ARCFACE_TEMPLATE = np.array(
    [[38.2946, 51.6963], [73.5318, 51.5014], [56.0252, 71.7366], [41.5493, 92.3655], [70.7299, 92.2041]],
    dtype=np.float32,
)


@dataclass
class Face:
    box: tuple[float, float, float, float]  # x, y, w, h in pixels
    score: float
    landmarks: np.ndarray  # (5, 2)
    embedding: np.ndarray  # (512,) L2-normalised


def _download(url: str, dest: Path) -> None:
    dest.parent.mkdir(parents=True, exist_ok=True)
    tmp = dest.with_suffix(dest.suffix + ".part")
    print(f"Downloading {dest.name} ...", flush=True)
    urllib.request.urlretrieve(url, tmp)
    tmp.replace(dest)


def _iou(a: np.ndarray, b: np.ndarray) -> float:
    ax2, ay2, bx2, by2 = a[0] + a[2], a[1] + a[3], b[0] + b[2], b[1] + b[3]
    iw = max(0.0, min(ax2, bx2) - max(a[0], b[0]))
    ih = max(0.0, min(ay2, by2) - max(a[1], b[1]))
    inter = iw * ih
    union = a[2] * a[3] + b[2] * b[3] - inter
    return inter / union if union > 0 else 0.0


class FaceEngine:
    def __init__(self, det_threshold: float = 0.6, threads: int | None = None) -> None:
        self.det_threshold = det_threshold
        self._lock = threading.Lock()
        self._local = threading.local()
        yunet = MODEL_DIR / YUNET_FILE
        rec = MODEL_DIR / RECOGNISER_FILE
        if not yunet.exists():
            _download(YUNET_URL, yunet)
        if not rec.exists():
            _download(RECOGNISER_URL, rec)
        self.yunet_path = str(yunet)
        self.rec = None
        if ort is not None and os.environ.get("RUNNER", "auto") != "opencv":
            opts = ort.SessionOptions()
            opts.intra_op_num_threads = threads or max(1, (os.cpu_count() or 4))
            opts.graph_optimization_level = ort.GraphOptimizationLevel.ORT_ENABLE_ALL
            self.rec = ort.InferenceSession(str(rec), opts, providers=["CPUExecutionProvider"])
            self.rec_input = self.rec.get_inputs()[0].name
        self.cv_rec = None if self.rec is not None else cv2.dnn.readNetFromONNX(str(rec))
        self.cv_lock = threading.Lock()
        self.runner = "onnxruntime" if self.rec is not None else "opencv"
        self.mean, self.std = self._normalisation(str(rec))
        self.model_name = Path(rec).stem

    @staticmethod
    def _normalisation(path: str) -> tuple[float, float]:
        """ArcFace exports either expect raw 0..255 pixels (normalisation built into the model,
        as in some MXNet-converted models) or (x − 127.5) / 127.5 (AuraFace glintr100, buffalo_l).
        Detected the way InsightFace does it: Sub and Mul nodes at the very start of the graph."""
        forced = os.environ.get("REC_NORMALISE")
        if forced == "raw":
            return 0.0, 1.0
        if forced == "scaled":
            return 127.5, 127.5
        try:
            import onnx

            names = [n.name for n in onnx.load(path, load_external_data=False).graph.node[:8]]
            sub = any(n.startswith(("Sub", "_minus")) for n in names)
            mul = any(n.startswith(("Mul", "_mul")) for n in names)
            return (0.0, 1.0) if (sub and mul) else (127.5, 127.5)
        except Exception:
            # No onnx package: standard ArcFace exports (AuraFace glintr100, buffalo_l) take scaled input.
            return 127.5, 127.5

    def _detector(self, w: int, h: int):
        det = getattr(self._local, "det", None)
        if det is None:
            det = cv2.FaceDetectorYN.create(self.yunet_path, "", (320, 320), self.det_threshold, 0.3, 5000)
            self._local.det = det
        det.setInputSize((w, h))
        return det

    def _detect_region(self, img: np.ndarray, max_side: int, ox: int = 0, oy: int = 0) -> list[np.ndarray]:
        h, w = img.shape[:2]
        if min(h, w) < 24:
            return []
        s = min(1.0, max_side / max(h, w))
        small = cv2.resize(img, (max(32, round(w * s)), max(32, round(h * s))), interpolation=cv2.INTER_AREA) if s < 1 else img
        _, rows = self._detector(small.shape[1], small.shape[0]).detect(small)
        out = []
        if rows is None:
            return out
        for r in rows:
            r = r.astype(np.float32).copy()
            r[:14] /= s
            r[0] += ox
            r[1] += oy
            r[4:14:2] += ox  # landmark x
            r[5:14:2] += oy  # landmark y
            if r[2] >= 18 and r[3] >= 18:  # smaller faces can't be recognised reliably
                out.append(r)
        return out

    def detect(self, bgr: np.ndarray, tiles: bool = True) -> list[np.ndarray]:
        h, w = bgr.shape[:2]
        rows = self._detect_region(bgr, 1280)
        if tiles and max(h, w) >= 1000:
            cols = 3 if w >= 2400 else 2
            rws = 3 if h >= 2400 else (2 if h >= 1000 else 1)
            tw, th = w / cols, h / rws
            px, py = int(tw * 0.2), int(th * 0.2)
            for gy in range(rws):
                for gx in range(cols):
                    x1, y1 = max(0, int(gx * tw) - px), max(0, int(gy * th) - py)
                    x2, y2 = min(w, int((gx + 1) * tw) + px), min(h, int((gy + 1) * th) + py)
                    rows += self._detect_region(bgr[y1:y2, x1:x2], 960, x1, y1)
        rows.sort(key=lambda r: float(r[14]), reverse=True)
        kept: list[np.ndarray] = []
        for r in rows:
            cx, cy = r[0] + r[2] / 2, r[1] + r[3] / 2
            if any(_iou(r, k) > 0.35 or (k[0] <= cx <= k[0] + k[2] and k[1] <= cy <= k[1] + k[3]) for k in kept):
                continue
            kept.append(r)
        return kept

    def _align(self, bgr: np.ndarray, lm: np.ndarray) -> np.ndarray:
        m, _ = cv2.estimateAffinePartial2D(lm.astype(np.float32), ARCFACE_TEMPLATE, method=cv2.LMEDS)
        if m is None:
            raise ValueError("alignment failed")
        return cv2.warpAffine(bgr, m, (112, 112), flags=cv2.INTER_LINEAR, borderValue=0)

    def embed_chips(self, chips: list[np.ndarray], flip: bool = True) -> np.ndarray:
        """Embeds aligned 112x112 BGR chips; with flip, averages normal + mirrored views."""
        if not chips:
            return np.zeros((0, 512), np.float32)
        rgb = [cv2.cvtColor(c, cv2.COLOR_BGR2RGB) for c in chips]
        batch = rgb + ([cv2.flip(c, 1) for c in rgb] if flip else [])
        x = (np.stack(batch).astype(np.float32) - self.mean) / self.std
        x = np.transpose(x, (0, 3, 1, 2))
        feats = []
        step = 32 if self.rec is not None else 8  # OpenCV's runner uses far more memory per batch
        for i in range(0, len(x), step):
            chunk = np.ascontiguousarray(x[i : i + step])
            if self.rec is not None:
                feats.append(self.rec.run(None, {self.rec_input: chunk})[0])
            else:
                with self.cv_lock:
                    self.cv_rec.setInput(chunk)
                    feats.append(self.cv_rec.forward().reshape(len(chunk), -1))
        f = np.concatenate(feats).astype(np.float32)
        f /= np.maximum(1e-8, np.linalg.norm(f, axis=1, keepdims=True))
        if flip:
            n = len(chips)
            f = f[:n] + f[n:]
            f /= np.maximum(1e-8, np.linalg.norm(f, axis=1, keepdims=True))
        return f

    def analyse(self, bgr: np.ndarray, tiles: bool = True, flip: bool = True) -> list[Face]:
        rows = self.detect(bgr, tiles)
        chips, ok = [], []
        for r in rows:
            try:
                chips.append(self._align(bgr, r[4:14].reshape(5, 2)))
                ok.append(r)
            except Exception:
                continue
        embs = self.embed_chips(chips, flip)
        return [
            Face(box=(float(r[0]), float(r[1]), float(r[2]), float(r[3])), score=float(r[14]), landmarks=r[4:14].reshape(5, 2), embedding=e)
            for r, e in zip(ok, embs)
        ]


def decode_image(data: bytes, max_side: int = 1600) -> np.ndarray:
    """Decodes JPEG/PNG/WEBP/HEIC bytes, honours EXIF rotation, returns BGR ≤ max_side."""
    from io import BytesIO

    from PIL import Image, ImageOps

    try:
        import pillow_heif  # type: ignore

        pillow_heif.register_heif_opener()
    except Exception:
        pass
    im = ImageOps.exif_transpose(Image.open(BytesIO(data))).convert("RGB")
    s = min(1.0, max_side / max(im.size))
    if s < 1:
        im = im.resize((round(im.width * s), round(im.height * s)), Image.LANCZOS)
    return cv2.cvtColor(np.asarray(im), cv2.COLOR_RGB2BGR)
