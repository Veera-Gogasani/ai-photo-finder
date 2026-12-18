"""
Compresses the AuraFace recogniser for browsers: 32-bit -> 8-bit weights (about 4x smaller),
calibrated on aligned face chips, then checks the compressed model still agrees with the full one.
Usage: python quantize_model.py <full.onnx> <out.onnx> <calibration image dir>
"""
import sys
from pathlib import Path

import cv2
import numpy as np
from onnxruntime.quantization import CalibrationDataReader, QuantFormat, QuantType, quantize_static
from onnxruntime.quantization.shape_inference import quant_pre_process

from face_engine import ARCFACE_TEMPLATE, FaceEngine, decode_image


def chips_from(folder: Path, engine: FaceEngine, limit: int = 400) -> list[np.ndarray]:
    out = []
    for p in sorted(folder.iterdir()):
        if p.suffix.lower() not in (".jpg", ".jpeg", ".png"):
            continue
        img = decode_image(p.read_bytes())
        for r in engine.detect(img):
            m, _ = cv2.estimateAffinePartial2D(r[4:14].reshape(5, 2), ARCFACE_TEMPLATE, method=cv2.LMEDS)
            if m is None:
                continue
            chip = cv2.cvtColor(cv2.warpAffine(img, m, (112, 112)), cv2.COLOR_BGR2RGB)
            out += [chip, cv2.flip(chip, 1)]
        if len(out) >= limit:
            break
    return out


def to_input(chips: list[np.ndarray]) -> np.ndarray:
    x = (np.stack(chips).astype(np.float32) - 127.5) / 127.5
    return np.ascontiguousarray(np.transpose(x, (0, 3, 1, 2)))


class Reader(CalibrationDataReader):
    def __init__(self, chips, name):
        self.items = iter([{name: to_input([c])} for c in chips])

    def get_next(self):
        return next(self.items, None)


def main(full: str, out: str, calib_dir: str) -> None:
    import onnxruntime as ort

    eng = FaceEngine()
    chips = chips_from(Path(calib_dir), eng)
    print("calibration chips:", len(chips))
    name = ort.InferenceSession(full, providers=["CPUExecutionProvider"]).get_inputs()[0].name
    import onnx
    from onnx import version_converter

    up = out + ".op13.onnx"
    onnx.save(version_converter.convert_version(onnx.load(full), 13), up)  # per-channel needs opset 13
    pre = out + ".pre.onnx"
    quant_pre_process(up, pre, skip_symbolic_shape=True)
    Path(up).unlink(missing_ok=True)
    quantize_static(pre, out, Reader(chips, name), quant_format=QuantFormat.QDQ, per_channel=True,
                    weight_type=QuantType.QInt8, activation_type=QuantType.QUInt8)
    Path(pre).unlink(missing_ok=True)
    # Agreement check: cosine between full and compressed codes for the same faces.
    a = ort.InferenceSession(full, providers=["CPUExecutionProvider"])
    b = ort.InferenceSession(out, providers=["CPUExecutionProvider"])
    x = to_input(chips[::2][:60])
    fa = a.run(None, {name: x})[0]
    fb = b.run(None, {name: x})[0]
    fa /= np.linalg.norm(fa, axis=1, keepdims=True)
    fb /= np.linalg.norm(fb, axis=1, keepdims=True)
    agree = (fa * fb).sum(1)
    print(f"size {Path(out).stat().st_size/1e6:.1f} MB  agreement min {agree.min():.3f} mean {agree.mean():.3f}")


if __name__ == "__main__":
    main(*sys.argv[1:4])
