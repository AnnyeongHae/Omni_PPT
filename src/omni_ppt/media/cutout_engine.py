"""Zero-Token Local Cutout (rembg/ONNX with NumPy Soft-Matting Fallback), Padded Autocrop & 3-BG Halo Check."""

from __future__ import annotations

import hashlib
import importlib
import time
from pathlib import Path
from typing import Any

import numpy as np
from PIL import Image


def _file_sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()[:16]


def _numpy_studio_cutout(im_rgb: Image.Image, threshold: float = 22.0, feather: float = 18.0) -> Image.Image:
    """Deterministic 0-token studio-background cutout using border color estimation and soft alpha feathering."""
    arr = np.asarray(im_rgb.convert("RGB"), dtype=np.float32)
    border = np.concatenate([arr[0, :, :], arr[-1, :, :], arr[:, 0, :], arr[:, -1, :]], axis=0)
    bg_color = np.median(border, axis=0)

    dist = np.linalg.norm(arr - bg_color, axis=2)
    alpha = np.clip((dist - threshold) / max(1.0, feather), 0.0, 1.0)
    alpha_u8 = (alpha * 255.0).astype(np.uint8)

    rgba = np.dstack([arr.astype(np.uint8), alpha_u8])
    return Image.fromarray(rgba, mode="RGBA")


def remove_background_local(
    input_path: str | Path,
    output_png: str | Path,
    pad_px: int = 12,
    slide_bg_rgb: tuple[int, int, int] = (20, 33, 61),
) -> dict[str, Any]:
    """Run local 0-token cutout (rembg/ONNX if installed, else NumPy soft-matting), padded autocrop & 3-BG halo audit."""
    t0 = time.perf_counter()
    src = Path(input_path)
    dst = Path(output_png)
    src_hash = _file_sha256(src)

    backend = "numpy_studio_soft_matting_v1"
    im = Image.open(src).convert("RGB")
    orig_w, orig_h = im.size

    try:
        rembg_mod = importlib.import_module("rembg")
        rgba = rembg_mod.remove(im).convert("RGBA")
        backend = "rembg_onnx"
    except Exception:
        rgba = _numpy_studio_cutout(im)

    arr = np.asarray(rgba, dtype=np.uint8)
    alpha = arr[:, :, 3]
    fg_mask = alpha > 24
    fg_ratio = float(np.mean(fg_mask))

    empty_mask = fg_ratio < 0.02
    full_mask = fg_ratio > 0.98

    if empty_mask or full_mask:
        elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
        return {
            "passed": False,
            "reason": "empty_mask" if empty_mask else "full_frame_mask",
            "fg_ratio": round(fg_ratio, 4),
            "backend": backend,
            "elapsed_ms": elapsed_ms,
            "zero_token": True,
        }

    ys, xs = np.where(fg_mask)
    x1 = max(0, int(xs.min()) - pad_px)
    y1 = max(0, int(ys.min()) - pad_px)
    x2 = min(orig_w, int(xs.max()) + 1 + pad_px)
    y2 = min(orig_h, int(ys.max()) + 1 + pad_px)
    cropped = rgba.crop((x1, y1, x2, y2))

    c_arr = np.asarray(cropped, dtype=np.float32)
    c_alpha = c_arr[:, :, 3] / 255.0
    edge_band = (c_alpha > 0.05) & (c_alpha < 0.85)
    halo_scores: dict[str, float] = {}
    for bg_name, bg_rgb in [("black", (0, 0, 0)), ("white", (255, 255, 255)), ("slide_bg", slide_bg_rgb)]:
        bg = np.array(bg_rgb, dtype=np.float32)
        comp = c_arr[:, :, :3] * c_alpha[:, :, None] + bg[None, None, :] * (1.0 - c_alpha[:, :, None])
        halo_scores[bg_name] = round(float(np.mean(comp[edge_band])), 1) if np.any(edge_band) else 0.0

    dst.parent.mkdir(parents=True, exist_ok=True)
    cropped.save(dst, format="PNG")

    elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
    return {
        "passed": True,
        "input": str(src),
        "output": str(dst),
        "source_hash": src_hash,
        "backend": backend,
        "orig_size": [orig_w, orig_h],
        "cropped_size": [x2 - x1, y2 - y1],
        "trim_offset": [x1, y1],
        "fg_ratio": round(fg_ratio, 4),
        "halo_edge_luma_3bg": halo_scores,
        "elapsed_ms": elapsed_ms,
        "zero_token": True,
    }
