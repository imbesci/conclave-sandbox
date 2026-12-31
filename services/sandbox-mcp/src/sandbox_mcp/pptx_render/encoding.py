from __future__ import annotations

import io
import math
from typing import Any

from sandbox_mcp.pptx_render.limits import _MAX_OUTPUT_IMAGE_BYTES


def _encode_bounded_preview_image(rgb: Any, Image: Any) -> tuple[bytes, str, int, int]:
    """Encode an RGB Pillow canvas into PNG or JPEG guaranteed to fit within `_MAX_OUTPUT_IMAGE_BYTES`
    so dense tables or tall slides are never silently dropped by the server cap (L1).

    Uses fast PNG (`compress_level=1`) first instead of slow `optimize=True`, only falling back to JPEG
    (and smart downscale estimation if still over budget) when PNG exceeds the threshold.
    """
    cur = rgb
    buf = io.BytesIO()
    cur.save(buf, format="PNG", compress_level=1)
    img_bytes = buf.getvalue()
    if len(img_bytes) <= 190_000:
        return img_bytes, "image/png", cur.width, cur.height

    if len(img_bytes) <= 260_000:
        buf2 = io.BytesIO()
        cur.save(buf2, format="PNG", compress_level=6)
        img_bytes2 = buf2.getvalue()
        if len(img_bytes2) <= 190_000:
            return img_bytes2, "image/png", cur.width, cur.height

    jbuf = io.BytesIO()
    cur.save(jbuf, format="JPEG", quality=84)
    img_bytes = jbuf.getvalue()
    if len(img_bytes) <= _MAX_OUTPUT_IMAGE_BYTES:
        return img_bytes, "image/jpeg", cur.width, cur.height

    qualities = (66,) if len(img_bytes) > int(_MAX_OUTPUT_IMAGE_BYTES * 1.35) else (74, 62)
    for quality in qualities:
        jbuf = io.BytesIO()
        cur.save(jbuf, format="JPEG", quality=quality)
        img_bytes = jbuf.getvalue()
        if len(img_bytes) <= _MAX_OUTPUT_IMAGE_BYTES:
            return img_bytes, "image/jpeg", cur.width, cur.height

    est_scale = min(
        0.85, max(0.22, math.sqrt(_MAX_OUTPUT_IMAGE_BYTES / float(max(1, len(img_bytes)))) * 0.92)
    )
    base_scales = (1.0, 0.85, 0.72, 0.60, 0.50, 0.40, 0.30, 0.22)
    scales = sorted({round(est_scale, 3), *(s for s in base_scales if s < est_scale)}, reverse=True)
    for scale_f in scales:
        nw = max(240, round(rgb.width * scale_f))
        nh = max(160, round(rgb.height * scale_f))
        cur = rgb.resize((nw, nh), Image.Resampling.BILINEAR)
        jbuf = io.BytesIO()
        cur.save(jbuf, format="JPEG", quality=72)
        img_bytes = jbuf.getvalue()
        if len(img_bytes) <= _MAX_OUTPUT_IMAGE_BYTES:
            return img_bytes, "image/jpeg", cur.width, cur.height

    jbuf = io.BytesIO()
    cur.save(jbuf, format="JPEG", quality=55)
    img_bytes = jbuf.getvalue()
    return img_bytes, "image/jpeg", cur.width, cur.height
