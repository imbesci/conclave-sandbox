from __future__ import annotations

import io

from sandbox_mcp.pptx_templates.xml_names import MAX_IMAGE_BYTES, MAX_IMAGE_PIXELS


def _parse_png_dims_pure(raw: bytes) -> tuple[int, int]:
    """Parse PNG IHDR dimensions without Pillow (and verify IHDR chunk type & bounds)."""
    import struct

    if len(raw) < 24 or raw[:8] != b"\x89PNG\r\n\x1a\n" or raw[12:16] != b"IHDR":
        raise ValueError("invalid PNG header")
    w, h = struct.unpack(">II", raw[16:24])
    if w <= 0 or h <= 0 or w * h > MAX_IMAGE_PIXELS:
        raise ValueError("PNG dimensions out of safe bounds")
    return w, h


def _parse_jpeg_dims_pure(raw: bytes) -> tuple[int, int]:
    """Parse JPEG SOF marker dimensions without Pillow."""
    import struct

    if len(raw) < 4 or raw[:2] != b"\xff\xd8":
        raise ValueError("invalid JPEG header")
    i = 2
    n = len(raw)
    sof_markers = {0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF}
    while i < n:
        while i < n and raw[i] != 0xFF:
            i += 1
        while i < n and raw[i] == 0xFF:
            i += 1
        if i >= n:
            break
        marker = raw[i]
        i += 1
        if marker in (0xD8, 0xD9, 0x01) or (0xD0 <= marker <= 0xD7):
            continue
        if i + 2 > n:
            break
        seg_len = struct.unpack(">H", raw[i : i + 2])[0]
        if seg_len < 2 or i + seg_len > n:
            raise ValueError("truncated JPEG segment")
        if marker in sof_markers:
            if seg_len < 7:
                raise ValueError("invalid JPEG SOF segment")
            h, w = struct.unpack(">HH", raw[i + 3 : i + 7])
            if w <= 0 or h <= 0 or w * h > MAX_IMAGE_PIXELS:
                raise ValueError("JPEG dimensions out of safe bounds")
            return w, h
        i += seg_len
    raise ValueError("JPEG image missing SOF dimensions")


def validate_and_measure_image(raw: bytes) -> tuple[int, int, str]:
    """Validate a PNG or JPEG image (magic bytes, size, decompression bomb guard) and return `(w_px, h_px, ext)`."""
    if not raw or len(raw) > MAX_IMAGE_BYTES:
        raise ValueError(f"image must be non-empty and at most {MAX_IMAGE_BYTES // 1_000_000} MB")
    if raw.startswith(b"\x89PNG\r\n\x1a\n"):
        ext = "png"
    elif raw.startswith(b"\xff\xd8\xff"):
        ext = "jpeg"
    else:
        raise ValueError("unsupported image format; provide a PNG or JPEG image")

    try:
        from PIL import Image
    except ImportError:
        w, h = _parse_png_dims_pure(raw) if ext == "png" else _parse_jpeg_dims_pure(raw)
        return int(w), int(h), ext

    prev_max = Image.MAX_IMAGE_PIXELS
    Image.MAX_IMAGE_PIXELS = MAX_IMAGE_PIXELS
    try:
        with Image.open(io.BytesIO(raw)) as img:
            w, h = img.size
            fmt = (img.format or "").upper()
            img.verify()
    except Exception as exc:
        raise ValueError(f"invalid or unsafe image file: {exc}") from exc
    finally:
        Image.MAX_IMAGE_PIXELS = prev_max

    if w <= 0 or h <= 0 or w * h > MAX_IMAGE_PIXELS:
        raise ValueError("image dimensions out of safe bounds")
    if ext == "png" and fmt != "PNG":
        raise ValueError("image header does not match PNG format")
    if ext == "jpeg" and fmt not in ("JPEG", "MPO"):
        raise ValueError("image header does not match JPEG format")
    return int(w), int(h), ext


def fit_image_box(
    img_w: int,
    img_h: int,
    box_x: int,
    box_y: int,
    box_w: int,
    box_h: int,
    *,
    fit: str = "contain",
    align_x: str = "ctr",
    align_y: str = "ctr",
) -> tuple[int, int, int, int, tuple[int, int, int, int] | None]:
    """Compute `(x, y, cx, cy, src_rect_100k)` preserving aspect ratio.

    For `fit="contain"`, fits cleanly inside `(box_x, box_y, box_w, box_h)` with `src_rect=None`.
    For `fit="cover"`, fills the entire box and returns DrawingML `<a:srcRect>` crop percentages
    in 1/1000th-percent units (`(l, t, r, b)`).
    """
    if img_w <= 0 or img_h <= 0 or box_w <= 0 or box_h <= 0:
        return box_x, box_y, max(1, box_w), max(1, box_h), None
    img_ar = img_w / img_h
    box_ar = box_w / box_h

    if (fit or "contain").strip().lower() == "cover":
        if abs(img_ar - box_ar) < 1e-3:
            return box_x, box_y, box_w, box_h, None
        if img_ar > box_ar:
            keep = box_ar / img_ar
            crop = round((1.0 - keep) * 50_000)
            return box_x, box_y, box_w, box_h, (crop, 0, crop, 0)
        keep = img_ar / box_ar
        crop = round((1.0 - keep) * 50_000)
        return box_x, box_y, box_w, box_h, (0, crop, 0, crop)

    if img_ar >= box_ar:
        out_w = box_w
        out_h = max(1, round(box_w / img_ar))
    else:
        out_h = box_h
        out_w = max(1, round(box_h * img_ar))

    if align_x == "l":
        out_x = box_x
    elif align_x == "r":
        out_x = box_x + (box_w - out_w)
    else:
        out_x = box_x + (box_w - out_w) // 2

    if align_y == "t":
        out_y = box_y
    elif align_y == "b":
        out_y = box_y + (box_h - out_h)
    else:
        out_y = box_y + (box_h - out_h) // 2

    return out_x, out_y, out_w, out_h, None
