from __future__ import annotations

import logging

from sandbox_mcp.office.limits import MAX_OFFICE_INPUT_BYTES

log = logging.getLogger("conclave.sandbox.server")


SERVER = "sandbox"


TEMPLATES = {"python"}


MAX_TIMEOUT = 900


MAX_PPTX_AUX_ASSETS_BYTES = max(1_000_000, MAX_OFFICE_INPUT_BYTES - 500_000)


MAX_PPTX_IMAGES = 20


MAX_PPTX_CUSTOM_FONTS = 4
