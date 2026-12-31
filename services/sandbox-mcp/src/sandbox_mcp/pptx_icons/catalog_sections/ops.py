from sandbox_mcp.pptx_icons.icon import _ic
from sandbox_mcp.pptx_icons.paths import _circle, _poly, _rrect, _seg

OPS_ICONS = [
    _ic(
        "truck",
        "ops",
        _rrect(2, 6, 13, 10.5, 1.0),
        _poly((15, 9), (19.5, 9), (22, 12.5), (22, 16.5), (15, 16.5)),
        _circle(6.5, 18, 2.2),
        _circle(18, 18, 2.2),
    ),
    _ic(
        "package",
        "ops",
        _poly((12, 2.5), (20.5, 7.2), (20.5, 16.8), (12, 21.5), (3.5, 16.8), (3.5, 7.2), close=True),
        _poly((3.5, 7.2), (12, 12), (20.5, 7.2)),
        _seg(12, 12, 12, 21.5),
        _seg(7.8, 4.9, 16.2, 9.6),
    ),
    _ic(
        "factory",
        "ops",
        _poly((3, 20.5), (3, 9), (9, 13), (9, 9), (15, 13), (15, 5), (21, 5), (21, 20.5), close=True),
        _seg(7, 17, 9, 17),
        _seg(12, 17, 14, 17),
        _seg(17, 17, 19, 17),
    ),
]
