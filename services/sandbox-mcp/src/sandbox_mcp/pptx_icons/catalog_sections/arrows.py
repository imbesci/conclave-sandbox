from sandbox_mcp.pptx_icons.icon import _ic
from sandbox_mcp.pptx_icons.paths import _arc, _cubic_to, _line_to, _move, _poly, _seg

ARROWS_ICONS = [
    _ic("arrow_up_right", "arrows", _seg(6, 18, 18, 6), _poly((9, 6), (18, 6), (18, 15))),
    _ic("arrow_down_right", "arrows", _seg(6, 6, 18, 18), _poly((18, 9), (18, 18), (9, 18))),
    _ic("arrow_right", "arrows", _seg(4, 12, 20, 12), _poly((13, 6), (20, 12), (13, 18))),
    _ic(
        "refresh",
        "arrows",
        _arc(12, 12, 7.5, -145, 145, 12),
        _poly((17, 4), (19.5, 7.5), (15.5, 8.5)),
    ),
    _ic("plus", "arrows", _seg(12, 5, 12, 19), _seg(5, 12, 19, 12)),
    _ic("minus", "arrows", _seg(5, 12, 19, 12)),
    _ic("check", "arrows", _poly((4.5, 12.5), (9.5, 17.5), (19.5, 6.5))),
    _ic(
        "link",
        "arrows",
        _move(10, 14)
        + _cubic_to(7.5, 16.5, 5, 16.5, 3.8, 15.2)
        + _cubic_to(2.5, 14, 2.5, 11.5, 5, 9)
        + _line_to(8, 6)
        + _cubic_to(10.5, 3.5, 13, 3.5, 14.2, 4.8),
        _move(14, 10)
        + _cubic_to(16.5, 7.5, 19, 7.5, 20.2, 8.8)
        + _cubic_to(21.5, 10, 21.5, 12.5, 19, 15)
        + _line_to(16, 18)
        + _cubic_to(13.5, 20.5, 11, 20.5, 9.8, 19.2),
        _seg(9.5, 14.5, 14.5, 9.5),
    ),
]
