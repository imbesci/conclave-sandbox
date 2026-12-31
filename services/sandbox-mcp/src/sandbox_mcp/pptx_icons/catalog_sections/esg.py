from sandbox_mcp.pptx_icons.icon import _ic
from sandbox_mcp.pptx_icons.paths import _circle, _cubic_to, _move, _seg

ESG_ICONS = [
    _ic(
        "leaf",
        "esg",
        _move(5, 20)
        + _cubic_to(5, 11, 10, 4.5, 20.5, 3.5)
        + _cubic_to(20, 14, 14, 19.5, 5, 20)
        + "<a:close/>",
        _move(4, 21) + _cubic_to(8, 16, 12, 12, 17, 8),
    ),
    _ic(
        "droplet",
        "esg",
        _move(12, 2.8)
        + _cubic_to(12, 2.8, 19, 10.5, 19, 14.8)
        + _cubic_to(19, 18.6, 15.9, 21.5, 12, 21.5)
        + _cubic_to(8.1, 21.5, 5, 18.6, 5, 14.8)
        + _cubic_to(5, 10.5, 12, 2.8, 12, 2.8)
        + "<a:close/>",
    ),
    _ic(
        "sun",
        "esg",
        _circle(12, 12, 4.5),
        _seg(12, 2, 12, 4.5),
        _seg(12, 19.5, 12, 22),
        _seg(2, 12, 4.5, 12),
        _seg(19.5, 12, 22, 12),
        _seg(5, 5, 6.8, 6.8),
        _seg(17.2, 17.2, 19, 19),
        _seg(19, 5, 17.2, 6.8),
        _seg(6.8, 17.2, 5, 19),
    ),
]
