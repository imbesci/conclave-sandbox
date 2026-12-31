from sandbox_mcp.pptx_icons.icon import _ic
from sandbox_mcp.pptx_icons.paths import _circle, _cubic_to, _line_to, _move, _poly, _rrect, _seg

GOVERNANCE_ICONS = [
    _ic(
        "shield",
        "governance",
        _move(12, 2.5)
        + _line_to(19.5, 5.8)
        + _line_to(19.5, 11.8)
        + _cubic_to(19.5, 16.5, 16.2, 19.6, 12, 21.5)
        + _cubic_to(7.8, 19.6, 4.5, 16.5, 4.5, 11.8)
        + _line_to(4.5, 5.8)
        + "<a:close/>",
    ),
    _ic(
        "shield_check",
        "governance",
        _move(12, 2.5)
        + _line_to(19.5, 5.8)
        + _line_to(19.5, 11.8)
        + _cubic_to(19.5, 16.5, 16.2, 19.6, 12, 21.5)
        + _cubic_to(7.8, 19.6, 4.5, 16.5, 4.5, 11.8)
        + _line_to(4.5, 5.8)
        + "<a:close/>",
        _poly((8.5, 12), (11, 14.5), (16, 9.5)),
    ),
    _ic(
        "shield_alert",
        "governance",
        _move(12, 2.5)
        + _line_to(19.5, 5.8)
        + _line_to(19.5, 11.8)
        + _cubic_to(19.5, 16.5, 16.2, 19.6, 12, 21.5)
        + _cubic_to(7.8, 19.6, 4.5, 16.5, 4.5, 11.8)
        + _line_to(4.5, 5.8)
        + "<a:close/>",
        _seg(12, 8, 12, 13),
        fills=(_circle(12, 16.2, 0.9),),
    ),
    _ic(
        "lock",
        "governance",
        _rrect(4.5, 10.5, 15, 10.5, 2.0),
        _move(8, 10.5)
        + _line_to(8, 7.5)
        + _cubic_to(8, 4.8, 9.8, 3, 12, 3)
        + _cubic_to(14.2, 3, 16, 4.8, 16, 7.5)
        + _line_to(16, 10.5),
        fills=(_circle(12, 15.5, 1.3),),
    ),
    _ic(
        "unlock",
        "governance",
        _rrect(4.5, 10.5, 15, 10.5, 2.0),
        _move(8, 10.5)
        + _line_to(8, 7.5)
        + _cubic_to(8, 4.8, 9.8, 3, 12, 3)
        + _cubic_to(14, 3, 15.5, 4.2, 15.8, 6),
        fills=(_circle(12, 15.5, 1.3),),
    ),
    _ic(
        "key",
        "governance",
        _circle(8, 15.5, 4.5),
        _poly((11.2, 12.3), (20, 3.5), (21.5, 5), (18, 8.5), (19.8, 10.3)),
        _seg(15.5, 8, 17.5, 10),
    ),
    _ic(
        "alert_triangle",
        "governance",
        _poly((12, 3), (21.5, 20), (2.5, 20), close=True),
        _seg(12, 9.5, 12, 14.5),
        fills=(_circle(12, 17.2, 0.9),),
    ),
    _ic(
        "alert_circle",
        "governance",
        _circle(12, 12, 9.5),
        _seg(12, 7.5, 12, 13),
        fills=(_circle(12, 16.3, 0.9),),
    ),
    _ic(
        "check_circle",
        "governance",
        _circle(12, 12, 9.5),
        _poly((8, 12.2), (10.8, 15), (16.5, 9)),
    ),
    _ic(
        "x_circle",
        "governance",
        _circle(12, 12, 9.5),
        _seg(8.5, 8.5, 15.5, 15.5),
        _seg(15.5, 8.5, 8.5, 15.5),
    ),
    _ic(
        "info",
        "governance",
        _circle(12, 12, 9.5),
        _seg(12, 11, 12, 16.5),
        fills=(_circle(12, 7.8, 0.9),),
    ),
    _ic(
        "file_text",
        "governance",
        _poly((5, 3), (14.5, 3), (19, 7.5), (19, 21), (5, 21), close=True),
        _poly((14.5, 3), (14.5, 7.5), (19, 7.5)),
        _seg(8.5, 11.5, 15.5, 11.5),
        _seg(8.5, 15, 15.5, 15),
        _seg(8.5, 18, 13, 18),
    ),
    _ic(
        "clipboard_check",
        "governance",
        _rrect(4.5, 4.5, 15, 17, 1.8),
        _rrect(8.5, 2.5, 7, 3.5, 1.0),
        _poly((8.5, 13.5), (11, 16), (16, 10.5)),
    ),
    _ic(
        "gavel",
        "governance",
        _poly((13, 3.5), (18.5, 9), (15.5, 12), (10, 6.5), close=True),
        _seg(12.5, 9.5, 5, 17),
        _seg(3, 20.5, 15, 20.5),
    ),
    _ic(
        "eye",
        "governance",
        _move(2, 12)
        + _cubic_to(5, 6.5, 8.5, 5, 12, 5)
        + _cubic_to(15.5, 5, 19, 6.5, 22, 12)
        + _cubic_to(19, 17.5, 15.5, 19, 12, 19)
        + _cubic_to(8.5, 19, 5, 17.5, 2, 12)
        + "<a:close/>",
        _circle(12, 12, 3.0),
    ),
    _ic(
        "search",
        "governance",
        _circle(10.5, 10.5, 7.0),
        _seg(15.8, 15.8, 21, 21),
    ),
    _ic(
        "filter",
        "governance",
        _poly((3, 4), (21, 4), (14, 12.5), (14, 19.5), (10, 17.5), (10, 12.5), close=True),
    ),
]
