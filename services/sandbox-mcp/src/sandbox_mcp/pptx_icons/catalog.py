from __future__ import annotations

from sandbox_mcp.pptx_icons.catalog_sections.arrows import ARROWS_ICONS
from sandbox_mcp.pptx_icons.catalog_sections.esg import ESG_ICONS
from sandbox_mcp.pptx_icons.catalog_sections.finance import FINANCE_ICONS
from sandbox_mcp.pptx_icons.catalog_sections.governance import GOVERNANCE_ICONS
from sandbox_mcp.pptx_icons.catalog_sections.ops import OPS_ICONS
from sandbox_mcp.pptx_icons.catalog_sections.people import PEOPLE_ICONS
from sandbox_mcp.pptx_icons.catalog_sections.strategy import STRATEGY_ICONS
from sandbox_mcp.pptx_icons.catalog_sections.tech import TECH_ICONS
from sandbox_mcp.pptx_icons.icon import IconDef

ICON_CATALOG: dict[str, IconDef] = dict(
    [
        *FINANCE_ICONS,
        *STRATEGY_ICONS,
        *PEOPLE_ICONS,
        *GOVERNANCE_ICONS,
        *TECH_ICONS,
        *OPS_ICONS,
        *ESG_ICONS,
        *ARROWS_ICONS,
    ]
)
