"""Pre-installed concise helper library available inside every Conclave Python sandbox as ``conclave_helpers``.

Usage inside sandbox cells::

    import conclave_helpers as ch

    ch.inspect_files()                       # inspect all data/ files in one call
    df = ch.load_table("data/book.xlsx")     # load CSV/XLSX/Parquet/JSON cleanly

    wb = ch.ExcelReport("Q4 Portfolio Review", subtitle="As of Dec 31, 2026")
    ws = wb.add_sheet("Summary", title="Portfolio Summary")
    wb.add_kpis(ws, [("Total NAV", 344.2, "$M"), ("Gross Leverage", 4.1, "x")])
    wb.add_table(ws, df, formats={"NAV": "$M", "Margin": "%"}, total_row=True)
    wb.save("portfolio_review.xlsx")

    ch.save_bar("exposure.png", labels, {"Current": vals}, title="Exposure ($M)", fmt="$M")
    # totals: which bars are not changes but totals, here the opening and the closing one
    ch.save_waterfall("bridge.png", stages, values, totals=[0, -1], title="Leverage Bridge", fmt="x")

Standard library at import time; heavy libraries (openpyxl, matplotlib, pandas) are imported lazily on first use.
"""
