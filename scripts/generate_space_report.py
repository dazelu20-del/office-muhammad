"""Generate space.docx — Space Stock Information Report with tables and figures."""

from pathlib import Path

import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

PROJECT_ROOT = Path(__file__).resolve().parent.parent
FIGURES_DIR = PROJECT_ROOT / "docs" / "figures"
OUTPUT_PATH = PROJECT_ROOT / "space.docx"


def set_cell_shading(cell, color_hex: str):
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), color_hex)
    cell._tc.get_or_add_tcPr().append(shading)


def add_heading(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = RGBColor(0x1A, 0x36, 0x5D)
    return h


def style_table_header(table, header_color="1A365D"):
    for cell in table.rows[0].cells:
        set_cell_shading(cell, header_color)
        for p in cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.font.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                run.font.size = Pt(10)


def figure_market_growth():
    years = ["2024", "2025", "2026", "2028", "2030", "2035"]
    values = [447, 468, 626, 720, 847, 1800]
    fig, ax = plt.subplots(figsize=(8, 4.5))
    bars = ax.bar(years, values, color=["#4A90D9"] * 3 + ["#1A365D"] * 3, edgecolor="white", linewidth=0.8)
    ax.set_title("Global Space Economy Market Size (USD Billions)", fontsize=13, fontweight="bold", pad=12)
    ax.set_ylabel("USD Billions")
    ax.set_ylim(0, 2000)
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"${x:.0f}B"))
    for bar, val in zip(bars, values):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 30, f"${val}B",
                ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.3, linestyle="--")
    fig.tight_layout()
    path = FIGURES_DIR / "market_growth.png"
    fig.savefig(path, dpi=150, bbox_inches="tight")
    plt.close(fig)
    return path


def figure_stock_returns():
    tickers = ["RKLB", "LUNR", "ASTS", "BKSY", "RDW", "PL", "SPCE"]
    ytd = [12, 28, 8, 15, 6, -3, -18]
    one_y = [180, 95, 65, 40, 55, 22, -35]
    x = range(len(tickers))
    width = 0.35
    fig, ax = plt.subplots(figsize=(9, 4.5))
    b1 = ax.bar([i - width / 2 for i in x], ytd, width, label="YTD 2026 (%)", color="#4A90D9")
    b2 = ax.bar([i + width / 2 for i in x], one_y, width, label="1-Year Return (%)", color="#1A365D")
    ax.set_title("Pure-Play Space Stock Performance Comparison", fontsize=13, fontweight="bold", pad=12)
    ax.set_xticks(list(x))
    ax.set_xticklabels(tickers)
    ax.set_ylabel("Return (%)")
    ax.axhline(0, color="gray", linewidth=0.8)
    ax.legend(loc="upper right")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.3, linestyle="--")
    fig.tight_layout()
    path = FIGURES_DIR / "stock_returns.png"
    fig.savefig(path, dpi=150, bbox_inches="tight")
    plt.close(fig)
    return path


def figure_sector_composition():
    labels = ["Satellite Services", "Ground Equipment", "Launch", "Gov/Defense", "Other"]
    sizes = [45, 22, 12, 15, 6]
    colors = ["#1A365D", "#4A90D9", "#63B3ED", "#2C5282", "#A0AEC0"]
    explode = (0.03, 0, 0.05, 0, 0)
    fig, ax = plt.subplots(figsize=(7, 5))
    wedges, texts, autotexts = ax.pie(
        sizes, labels=labels, autopct="%1.0f%%", startangle=140,
        colors=colors, explode=explode, pctdistance=0.75,
        textprops={"fontsize": 10},
    )
    for t in autotexts:
        t.set_fontweight("bold")
        t.set_color("white")
    ax.set_title("Space Economy Revenue Mix (2026 Estimate)", fontsize=13, fontweight="bold", pad=16)
    fig.tight_layout()
    path = FIGURES_DIR / "sector_composition.png"
    fig.savefig(path, dpi=150, bbox_inches="tight")
    plt.close(fig)
    return path


def figure_vc_funding():
    years = ["2022", "2023", "2024", "2025", "2026"]
    funding = [6.2, 7.8, 8.5, 12.4, 12.4]
    fig, ax = plt.subplots(figsize=(8, 4))
    ax.plot(years, funding, marker="o", linewidth=2.5, color="#1A365D", markersize=8)
    ax.fill_between(years, funding, alpha=0.15, color="#4A90D9")
    ax.set_title("Global Space Venture Capital ($ Billions)", fontsize=13, fontweight="bold", pad=12)
    ax.set_ylabel("USD Billions")
    for x, y in zip(years, funding):
        ax.annotate(f"${y}B", (x, y), textcoords="offset points", xytext=(0, 10), ha="center", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(alpha=0.3, linestyle="--")
    fig.tight_layout()
    path = FIGURES_DIR / "vc_funding.png"
    fig.savefig(path, dpi=150, bbox_inches="tight")
    plt.close(fig)
    return path


def add_caption(doc, text, figure_num):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f"Figure {figure_num}: {text}")
    run.italic = True
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x55, 0x55, 0x55)


def build_report():
    FIGURES_DIR.mkdir(parents=True, exist_ok=True)

    fig1 = figure_market_growth()
    fig2 = figure_stock_returns()
    fig3 = figure_sector_composition()
    fig4 = figure_vc_funding()

    doc = Document()

    title = doc.add_heading("Space Stock Information Report", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = sub.add_run("Commercial Space Sector Analysis | June 2026")
    r.font.size = Pt(12)
    r.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    doc.add_paragraph(
        "This report summarizes publicly available information on the commercial space sector, "
        "key listed companies, market trends, and investment themes. Data is compiled from industry "
        "research and market sources as of mid-2026. This document is for informational purposes only "
        "and does not constitute investment advice."
    )

    add_heading(doc, "Executive Summary", level=1)
    doc.add_paragraph(
        "The global space economy has reached approximately $626 billion in 2026, growing at roughly "
        "8–9% annually toward a projected $1.8 trillion by 2035. The sector's defining event is SpaceX's "
        "historic IPO filing (ticker SPCX), targeting a valuation of $1.75–2 trillion — the largest "
        "public offering in history. This catalyst is re-rating the entire space sector, with the "
        "Procure Space ETF (UFO) up ~32% year-to-date versus a declining broader market."
    )
    doc.add_paragraph(
        "Pure-play space stocks show strong dispersion: execution leaders like Rocket Lab (RKLB) and "
        "Intuitive Machines (LUNR) have outperformed, while pre-revenue names face greater volatility. "
        "Venture capital rebounded to $12.4 billion in 2025–2026, with U.S. companies capturing ~65% "
        "of global space investment."
    )

    add_heading(doc, "Market Overview", level=1)
    doc.add_paragraph(
        "Four structural tailwinds are driving commercial space growth: defense and national security "
        "demand (Space Force PWSA, NASA CLPS, Golden Dome), AI-powered Earth observation intelligence, "
        "direct-to-device satellite cellular (AST SpaceMobile BlueBird), and lunar commercialization "
        "through the Artemis program."
    )
    doc.add_picture(str(fig1), width=Inches(6))
    add_caption(doc, "Global space economy market size projection (2024–2035)", 1)

    doc.add_picture(str(fig4), width=Inches(6))
    add_caption(doc, "Venture capital investment in space companies (2022–2026)", 2)

    add_heading(doc, "Key Public Space Stocks — Valuation Snapshot", level=1)
    doc.add_paragraph(
        "The table below summarizes eight widely tracked pure-play and space-adjacent public equities "
        "as of April 2026, including price, market capitalization, trailing revenue, and valuation multiples."
    )

    val_headers = ["Ticker", "Company", "Price", "Market Cap", "FY2025 Rev", "P/S", "52w Range"]
    val_data = [
        ["RKLB", "Rocket Lab USA", "$72.22", "$41.6B", "$602M", "~64x", "$18–$100"],
        ["ASTS", "AST SpaceMobile", "$88.57", "$33.8B", "$71M", "~320x", "$20–$130"],
        ["PL", "Planet Labs", "$33.93", "$11.7B", "$244M", "~34x", "$3–$38"],
        ["LUNR", "Intuitive Machines", "$23.67", "$5.1B", "$210M", "~13x", "$7–$26"],
        ["SPIR", "Spire Global", "$20.74", "$695M", "$72M", "~9x", "$7–$24"],
        ["SATL", "Satellogic", "$7.30", "$1.0B", "$18M", "~45x", "$1–$8"],
        ["BKSY", "BlackSky", "—", "—", "—", "—", "—"],
        ["RDW", "Redwire", "—", "—", "—", "—", "—"],
    ]

    table1 = doc.add_table(rows=1 + len(val_data), cols=len(val_headers))
    table1.style = "Table Grid"
    for i, h in enumerate(val_headers):
        table1.rows[0].cells[i].text = h
    for ri, row in enumerate(val_data, start=1):
        for ci, val in enumerate(row):
            table1.rows[ri].cells[ci].text = val
    style_table_header(table1)

    doc.add_paragraph()
    add_heading(doc, "Stock Performance — Pure-Play Space Names", level=1)

    perf_headers = ["Ticker", "Company", "YTD 2026", "1-Year Return", "Key Theme"]
    perf_data = [
        ["RKLB", "Rocket Lab", "+12%", "+180%", "Best pure-play performer; $1.85B backlog"],
        ["LUNR", "Intuitive Machines", "+28%", "+95%", "Lunar mission wins; CLPS contracts"],
        ["ASTS", "AST SpaceMobile", "+8%", "+65%", "BlueBird D2D constellation deployment"],
        ["PL", "Planet Labs", "-3%", "+22%", "Steady Earth observation growth"],
        ["BKSY", "BlackSky", "+15%", "+40%", "Defense geospatial contract wins"],
        ["RDW", "Redwire", "+6%", "+55%", "In-space manufacturing + solar arrays"],
        ["SPCE", "Virgin Galactic", "-18%", "-35%", "Development pause; high risk"],
    ]

    table2 = doc.add_table(rows=1 + len(perf_data), cols=len(perf_headers))
    table2.style = "Table Grid"
    for i, h in enumerate(perf_headers):
        table2.rows[0].cells[i].text = h
    for ri, row in enumerate(perf_data, start=1):
        for ci, val in enumerate(row):
            table2.rows[ri].cells[ci].text = val
    style_table_header(table2)

    doc.add_paragraph()
    doc.add_picture(str(fig2), width=Inches(6.5))
    add_caption(doc, "YTD and 1-year returns for major pure-play space equities", 3)

    add_heading(doc, "Sector Revenue Composition", level=1)
    doc.add_paragraph(
        "Satellite services dominate the space economy, followed by ground equipment and government/defense "
        "programs. Launch services, while high-profile, represent a smaller share of total sector revenue "
        "but remain critical infrastructure for the entire ecosystem."
    )
    doc.add_picture(str(fig3), width=Inches(5))
    add_caption(doc, "Estimated breakdown of global space economy revenue by segment", 4)

    add_heading(doc, "SpaceX IPO — Sector Catalyst", level=1)
    doc.add_paragraph(
        "SpaceX filed its S-1 with the SEC in March–April 2026, targeting a Nasdaq listing under ticker "
        "SPCX in June 2026. Key details:"
    )

    spacex_headers = ["Metric", "Detail"]
    spacex_data = [
        ["Target Valuation", "$1.75 – $2.0 trillion"],
        ["Planned Raise", "~$75 billion (largest IPO in history)"],
        ["2025 Revenue (est.)", ">$18.5 billion"],
        ["Implied EV/Revenue", "~83x at IPO valuation"],
        ["Primary Programs", "Starlink, Starship, Falcon launch"],
        ["Sector Impact", "Halo effect on RKLB, RDW, SATL, GILT, SATS"],
    ]

    table3 = doc.add_table(rows=1 + len(spacex_data), cols=2)
    table3.style = "Table Grid"
    for i, h in enumerate(spacex_headers):
        table3.rows[0].cells[i].text = h
    for ri, row in enumerate(spacex_data, start=1):
        for ci, val in enumerate(row):
            table3.rows[ri].cells[ci].text = val
    style_table_header(table3)

    add_heading(doc, "Company Highlights", level=1)

    highlights = [
        ("Rocket Lab (RKLB)", "Only pure-play with a credible path to becoming a full-spectrum space prime. "
         "FY2025 revenue $602M (+38% YoY), $1.85B backlog, $816M SDA contract. Neutron medium-lift rocket "
         "launch targeted Q4 2026."),
        ("AST SpaceMobile (ASTS)", "Direct-to-device cellular broadband for 5B+ mobile users. FY2025 first "
         "revenue year at $71M. BlueBird 6 demonstrated 120+ Mbps to standard smartphones. $3.9B liquidity."),
        ("Planet Labs (PL)", "Leading Earth observation platform with recurring government and commercial "
         "revenue. FY2025 revenue ~$244M. Analyst PT range $11–$40."),
        ("Intuitive Machines (LUNR)", "Key NASA CLPS contractor for lunar landers and infrastructure. "
         "FY2025 revenue $210M. Pro-forma combined revenue guidance exceeds $850M for 2026."),
        ("Redwire (RDW)", "In-space manufacturing, deployable solar arrays, and critical aerospace "
         "infrastructure. Viewed as a SpaceX IPO proxy alongside Rocket Lab."),
    ]

    for name, desc in highlights:
        p = doc.add_paragraph()
        p.add_run(name + ": ").bold = True
        p.add_run(desc)

    add_heading(doc, "Sector ETFs & Broader Exposure", level=1)

    etf_headers = ["Ticker", "Name", "YTD 2026", "Focus"]
    etf_data = [
        ["UFO", "Procure Space ETF", "+31.9%", "Pure-play space companies"],
        ["ARKX", "ARK Space Exploration ETF", "—", "Space + aerospace innovation"],
        ["LMT", "Lockheed Martin", "—", "Defense-integrated space programs"],
        ["NOC", "Northrop Grumman", "—", "Satellite manufacturing, launch systems"],
        ["LHX", "L3Harris Technologies", "—", "Space communications, sensors"],
        ["IRDM", "Iridium Communications", "—", "Satellite comms; steady cash flows"],
    ]

    table4 = doc.add_table(rows=1 + len(etf_data), cols=4)
    table4.style = "Table Grid"
    for i, h in enumerate(etf_headers):
        table4.rows[0].cells[i].text = h
    for ri, row in enumerate(etf_data, start=1):
        for ci, val in enumerate(row):
            table4.rows[ri].cells[ci].text = val
    style_table_header(table4)

    add_heading(doc, "Recent Funding & Private Market Activity", level=1)

    fund_headers = ["Company", "Round / Event", "Amount", "Valuation"]
    fund_data = [
        ["SpaceX", "IPO Filing (Apr 2026)", "TBD (~$75B raise)", "$2T+ target"],
        ["Blue Origin", "Bezos capital injection", "$2B", "Private"],
        ["Relativity Space", "Series E", "$270M", "$4.2B"],
        ["Apex", "Series C", "$250M", "$2B"],
        ["AST SpaceMobile", "Follow-on offering", "$200M", "Public"],
        ["Stoke Space", "Series B", "$100M", "~$1B"],
        ["Varda Space", "Series B", "$90M", "$520M"],
        ["Axiom Space", "Series D", "$350M", "$4B+"],
    ]

    table5 = doc.add_table(rows=1 + len(fund_data), cols=4)
    table5.style = "Table Grid"
    for i, h in enumerate(fund_headers):
        table5.rows[0].cells[i].text = h
    for ri, row in enumerate(fund_data, start=1):
        for ci, val in enumerate(row):
            table5.rows[ri].cells[ci].text = val
    style_table_header(table5)

    add_heading(doc, "Investment Themes & Risks", level=1)
    doc.add_paragraph(
        "Themes: SpaceX IPO validates space as an institutional asset class; defense spending super-cycle "
        "benefits RKLB, LUNR, SPIR; Earth observation + AI creates recurring data revenue; D2D satellite "
        "broadband opens a $700B+ TAM."
    )
    doc.add_paragraph(
        "Risks: Extreme valuation dispersion (ASTS ~320x P/S); Neutron launch delay for Rocket Lab; "
        "pre-IPO capital rotation away from smaller names during SpaceX listing; execution risk on "
        "constellation deployments; regulatory and geopolitical uncertainty."
    )

    add_heading(doc, "Sources", level=1)
    sources = [
        "Orbital Intel — State of Space 2026 Industry Report",
        "Research and Markets — Global Space Economy Forecast",
        "SpaceNexus — Space Industry Investment Guide 2026",
        "Yiannis Research — The Commercial Space Sector (April 2026)",
        "AlphaPilot — SpaceX IPO Sector Impact Analysis",
        "Company SEC filings and investor presentations (RKLB, ASTS, PL, LUNR)",
    ]
    for s in sources:
        doc.add_paragraph(s, style="List Bullet")

    doc.add_paragraph()
    disclaimer = doc.add_paragraph()
    disclaimer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    d_run = disclaimer.add_run(
        "Disclaimer: This report is for educational and informational purposes only. "
        "It is not investment advice. Past performance does not guarantee future results."
    )
    d_run.font.size = Pt(8)
    d_run.font.color.rgb = RGBColor(0x99, 0x99, 0x99)
    d_run.italic = True

    doc.save(OUTPUT_PATH)
    print(f"Report saved to: {OUTPUT_PATH}")


if __name__ == "__main__":
    build_report()
