"""
report_generator.py
────────────────────
Generates a colour-coded Excel workbook from the tree API data and
AI health analysis results.

Workbook structure
──────────────────
Sheet 1 – Tree Health Analysis
    All 76 trees with 7 factor scores, health grade, investment rating,
    and AI observations.  Scores are colour-coded green → yellow → red.

Sheet 2 – Top Investment Picks
    All trees ranked by overall health score (descending).
    Highlights the #1 best-pick with a summary box at the bottom.

Sheet 3 – Mango Health Research
    The 15 visual health factors sourced from agricultural research,
    with descriptions of healthy vs unhealthy appearance and investment
    risk level per factor.
"""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .health_factors import HEALTH_FACTORS


# ── Colour palette ─────────────────────────────────────────────────────────────
_CLR = {
    "hdr_dark":    "1F3864",
    "hdr_mid":     "2E75B6",
    "hdr_light":   "D6E4F0",
    "HIGH_bg":     "C6EFCE",
    "HIGH_fg":     "276221",
    "MEDIUM_bg":   "FFEB9C",
    "MEDIUM_fg":   "9C6500",
    "LOW_bg":      "FFC7CE",
    "LOW_fg":      "9C0006",
    "alt":         "F2F7FB",
    "white":       "FFFFFF",
    "s_best":      "00B050",
    "s_good":      "70AD47",
    "s_fair":      "FFC000",
    "s_poor":      "FF0000",
    "res_hdr":     "7030A0",
    "res_alt":     "F4ECFB",
    "inv_hdr":     "276221",
    "inv_hdr2":    "375623",
}


# ── Style helpers ──────────────────────────────────────────────────────────────
def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)


def _border() -> Border:
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)


def _score_fill(v: float) -> PatternFill:
    if v >= 8:   return _fill(_CLR["s_best"])
    if v >= 7:   return _fill(_CLR["s_good"])
    if v >= 5.5: return _fill(_CLR["s_fair"])
    return _fill(_CLR["s_poor"])


def _rating_fill_font(rating: str) -> tuple[PatternFill, Font]:
    if rating == "HIGH":
        return _fill(_CLR["HIGH_bg"]), Font(bold=True, size=9, color=_CLR["HIGH_fg"])
    if rating == "LOW":
        return _fill(_CLR["LOW_bg"]),  Font(bold=True, size=9, color=_CLR["LOW_fg"])
    return _fill(_CLR["MEDIUM_bg"]),   Font(bold=True, size=9, color=_CLR["MEDIUM_fg"])


def _risk_fill_font(risk: str) -> tuple[PatternFill, Font]:
    if risk == "CRITICAL":
        return _fill(_CLR["LOW_bg"]),    Font(bold=True, size=9, color=_CLR["LOW_fg"])
    if risk in ("HIGH", "MEDIUM-HIGH"):
        return _fill(_CLR["MEDIUM_bg"]), Font(bold=True, size=9, color=_CLR["MEDIUM_fg"])
    return _fill(_CLR["HIGH_bg"]),       Font(bold=True, size=9, color=_CLR["HIGH_fg"])


def _health_grade(score: float) -> str:
    if score >= 8.0: return "Excellent"
    if score >= 7.0: return "Good"
    if score >= 5.5: return "Fair"
    return "Poor"


def _hdr_cell(ws, row: int, col: int, value: str,
              bg: str = _CLR["hdr_mid"], size: int = 9) -> None:
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(bold=True, size=size, color="FFFFFF")
    cell.fill = _fill(bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = _border()


def _data_cell(ws, row: int, col: int, value,
               bg: str = _CLR["white"], font: Font | None = None,
               align: str = "center") -> None:
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = font or Font(size=9)
    cell.fill = _fill(bg)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    cell.border = _border()


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 1 – TREE HEALTH ANALYSIS
# ═══════════════════════════════════════════════════════════════════════════════
def _build_sheet1(wb: Workbook, trees: list[dict], health_map: dict[str, dict]) -> None:
    ws = wb.active
    ws.title = "Tree Health Analysis"

    # Title
    ws.merge_cells("A1:Q1")
    ws["A1"] = "RENTATREE – MANGO TREE HEALTH ANALYSIS REPORT"
    ws["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    ws["A1"].fill = _fill(_CLR["hdr_dark"])
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:Q2")
    ws["A2"] = (
        "All Alphonso Mango Trees  |  Rent A Tree Farm, Dindigul, Tamil Nadu  "
        "|  Visual Health Assessment via Claude AI Vision"
    )
    ws["A2"].font = Font(italic=True, size=9, color="FFFFFF")
    ws["A2"].fill = _fill(_CLR["hdr_mid"])
    ws["A2"].alignment = Alignment(horizontal="center")
    ws.row_dimensions[2].height = 18

    # Column headers
    headers = [
        "Tree Code", "Tree Name", "Class.", "Price\n(INR)", "Ship\n(INR)", "Total\nCost",
        "Leaf\nColor\n(1-10)", "Canopy\nDensity\n(1-10)", "Disease\nSigns\n(1-10)",
        "Pest\nDamage\n(1-10)", "Trunk/\nBark\n(1-10)", "Branch\nStructure\n(1-10)",
        "Overall\nVigor\n(1-10)", "Flowers/\nFruit",
        "Health\nScore", "Grade", "Investment\nRating",
    ]
    widths = [18, 22, 10, 10, 8, 10, 9, 9, 9, 9, 9, 9, 9, 9, 10, 12, 14]

    for ci, (h, w) in enumerate(zip(headers, widths), 1):
        _hdr_cell(ws, 3, ci, h)
        ws.column_dimensions[get_column_letter(ci)].width = w

    # Observations column
    ws.column_dimensions["R"].width = 62
    _hdr_cell(ws, 3, 18, "Observations")
    ws.row_dimensions[3].height = 42

    # Data rows
    for ri, tree in enumerate(trees):
        code = tree.get("treeCode", "")
        h = health_map.get(code)
        if not h:
            continue

        row = ri + 4
        bg = _CLR["alt"] if ri % 2 else _CLR["white"]
        actual = tree.get("priceGroup", {}).get("actualPrice", 0)
        ship   = tree.get("priceGroup", {}).get("shippingCost", 0)
        total  = actual + ship
        rating = h.get("investment_rating", "MEDIUM")
        score  = h.get("overall_health_score", 0.0)
        grade  = _health_grade(score)

        row_vals = [
            code,
            tree.get("name", ""),
            tree.get("classification", ""),
            actual, ship, total,
            h.get("leaf_color_score"),
            h.get("canopy_density_score"),
            h.get("disease_signs_score"),
            h.get("pest_damage_score"),
            h.get("trunk_bark_score"),
            h.get("branch_structure_score"),
            h.get("overall_vigor_score"),
            "Yes" if h.get("flowers_or_fruit_visible") else "No",
            score, grade, rating,
        ]

        for ci, val in enumerate(row_vals, 1):
            cell = ws.cell(row=row, column=ci, value=val)
            cell.border = _border()
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.font = Font(size=9)
            cell.fill = _fill(bg)

            # Score colour-coding (cols 7-13)
            if ci in range(7, 14) and isinstance(val, (int, float)):
                cell.fill = _score_fill(val)
            # Overall health score (col 15)
            if ci == 15:
                cell.fill = _score_fill(val)
                cell.font = Font(bold=True, size=9)
            # Rating badge (col 17)
            if ci == 17:
                cell.fill, cell.font = _rating_fill_font(rating)

        # Observations (col 18)
        obs = ws.cell(row=row, column=18, value=h.get("observations", ""))
        obs.font = Font(size=8, italic=True)
        obs.alignment = Alignment(wrap_text=True, vertical="top")
        obs.border = _border()
        obs.fill = _fill(bg)

        ws.row_dimensions[row].height = 52

    ws.freeze_panes = "A4"


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 2 – TOP INVESTMENT PICKS
# ═══════════════════════════════════════════════════════════════════════════════
def _build_sheet2(
    wb: Workbook,
    trees: list[dict],
    analysis: list[dict],
    api_map: dict[str, dict],
) -> None:
    ws = wb.create_sheet("Top Investment Picks")

    ws.merge_cells("A1:L1")
    ws["A1"] = "TOP INVESTMENT RECOMMENDATIONS – RANKED BY HEALTH SCORE"
    ws["A1"].font = Font(bold=True, size=13, color="FFFFFF")
    ws["A1"].fill = _fill(_CLR["inv_hdr"])
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:L2")
    ws["A2"] = (
        "Trees sorted by Overall Health Score (descending)  "
        "·  HIGH = score >= 7.5  ·  MEDIUM = 5.5–7.4  ·  LOW = <5.5"
    )
    ws["A2"].font = Font(italic=True, size=9, color="FFFFFF")
    ws["A2"].fill = _fill(_CLR["inv_hdr2"])
    ws["A2"].alignment = Alignment(horizontal="center")
    ws.row_dimensions[2].height = 16

    headers = [
        "Rank", "Tree Code", "Tree Name", "Class.", "Total Cost\n(INR)",
        "Health\nScore", "Health\nGrade", "Investment\nRating",
        "Flowers/\nFruit", "Leaf\nColor", "Canopy\nDensity",
        "Key Observations",
    ]
    widths = [6, 18, 22, 10, 13, 10, 12, 14, 10, 10, 12, 60]

    for ci, (h, w) in enumerate(zip(headers, widths), 1):
        _hdr_cell(ws, 3, ci, h, bg=_CLR["inv_hdr2"])
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[3].height = 40

    sorted_results = sorted(analysis, key=lambda x: x.get("overall_health_score", 0), reverse=True)

    for ri, h in enumerate(sorted_results):
        row = ri + 4
        code = h.get("tree_code", "")
        tree = api_map.get(code, {})
        bg = _CLR["alt"] if ri % 2 else _CLR["white"]

        actual = tree.get("priceGroup", {}).get("actualPrice", 0)
        ship   = tree.get("priceGroup", {}).get("shippingCost", 0)
        total  = actual + ship
        rating = h.get("investment_rating", "MEDIUM")
        score  = h.get("overall_health_score", 0.0)

        row_vals = [
            ri + 1, code, tree.get("name", ""),
            tree.get("classification", ""), total, score,
            _health_grade(score), rating,
            "Yes" if h.get("flowers_or_fruit_visible") else "No",
            h.get("leaf_color_score"), h.get("canopy_density_score"),
            h.get("observations", ""),
        ]

        for ci, val in enumerate(row_vals, 1):
            cell = ws.cell(row=row, column=ci, value=val)
            cell.border = _border()
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.font = Font(size=9)
            cell.fill = _fill(bg)

            if ci == 6:  # health score
                cell.fill = _score_fill(val)
                cell.font = Font(bold=True, size=10)
            if ci == 8:  # rating
                cell.fill, cell.font = _rating_fill_font(rating)
            if ci == 12:  # observations
                cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
                cell.font = Font(size=8, italic=True)

        # Gold highlight for rank 1
        if ri == 0:
            for ci in range(1, 12):
                ws.cell(row=row, column=ci).fill = _fill(_CLR["HIGH_bg"])
                ws.cell(row=row, column=ci).font = Font(bold=True, size=9, color=_CLR["HIGH_fg"])

        ws.row_dimensions[row].height = 52

    ws.freeze_panes = "A4"

    # ── Best-pick summary box ──────────────────────────────────────────────────
    best = sorted_results[0]
    best_tree = api_map.get(best.get("tree_code", ""), {})
    sr = len(sorted_results) + 6

    ws.merge_cells(f"A{sr}:L{sr}")
    ws[f"A{sr}"] = "BEST INVESTMENT PICK – SUMMARY"
    ws[f"A{sr}"].font = Font(bold=True, size=12, color="FFFFFF")
    ws[f"A{sr}"].fill = _fill(_CLR["hdr_dark"])
    ws[f"A{sr}"].alignment = Alignment(horizontal="center")
    ws.row_dimensions[sr].height = 22

    details = [
        ("Tree Code",           best.get("tree_code", "")),
        ("Tree Name",           best_tree.get("name", "")),
        ("Classification",      best_tree.get("classification", "")),
        ("Total Cost (INR)",    best_tree.get("priceGroup", {}).get("actualPrice", 0) +
                                best_tree.get("priceGroup", {}).get("shippingCost", 0)),
        ("Overall Health",      f"{best.get('overall_health_score', 0)}/10  –  "
                                f"{_health_grade(best.get('overall_health_score', 0))}"),
        ("Flowers / Fruit",     "Yes" if best.get("flowers_or_fruit_visible") else "No"),
        ("Why Best Pick?",      best.get("observations", "")),
    ]

    for i, (label, val) in enumerate(details):
        r = sr + 1 + i
        lc = ws.cell(row=r, column=1, value=label)
        lc.font = Font(bold=True, size=9)
        lc.fill = _fill(_CLR["hdr_light"])
        lc.border = _border()
        ws.merge_cells(f"B{r}:L{r}")
        vc = ws.cell(row=r, column=2, value=val)
        vc.font = Font(size=9)
        vc.fill = _fill(_CLR["white"])
        vc.border = _border()
        vc.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 40 if label == "Why Best Pick?" else 18


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 3 – MANGO HEALTH RESEARCH
# ═══════════════════════════════════════════════════════════════════════════════
def _build_sheet3(wb: Workbook) -> None:
    ws = wb.create_sheet("Mango Health Research")

    ws.merge_cells("A1:F1")
    ws["A1"] = "MANGO TREE HEALTH RESEARCH – VISUAL ASSESSMENT FACTORS"
    ws["A1"].font = Font(bold=True, size=13, color="FFFFFF")
    ws["A1"].fill = _fill(_CLR["res_hdr"])
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:F2")
    ws["A2"] = (
        "Sources: UF/IFAS · Penn State PlantVillage · Frontiers in Microbiology "
        "· Tamil Nadu Agricultural University (TNAU) · CABI"
    )
    ws["A2"].font = Font(italic=True, size=9, color="FFFFFF")
    ws["A2"].fill = _fill("5B2482")
    ws["A2"].alignment = Alignment(horizontal="center")
    ws.row_dimensions[2].height = 16

    headers = ["#", "Health Factor", "What to Look For",
               "Healthy Appearance", "Unhealthy Signs", "Investment Risk"]
    widths  = [4, 26, 40, 38, 50, 16]

    for ci, (h, w) in enumerate(zip(headers, widths), 1):
        _hdr_cell(ws, 3, ci, h, bg=_CLR["res_hdr"])
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[3].height = 30

    for ri, row_data in enumerate(HEALTH_FACTORS):
        row_num = ri + 4
        bg = _CLR["res_alt"] if ri % 2 else _CLR["white"]
        risk = row_data[5]

        for ci, val in enumerate(row_data, 1):
            cell = ws.cell(row=row_num, column=ci, value=val)
            cell.border = _border()
            cell.alignment = Alignment(wrap_text=True, vertical="top",
                                       horizontal="center" if ci in (1, 6) else "left")
            cell.font = Font(size=9)
            cell.fill = _fill(bg)
            if ci == 2:
                cell.font = Font(bold=True, size=9)
            if ci == 6:
                cell.fill, cell.font = _risk_fill_font(risk)

        ws.row_dimensions[row_num].height = 72

    ws.freeze_panes = "A4"


# ═══════════════════════════════════════════════════════════════════════════════
# PUBLIC ENTRY POINT
# ═══════════════════════════════════════════════════════════════════════════════
def generate_excel_report(
    trees: list[dict],
    analysis: list[dict],
    output_path: Path,
) -> None:
    """
    Build and save the three-sheet Excel workbook.

    Parameters
    ----------
    trees       : raw tree dicts from the RentATree API
    analysis    : list of health assessment dicts from health_analyzer
    output_path : where to save the .xlsx file
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)

    health_map = {r["tree_code"]: r for r in analysis}
    api_map    = {t["treeCode"]:  t for t in trees}

    wb = Workbook()
    _build_sheet1(wb, trees, health_map)
    _build_sheet2(wb, trees, analysis, api_map)
    _build_sheet3(wb)

    wb.save(output_path)
    print(f"      Saved: {output_path}")
