"""Geometri tabel Word yang dibaca langsung dari XML.

Dipakai M2 untuk tabel di header/footer dan tabel informasi artikel: jumlah baris/kolom, lebar kolom,
tinggi baris, sel yang digabung (merge), perataan vertikal, dan apakah semua sisi sel punya border.
Satuan lebar dikembalikan dalam inci (1 inci = 1440 twips).
"""
from docx.oxml.ns import qn

TWIPS_PER_INCH = 1440
NO_BORDER = {"nil", "none"}
EDGE_ALIAS = {"start": "left", "end": "right"}
EDGE_NAMES = ("top", "left", "bottom", "right", "insideH", "insideV")


def _to_int(text):
    try:
        return int(text)
    except (TypeError, ValueError):
        return None


def read_borders(borders_el):
    """Elemen w:tblBorders / w:tcBorders / w:pBdr -> {sisi: (jenis_garis, ukuran_1/8_pt)}."""
    result = {}
    if borders_el is None:
        return result
    for child in borders_el:
        name = child.tag.split("}")[-1]
        name = EDGE_ALIAS.get(name, name)
        result[name] = (child.get(qn("w:val")), _to_int(child.get(qn("w:sz"))))
    return result


def is_visible(border):
    """Garis dianggap tampil bila ada dan jenisnya bukan none/nil."""
    return border is not None and border[0] is not None and border[0] not in NO_BORDER


def _style_table_borders(styles_el, style_id):
    """Border tabel dari style tabel, menelusuri basedOn (style turunan menang atas style dasar)."""
    merged, seen = {}, set()
    current = style_id
    if current is None:
        found = styles_el.xpath("w:style[@w:type='table'][@w:default='1']")
        current = found[0].get(qn("w:styleId")) if found else None
    while current and current not in seen:
        seen.add(current)
        found = styles_el.xpath(f"w:style[@w:styleId='{current}']")
        if not found:
            break
        style = found[0]
        for edge, value in read_borders(style.find(qn("w:tblPr") + "/" + qn("w:tblBorders"))).items():
            merged.setdefault(edge, value)
        based = style.find(qn("w:basedOn"))
        current = based.get(qn("w:val")) if based is not None else None
    return merged


def table_model(tbl, styles_el):
    """Model tabel: baris, kolom, lebar kolom, tinggi baris, sel (dengan merge), dan kelengkapan border."""
    grid = [_to_int(grid_col.get(qn("w:w"))) or 0 for grid_col in tbl.xpath("w:tblGrid/w:gridCol")]
    trs = tbl.findall(qn("w:tr"))
    cells = []
    row_heights = []
    for row_no, tr in enumerate(trs):
        height = tr.find(qn("w:trPr") + "/" + qn("w:trHeight"))
        row_heights.append({
            "twips": _to_int(height.get(qn("w:val"))) if height is not None else None,
            "rule": (height.get(qn("w:hRule")) or "atLeast") if height is not None else None,
        })
        before = tr.find(qn("w:trPr") + "/" + qn("w:gridBefore"))
        col_pointer = _to_int(before.get(qn("w:val"))) or 0 if before is not None else 0
        for tc in tr.findall(qn("w:tc")):
            tc_pr = tc.find(qn("w:tcPr"))
            span, vmerge, valign, width, own_borders = 1, None, None, None, {}
            if tc_pr is not None:
                span_el = tc_pr.find(qn("w:gridSpan"))
                span = _to_int(span_el.get(qn("w:val"))) or 1 if span_el is not None else 1
                merge_el = tc_pr.find(qn("w:vMerge"))
                if merge_el is not None:
                    vmerge = "restart" if merge_el.get(qn("w:val")) == "restart" else "continue"
                align_el = tc_pr.find(qn("w:vAlign"))
                valign = align_el.get(qn("w:val")) if align_el is not None else None
                width_el = tc_pr.find(qn("w:tcW"))
                if width_el is not None and width_el.get(qn("w:type")) in (None, "dxa"):
                    width = _to_int(width_el.get(qn("w:w")))
                own_borders = read_borders(tc_pr.find(qn("w:tcBorders")))
            cells.append({
                "row": row_no, "col": col_pointer, "span": span, "rowspan": 1, "vmerge": vmerge,
                "valign": valign, "width_twips": width, "own_borders": own_borders,
                "p_els": tc.findall(qn("w:p")),
            })
            col_pointer += span

    n_rows = len(trs)
    n_cols = len(grid) or max((item["col"] + item["span"] for item in cells), default=0)

    for cell in cells:                              # tinggi sel gabungan vertikal
        if cell["vmerge"] == "restart":
            below = cell["row"] + 1
            while any(other["row"] == below and other["col"] == cell["col"] and other["vmerge"] == "continue" for other in cells):
                cell["rowspan"] += 1
                below += 1

    col_twips = [None] * n_cols                     # lebar kolom: tcW sel tanpa merge, cadangan: tblGrid
    for cell in cells:
        if cell["span"] == 1 and cell["width_twips"] and cell["col"] < n_cols and col_twips[cell["col"]] is None:
            col_twips[cell["col"]] = cell["width_twips"]
    for col_no in range(n_cols):
        if col_twips[col_no] is None:
            col_twips[col_no] = grid[col_no] if col_no < len(grid) else 0

    # border efektif: tcBorders sel > tblBorders langsung > style tabel
    style_el = tbl.find(qn("w:tblPr") + "/" + qn("w:tblStyle"))
    style_id = style_el.get(qn("w:val")) if style_el is not None else None
    table_borders = _style_table_borders(styles_el, style_id)
    table_borders.update(read_borders(tbl.find(qn("w:tblPr") + "/" + qn("w:tblBorders"))))

    missing = []
    for cell in cells:
        last_row = cell["row"] + cell["rowspan"] - 1
        below_continues = any(other["row"] == last_row + 1 and other["col"] == cell["col"] and other["vmerge"] == "continue"
                              for other in cells)
        sides = {
            "top": (None if cell["vmerge"] == "continue" else
                    (table_borders.get("top") if cell["row"] == 0 else table_borders.get("insideH"))),
            "bottom": (None if below_continues else
                       (table_borders.get("bottom") if last_row == n_rows - 1 else table_borders.get("insideH"))),
            "left": table_borders.get("left") if cell["col"] == 0 else table_borders.get("insideV"),
            "right": table_borders.get("right") if cell["col"] + cell["span"] == n_cols else table_borders.get("insideV"),
        }
        skip = {"top"} if cell["vmerge"] == "continue" else set()
        if below_continues:
            skip.add("bottom")
        for edge, inherited in sides.items():
            if edge in skip:
                continue
            border = cell["own_borders"].get(edge, inherited)
            if not is_visible(border):
                missing.append({"row": cell["row"], "col": cell["col"], "edge": edge})

    return {
        "rows": n_rows, "cols": n_cols,
        "col_in": [round(twips / TWIPS_PER_INCH, 3) for twips in col_twips],
        "total_in": round(sum(col_twips) / TWIPS_PER_INCH, 3),
        "row_heights": row_heights,
        "cells": cells,
        "missing_borders": missing,
        "full_borders": not missing,
    }