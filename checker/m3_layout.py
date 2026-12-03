"""M3 (lanjutan) - pemeriksa header dan footer.

Setiap wilayah (header/footer halaman pertama, genap, ganjil) punya kriteria sendiri. Semua ukuran, font, dan
isi yang diharapkan dibaca dari `params` di data/rules.json, bukan ditulis mati di sini. Satu fungsi
`check_hf_region` melayani keenam wilayah; perbedaannya hanya pada `params`.
"""
import re

HF_LABEL = {"header_first": "Header halaman pertama", "header_odd": "Header halaman ganjil",
            "header_even": "Header halaman genap", "footer_first": "Footer halaman pertama",
            "footer_odd": "Footer halaman ganjil", "footer_even": "Footer halaman genap"}
ALIGN_ID = {"left": "rata kiri", "center": "rata tengah", "right": "rata kanan",
            "justify": "rata kiri-kanan (justify)"}
VALIGN_ID = {"center": "tengah", "top": "atas", "bottom": "bawah"}
EDGE_ID = {"top": "atas", "bottom": "bawah", "left": "kiri", "right": "kanan",
           "insideH": "garis dalam horizontal", "insideV": "garis dalam vertikal"}
TABLE_HINT = ("Gunakan header/footer bawaan template (salin tabelnya), jangan mengetik ulang sebagai paragraf "
              "biasa.")


def _flat(text):
    return re.sub(r"[^a-z0-9]", "", (text or "").lower())


def _near(have, want, tol):
    return have is not None and abs(have - want) <= tol + 1e-9


def _inch(value):
    return f"{value:.2f}".replace(".", ",") + "\""


def _pt(value):
    return f"{value:g}".replace(".", ",")


def _check_flag(pd, prm, res, label):
    flag = prm.get("require_flag")
    if flag == "different_first" and not pd.hf_flags.get("different_first"):
        res.add("Opsi 'Different First Page' tidak aktif; header/footer halaman pertama tidak akan tampil berbeda.",
                suggestion="Layout > Page Setup > Layout > centang 'Different first page'.")
    if flag == "odd_even" and not pd.hf_flags.get("odd_even"):
        res.add("Opsi 'Different Odd & Even Pages' tidak aktif; header/footer halaman genap diabaikan.",
                suggestion="Layout > Page Setup > Layout > centang 'Different odd and even'.")


def _check_table_shape(res, label, tbl, spec):
    """Jumlah baris/kolom, lebar, border penuh, dan tinggi baris minimal. False bila ukuran tabel tidak sesuai."""
    tol = spec.get("width_tolerance_in", 0.02)
    if tbl["rows"] != spec["rows"] or tbl["cols"] != spec["cols"]:
        res.add(f"{label}: tabel {tbl['rows']} baris x {tbl['cols']} kolom; seharusnya {spec['rows']} baris x "
                f"{spec['cols']} kolom.", suggestion=TABLE_HINT)
        return False
    if not _near(tbl["total_in"], spec["total_in"], tol):
        res.add(f"{label}: lebar total tabel {_inch(tbl['total_in'])}; seharusnya {_inch(spec['total_in'])}.",
                suggestion=TABLE_HINT)
    for number, (have, want) in enumerate(zip(tbl["col_in"], spec["col_in"]), 1):
        if not _near(have, want, tol):
            res.add(f"{label}: lebar kolom {number} {_inch(have)}; seharusnya {_inch(want)}.", suggestion=TABLE_HINT)
    if spec.get("full_borders") and not tbl["full_borders"]:
        edges = sorted({EDGE_ID[miss["edge"]] for miss in tbl["missing_borders"]})
        res.add(f"{label}: border tabel tidak penuh (sisi {', '.join(edges)} tidak bergaris); seharusnya All Borders.",
                suggestion="Table Design > Borders > All Borders.")
    if spec.get("min_row_in"):
        height = tbl["row_heights"][0] if tbl["row_heights"] else {"twips": None, "rule": None}
        want_twips = round(spec["min_row_in"] * 1440)
        tolerance_twips = round(tol * 1440)
        if not height["twips"]:
            res.add(f"{label}: tinggi baris belum diatur; seharusnya minimal {_inch(spec['min_row_in'])} (At least).",
                    suggestion="Table Properties > Row > Specify height, mode 'At least'.")
        else:
            mode = {"atLeast": "At least", "exact": "Exactly", "auto": "Auto"}.get(height["rule"], height["rule"])
            if height["twips"] + tolerance_twips < want_twips:
                res.add(f"{label}: tinggi baris {_inch(height['twips'] / 1440)} ({height['twips']} twips, mode {mode}); "
                        f"seharusnya minimal {_inch(spec['min_row_in'])} ({want_twips} twips).",
                        suggestion="Table Properties > Row > Specify height, mode 'At least'.")
            elif height["rule"] == "exact":
                res.add(f"{label}: tinggi baris memakai mode 'Exactly'; seharusnya 'At least' (minimal "
                        f"{_inch(spec['min_row_in'])}).", severity="warning",
                        suggestion="Table Properties > Row > Row height is: At least.")
    return True


def _check_cell(res, label, cell, spec, tolerance):
    paras = cell["paras"]
    texts = [para for para in paras if para["text"]]
    full = " ".join(para["text"] for para in texts)
    if spec.get("empty") and (full or any(para["page_field"] for para in paras)):
        res.add(f"{label} harus dibiarkan kosong, tetapi berisi '{full[:40] or 'nomor halaman'}'.",
                suggestion="Kosongkan kolom ini seperti pada template.")
    if spec.get("text") and _flat(spec["text"]) not in _flat(full):
        res.add(f"{label} harus berisi teks '{spec['text']}'" + (f", tetapi berisi '{full[:60]}'." if full else "."),
                suggestion="Gunakan teks header/footer bawaan template.")
    if spec.get("page_field") and not any(para["page_field"] for para in paras):
        res.add(f"{label} tidak memuat nomor halaman otomatis (field PAGE).",
                suggestion="Insert > Page Number, bukan mengetik angka manual.")
    if spec.get("paragraphs") and len(texts) != spec["paragraphs"]:
        res.add(f"{label} berisi {len(texts)} paragraf berteks; seharusnya {spec['paragraphs']} paragraf.",
                suggestion=spec.get("paragraphs_hint", ""))
    if spec.get("logo") and not any(para["has_drawing"] for para in paras):
        res.add(f"{label} tidak memuat logo (gambar).", severity="warning",
                suggestion="Sisipkan logo jurnal dari template.")

    targets = [para for para in paras if (para["text"] or para["page_field"]) and para["fonts"]]
    bad = []
    fonts = sorted({font_name for para in targets for font_name in para["fonts"]})
    if spec.get("font") and any(font_name != spec["font"].lower() for font_name in fonts):
        bad.append(f"font {', '.join(font_name or 'tidak terdeteksi' for font_name in fonts)} (seharusnya {spec['font']})")
    sizes = sorted({size_value for para in targets for size_value in para["sizes"]})
    if spec.get("size_pt") and any(not _near(size_value, spec["size_pt"], tolerance) for size_value in sizes):
        bad.append(f"ukuran {', '.join(_pt(size_value) for size_value in sizes)} pt (seharusnya {_pt(spec['size_pt'])} pt)")
    if spec.get("bold") and not all(para["bold"] for para in targets):
        bad.append("tidak tebal (bold)")
    if spec.get("alignment") and any(para["alignment"] != spec["alignment"] for para in targets):
        have = sorted({ALIGN_ID.get(para["alignment"], para["alignment"]) for para in targets if para["alignment"] != spec["alignment"]})
        bad.append(f"perataan {', '.join(have)} (seharusnya {ALIGN_ID.get(spec['alignment'], spec['alignment'])})")
    if spec.get("valign") and (cell["valign"] or "top") != spec["valign"]:
        have = VALIGN_ID.get(cell["valign"] or "top", cell["valign"])
        bad.append(f"rata vertikal {have} (seharusnya {VALIGN_ID.get(spec['valign'], spec['valign'])})")
    if bad:
        res.add(f"{label}: " + "; ".join(bad) + ".", severity="warning",
                suggestion="Samakan dengan header/footer bawaan template.")


def _check_table_region(pd, prm, res, key, label, region):
    tables = region["detail"]["tables"]
    spec = prm["table"]
    if not tables:
        res.add(f"{label} tidak berada di dalam tabel; template memakai tabel {spec['rows']} baris x "
                f"{spec['cols']} kolom.", suggestion=TABLE_HINT)
        return
    if region["has_table"] and not region["in_table"]:
        res.add(f"{label}: sebagian isinya (teks atau nomor halaman) berada di luar tabel.", suggestion=TABLE_HINT)
    tbl = tables[0]
    res.note = f"tabel {tbl['rows']}x{tbl['cols']}, lebar {_inch(tbl['total_in'])}"
    if not _check_table_shape(res, label, tbl, spec):
        return
    defaults, tolerance = prm.get("cell_defaults", {}), prm.get("size_tolerance", 0.1)
    for number, cell_spec in sorted(prm.get("cells", {}).items(), key=lambda kv: int(kv[0])):
        cell = next((cell_item for cell_item in tbl["cells"] if cell_item["row"] == 0 and cell_item["col"] == int(number) - 1), None)
        if cell is None:
            res.add(f"{label}: kolom {number} tidak ditemukan.", suggestion=TABLE_HINT)
            continue
        _check_cell(res, f"{label}, kolom {number}", cell, {**defaults, **cell_spec}, tolerance)
    if prm.get("article_lines"):
        _check_article_lines(pd, prm, res, label, tbl)


def _check_article_lines(pd, prm, res, label, tbl):
    """Footer genap: paragraf 1 = judul artikel (tebal), paragraf 2 = daftar penulis."""
    cell = next((cell_item for cell_item in tbl["cells"] if cell_item["row"] == 0 and cell_item["col"] == 0), None)
    if cell is None:
        return
    lines = [para for para in cell["paras"] if para["text"]]
    if len(lines) < 2:
        return                                         # jumlah paragraf sudah dilaporkan oleh _check_cell
    if any(ph.lower() in " ".join(para["text"] for para in lines).lower() for ph in prm.get("placeholders", [])):
        return                                         # sisa teks template dilaporkan terpisah
    title, names = pd.title, [author["name"] for author in pd.author_names]
    if title is not None and _flat(lines[0]["text"]) != _flat(title.text):
        res.add(f"{label}: baris 1 harus sama dengan judul artikel ('{title.text[:70]}'), tetapi berisi "
                f"'{lines[0]['text'][:70]}'.", suggestion="Salin judul artikel ke baris 1 footer.")
    if title is not None and not lines[0]["bold"]:
        res.add(f"{label}: judul artikel pada baris 1 harus dicetak tebal (bold).", severity="warning",
                suggestion="Blok baris 1, tekan Ctrl+B.")
    missing = [name for name in names if _flat(name) not in _flat(lines[1]["text"])]
    if names and missing:
        res.add(f"{label}: baris 2 harus sama dengan daftar penulis; nama belum tercantum: "
                f"{', '.join(missing)}.", suggestion="Salin daftar penulis (tanpa angka penanda) ke baris 2 footer.")


def _check_paragraph_region(prm, res, label, region):
    """Header ganjil: paragraf biasa dengan font tertentu dan hanya border bawah."""
    spec = prm["paragraph"]
    paras = [para for para in region["detail"]["paras"] if para["text"]]
    if not paras:
        res.add(f"{label}: teks berada di dalam tabel; template memakai paragraf biasa dengan garis bawah.",
                suggestion="Gunakan header bawaan template.")
        return
    full = " ".join(para["text"] for para in paras)
    res.note = f"{len(paras)} paragraf"
    for word in spec.get("must_contain", []):
        if _flat(word) not in _flat(full):
            res.add(f"{label} wajib memuat kata '{word}'.", suggestion="Gunakan header bawaan template.")
    bad = []
    fonts = sorted({font_name for para in paras for font_name in para["fonts"]})
    if spec.get("font") and any(font_name != spec["font"].lower() for font_name in fonts):
        bad.append(f"font {', '.join(font_name or 'tidak terdeteksi' for font_name in fonts)} (seharusnya {spec['font']})")
    sizes = sorted({size_value for para in paras for size_value in para["sizes"]})
    if spec.get("size_pt") and any(not _near(size_value, spec["size_pt"], prm.get("size_tolerance", 0.1)) for size_value in sizes):
        bad.append(f"ukuran {', '.join(_pt(size_value) for size_value in sizes)} pt (seharusnya {_pt(spec['size_pt'])} pt)")
    if spec.get("alignment") and any(para["alignment"] != spec["alignment"] for para in paras):
        bad.append(f"perataan bukan {ALIGN_ID.get(spec['alignment'], spec['alignment'])}")
    if bad:
        res.add(f"{label}: " + "; ".join(bad) + ".", severity="warning",
                suggestion="Samakan dengan header bawaan template.")

    want_eighths = round(spec["bottom_border_pt"] * 8)               # w:sz dalam seperdelapan poin
    tol_eighths = spec.get("border_tolerance_pt", 0.25) * 8
    wrong_bottom, extra = [], set()
    for para in paras:
        bottom = para["borders"].get("bottom")
        if bottom is None or bottom[0] is None or bottom[0] in ("nil", "none"):
            wrong_bottom.append("tidak ada")
        elif bottom[1] is None or abs(bottom[1] - want_eighths) > tol_eighths + 1e-9:
            wrong_bottom.append("tebal " + (_pt(bottom[1] / 8) + " pt" if bottom[1] else "tidak terbaca"))
        for edge in ("top", "left", "right"):
            line = para["borders"].get(edge)
            if line is not None and line[0] not in (None, "nil", "none"):
                extra.add(EDGE_ID[edge])
    if wrong_bottom:
        res.add(f"{label}: border bawah {wrong_bottom[0]}; seharusnya garis bawah {_pt(spec['bottom_border_pt'])} pt.",
                suggestion="Borders > Bottom Border, Width 2 1/4 pt.")
    if extra:
        res.add(f"{label}: hanya boleh memiliki border bawah, tetapi ada border {', '.join(sorted(extra))}.",
                suggestion="Borders > hapus border atas, kiri, dan kanan (pilih Bottom Border saja).")


def check_hf_region(pd, prm, res, opt):
    key = prm["region"]
    label = HF_LABEL[key]
    region = pd.headers_footers[key]
    _check_flag(pd, prm, res, label)
    if not region["defined"] or (not region["text"] and not region["page_field"] and not region["has_drawing"]):
        res.add(f"{label} kosong atau tidak terdefinisi.", suggestion="Pulihkan header/footer dari template jurnal.")
        return
    if prm.get("table"):
        _check_table_region(pd, prm, res, key, label, region)
    elif prm.get("paragraph"):
        _check_paragraph_region(prm, res, label, region)
    for placeholder in prm.get("placeholders", []):
        if placeholder.lower() in region["text"].lower():
            res.add(f"{label} masih memuat teks bawaan template ('{placeholder}').", severity="warning",
                    suggestion="Ganti dengan data naskah ini.")
            break
    for field_text in prm.get("editor_fields", []):
        if field_text.lower() in region["text"].lower():
            res.add(f"{label}: kolom volume/nomor/halaman/bulan-tahun diisi oleh editor; abaikan jika naskah "
                    "belum terbit.", severity="info", comment=False)
            break