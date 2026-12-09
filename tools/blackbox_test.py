"""blackbox_test.py - pengujian black box otomatis: partisi ekuivalensi (EP) dan analisis nilai batas (BVA).

Setiap kasus uji = satu naskah dasar bebas cacat yang diubah pada SATU masukan (mis. jumlah kata abstrak = 251),
lalu diperiksa oleh sistem. Yang dibandingkan hanya keluaran kriteria terkait (black box, tanpa melihat kode):

    hasil diharapkan  "pass"   : masukan berada pada partisi/nilai valid, kriteria harus SESUAI
                      "detect" : masukan melanggar aturan, kriteria harus MENDETEKSI (status peringatan atau tidak sesuai)
    hasil aktual      status kriteria dari sistem: pass / warn / fail
    hasil uji         SESUAI bila aktual = diharapkan, TIDAK SESUAI bila tidak, DILEWATI bila perubahan tidak bisa
                      diterapkan pada naskah dasar, GALAT bila penyuntingan gagal

Teknik pada tiap kasus:
    EP-valid     perwakilan partisi masukan yang valid
    EP-invalid   perwakilan partisi masukan yang tidak valid (satu jenis pelanggaran)
    BVA          nilai tepat pada batas dan sesaat di dalam/di luar batas (mengikuti params di data/rules.json)
    Kontrol      naskah dasar tanpa perubahan: seluruh 17 kriteria harus sesuai

Pemakaian:
    python tools/blackbox_test.py naskah/T01-Base.docx --out hasil_blackbox
    python tools/blackbox_test.py "naskah/*-Base.docx" --out hasil_blackbox --only K10,K13
    python tools/blackbox_test.py naskah/T01-Base.docx --simpan-dokumen     # simpan docx tiap kasus uji
    python tools/blackbox_test.py naskah/T01-Base.docx --daftar              # hanya tampilkan daftar kasus uji

Keluaran (folder --out):
    blackbox_hasil.csv        satu baris per kasus uji per naskah dasar (bukti rinci)
    blackbox_ringkasan.csv    ringkasan per kriteria (jumlah kasus, sesuai, tidak sesuai, persentase)
    blackbox_laporan.md       tabel siap tempel ke Bab 4, dikelompokkan per kriteria
    blackbox_hasil.json       data mentah

Catatan:
  * Kasus yang memakai operator make_variants.py (EP-invalid) memakai kode yang sama, mis. K10c = abstrak bersitasi.
  * Header/footer yang diubah selalu milik section pertama, sama dengan yang dibaca sistem.
  * Verifikasi Crossref tidak dijalankan di sini (lihat run_batch.py dan varian R01).
  * Kasus jumlah halaman memakai metadata/LibreOffice seperti make_variants.py; tanpa LibreOffice jumlah halaman
    diasumsikan sama dengan target.
"""
import argparse
import csv
import glob
import json
import random
import shutil
import sys
import tempfile
from collections import OrderedDict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
sys.path.insert(0, str(HERE))

from docx.enum.text import WD_ALIGN_PARAGRAPH                # noqa: E402
from docx.shared import Pt, Twips                            # noqa: E402

import docx_edit as E                                        # noqa: E402
import make_variants as mv                                   # noqa: E402
from checker import m2_parser, m3_rules, m4_citations        # noqa: E402

VERSION = "1.0"
NotApplicable = mv.NotApplicable


@dataclass
class Case:
    criterion: int
    technique: str            # EP-valid | EP-invalid | BVA
    scenario: str
    value: str                # nilai uji yang tampil di laporan
    expected: str             # "pass" | "detect"
    build: Callable
    jenis: str = "orisinal"   # jenis artikel untuk batas halaman


CASES = []


def case(criterion, technique, scenario, value, expected, build, jenis="orisinal"):
    CASES.append(Case(criterion, technique, scenario, value, expected, build, jenis))


def use_operator(code):
    """Bangun masukan dengan operator make_variants.py (cacat jenis tertentu)."""
    return lambda ctx: mv.OPS[code].func(ctx)


def twips_of_cm(value_cm):
    return round(value_cm * 1440 / 2.54)


# ---------------------------------------------------------------------------------------------------------------
# Pembangun masukan (parameter berubah, bentuk lain tetap)
# ---------------------------------------------------------------------------------------------------------------
def set_margin(side, value_cm):
    def build(ctx):
        for section in ctx.doc.sections:
            setattr(section, side, Twips(twips_of_cm(value_cm)))
    return build


def set_pages(target):
    return lambda ctx: mv._k16(ctx, target)


# --- header/footer ---
def region_runs(ctx, region, column):
    part, _, cell = mv._region_cell(ctx, region, column)
    runs = list(mv._every_run(mv._text_paragraphs(mv._cell_paragraphs(part, cell))))
    if not runs:
        raise NotApplicable(f"kolom {column} pada {region} tidak bertulisan")
    return runs


def set_row_height(region, twips):
    return lambda ctx: mv._set_row_height(mv._hf_table(ctx, region)[1], twips)


def set_widths(region, widths_in):
    return lambda ctx: mv._set_column_widths(mv._hf_table(ctx, region)[1], widths_in)


def set_cell_size(region, column, points):
    def build(ctx):
        for run in region_runs(ctx, region, column):
            run.font.size = Pt(points)
    return build


def set_cell_font(region, column, name):
    def build(ctx):
        for run in region_runs(ctx, region, column):
            run.font.name = name
    return build


def set_cell_alignment(region, column, alignment):
    def build(ctx):
        part, _, cell = mv._region_cell(ctx, region, column)
        for paragraph in mv._cell_paragraphs(part, cell):
            paragraph.alignment = alignment
    return build


def set_cell_valign(region, column, value):
    def build(ctx):
        _, _, cell = mv._region_cell(ctx, region, column)
        mv._set_vertical_align(cell, value)
    return build


def footer_even_remove_line(number):
    def build(ctx):
        line = mv._footer_even_line(ctx, number)
        E.delete_paragraph(line)
    return build


def footer_even_add_line(ctx):
    last = mv._footer_even_line(ctx, 2)
    new = E.clone_after(last)
    E.replace_range(new, 0, len(E.par_text(new)), "Baris tambahan")


def header_odd_border(size_eighths):
    def build(ctx):
        for paragraph in mv._header_odd_paragraphs(ctx):
            mv._set_paragraph_border(paragraph, "bottom", "single", size_eighths)
    return build


def header_odd_size(points):
    def build(ctx):
        for run in mv._every_run(mv._header_odd_paragraphs(ctx)):
            run.font.size = Pt(points)
    return build


# --- judul dan penulis ---
def set_title_words(count):
    def build(ctx):
        paragraph = mv._title_par(ctx)
        text = E.par_text(paragraph)
        words = text.split()
        if count <= len(words):
            new_words = words[:count]
        else:
            new_words = words + [mv.NEUTRAL[index % len(mv.NEUTRAL)] for index in range(count - len(words))]
        ctx.mark(paragraph)
        E.replace_range(paragraph, 0, len(text), " ".join(new_words))
    return build


def set_title_format(size_pt=None, alignment=None, space_after_pt=None):
    def build(ctx):
        paragraph = mv._title_par(ctx)
        for run in E.inline_runs(paragraph):
            if size_pt is not None:
                run.font.size = Pt(size_pt)
        if alignment is not None:
            paragraph.alignment = alignment
        if space_after_pt is not None:
            paragraph.paragraph_format.space_after = Pt(space_after_pt)
    return build


def set_heading_size(points):
    def build(ctx):
        for heading in mv._all_heads(ctx):
            for run in E.inline_runs(ctx.paras[heading.idx]):
                run.font.size = Pt(points)
    return build


def set_heading_spacing(value):
    def build(ctx):
        for heading in mv._all_heads(ctx):
            ctx.paras[heading.idx].paragraph_format.line_spacing = value
    return build


def set_heading_font(name):
    def build(ctx):
        for heading in mv._all_heads(ctx):
            for run in E.inline_runs(ctx.paras[heading.idx]):
                run.font.name = name
    return build


def set_author_sizes(author_pt=None, affiliation_pt=None):
    def build(ctx):
        targets = []
        if author_pt is not None and ctx.pd.authors is not None:
            targets.append((ctx.paras[ctx.pd.authors.idx], author_pt))
        if affiliation_pt is not None:
            targets += [(ctx.paras[info.idx], affiliation_pt) for info in ctx.pd.affiliations]
        if not targets:
            raise NotApplicable("baris penulis/afiliasi tidak ditemukan")
        for paragraph, points in targets:
            for run in E.inline_runs(paragraph):
                run.font.size = Pt(points)
    return build


# --- abstrak dan kata kunci ---
def set_abstract_words(count):
    def build(ctx):
        mv._abstract_pars(ctx)
        words = ctx.pd.abstract_text.split()
        pool = []
        while len(pool) < count:
            pool += words
        mv._set_abstract(ctx, " ".join(pool[:count]))
    return build


def write_keywords(ctx, keywords):
    mode, label, match, keyword_paragraphs = mv._kw_info(ctx)
    ctx.mark(label)
    if mode == "inline":
        text = E.par_text(label)
        E.replace_range(label, match.start(2), len(text), mv._kw_sep(text).join(keywords))
        return
    last = keyword_paragraphs[-1]
    for index, keyword in enumerate(keywords):
        if index < len(keyword_paragraphs):
            target = keyword_paragraphs[index]
        else:
            target = E.clone_after(last)
            last = target
        E.replace_range(target, 0, len(E.par_text(target)), keyword)
    for surplus in keyword_paragraphs[len(keywords):]:
        E.delete_paragraph(surplus)


def set_keyword_count(count):
    def build(ctx):
        pool = sorted({keyword.lower() for keyword in list(ctx.pd.keywords) + mv.EXTRA_KW})
        if len(pool) < count:
            raise NotApplicable(f"hanya tersedia {len(pool)} kata kunci uji")
        write_keywords(ctx, pool[:count])
    return build


def set_keywords(keywords):
    return lambda ctx: write_keywords(ctx, keywords)


def reverse_keywords(ctx):
    keywords = list(ctx.pd.keywords)
    if len(keywords) < 2:
        raise NotApplicable("kata kunci kurang dari 2")
    write_keywords(ctx, sorted(keywords, key=str.lower, reverse=True))


# --- isi naskah ---
def body_paragraphs(ctx):
    paragraphs = [ctx.paras[info.idx] for info in ctx.body(15, None, ("body",))]
    if not paragraphs:
        raise NotApplicable("tidak ada paragraf isi")
    return paragraphs


def set_body_size(points):
    def build(ctx):
        for paragraph in body_paragraphs(ctx):
            for run in E.inline_runs(paragraph):
                run.font.size = Pt(points)
    return build


def set_body_spacing(value):
    def build(ctx):
        for paragraph in body_paragraphs(ctx):
            paragraph.paragraph_format.line_spacing = value
    return build


def set_body_indent(value_cm):
    def build(ctx):
        for paragraph in body_paragraphs(ctx):
            paragraph.paragraph_format.first_line_indent = Twips(twips_of_cm(value_cm))
    return build


def set_intro_count(target):
    """Ubah jumlah paragraf Pendahuluan: gabungkan bila kelebihan, pecah di batas kalimat bila kurang."""
    def build(ctx):
        objects = [ctx.paras[info.idx] for info in mv._intro(ctx)]
        if not objects:
            raise NotApplicable("Pendahuluan tidak ditemukan")
        if len(objects) > target:
            keep = objects[target - 1]
            ctx.mark(keep)
            for surplus in objects[target:]:
                mv._merge_into(keep, surplus)
            return
        count = len(objects)
        for _ in range(60):
            if count >= target:
                break
            best = None
            for paragraph in objects:
                text = E.par_text(paragraph)
                spans = E.sentence_spans(text)
                for position in range(1, len(spans)):
                    left, right = text[:spans[position][0]], text[spans[position][0]:]
                    if len(left.split()) >= 15 and len(right.split()) >= 15:
                        score = abs(len(left.split()) - len(right.split()))
                        if best is None or score < best[0]:
                            best = (score, paragraph, spans[position][0], len(right) - len(right.lstrip()))
            if best is None:
                break
            _, paragraph, cut, whitespace = best
            text = E.par_text(paragraph)
            new = E.clone_after(paragraph)
            E.replace_range(paragraph, cut, len(text), "")
            E.replace_range(new, 0, cut + whitespace, "")
            objects.insert(objects.index(paragraph) + 1, new)
            ctx.mark(paragraph)
            count += 1
        if count < target:
            raise NotApplicable(f"Pendahuluan hanya dapat dipecah menjadi {count} paragraf")
    return build


def set_reference_count(keep):
    """Pertahankan `keep` referensi pertama; sitasi bernomor di atasnya dibuang (logika sama dengan K17a)."""
    def build(ctx):
        references = mv._refs(ctx)
        if len(references) < keep:
            raise NotApplicable(f"referensi pada naskah dasar hanya {len(references)}")
        if len(references) == keep:
            return
        for citation in ctx.pd.citations:
            if max(citation["nums"]) > keep:
                paragraph = ctx.paras[citation["idx"]]
                text = E.par_text(paragraph)
                for start, end, replacement in reversed(mv._cite_edits(text, keep)):
                    if not replacement:
                        if text[end:end + 1] in ("", ".", ",", ";", ":", ")"):
                            while start > 0 and text[start - 1] in " ,":
                                start -= 1
                        else:
                            while end < len(text) and text[end] == " ":
                                end += 1
                    E.replace_range(paragraph, start, end, replacement)
        first = True
        for reference in references:
            if reference["num"] is not None and reference["num"] > keep:
                paragraph = ctx.paras[reference["idx"]]
                if first:
                    ctx.mark(paragraph)
                    first = False
                E.delete_paragraph(paragraph)
    return build


# ---------------------------------------------------------------------------------------------------------------
# Daftar kasus uji
# ---------------------------------------------------------------------------------------------------------------
def define_cases():
    # K01 pengaturan dokumen -------------------------------------------------------------------------------------
    case(1, "EP-invalid", "Ukuran kertas Letter", "21,59 x 27,94 cm", "detect", use_operator("K01a"))
    case(1, "EP-invalid", "Ukuran kertas A5", "14,8 x 21 cm", "detect", use_operator("K01b"))
    for side, nominal, label in (("top_margin", 2.5, "atas"), ("right_margin", 2.0, "kanan")):
        for delta, expected, technique in ((-0.1, "pass", "BVA"), (0.1, "pass", "BVA"),
                                           (-0.11, "detect", "BVA"), (0.11, "detect", "BVA")):
            value = round(nominal + delta, 2)
            case(1, technique, f"Margin {label} {value:g} cm (nominal {nominal:g} cm, toleransi 0,1 cm)",
                 f"{value:g} cm", expected, set_margin(side, value))
    case(1, "EP-invalid", "Margin atas jauh dari nominal", "3,5 cm", "detect", set_margin("top_margin", 3.5))
    case(1, "EP-invalid", "Bagian identitas 2 kolom (seharusnya 1)", "identitas 2 kolom", "detect", use_operator("K01e"))
    case(1, "EP-invalid", "Isi naskah memakai jumlah kolom yang bukan kebijakan jurnal", "isi bukan kolom wajib",
         "detect", use_operator("K01f"))
    case(1, "BVA", "Penelitian orisinal tepat 12 halaman (batas)", "12 halaman", "pass", set_pages(12))
    case(1, "BVA", "Penelitian orisinal 13 halaman (melewati batas)", "13 halaman", "detect", set_pages(13))
    case(1, "BVA", "Artikel review tepat 16 halaman (batas)", "16 halaman, review", "pass", set_pages(16), "review")
    case(1, "BVA", "Artikel review 17 halaman (melewati batas)", "17 halaman, review", "detect", set_pages(17), "review")

    # K02 header halaman pertama ---------------------------------------------------------------------------------
    for twips, expected, label in ((1166, "pass", "0,81 inci (nominal)"), (1138, "pass", "0,79 inci (batas bawah toleransi)"),
                                   (1123, "detect", "0,78 inci (di luar toleransi)"), (720, "detect", "0,50 inci")):
        case(2, "BVA", f"Tinggi baris minimal 0,81 inci, diuji {label}", f"{twips} twips", expected,
             set_row_height("header_first", twips))
    for first, expected, label in ((2.32, "pass", "nominal"), (2.33, "pass", "dalam toleransi 0,02 inci"),
                                   (2.35, "detect", "di luar toleransi"), (3.32, "detect", "jauh dari nominal")):
        case(2, "BVA", f"Lebar kolom 1 header (nominal 2,32 inci), diuji {label}", f"{first:g} inci", expected,
             set_widths("header_first", [first, round(6.5 - first, 2)]))
    case(2, "EP-invalid", "Border tabel dihapus", "tanpa border", "detect", use_operator("K02c"))
    case(2, "EP-invalid", "Opsi Different First Page dimatikan", "opsi nonaktif", "detect", use_operator("K02g"))
    case(2, "EP-invalid", "Header diketik sebagai paragraf biasa", "bukan tabel", "detect", use_operator("K02h"))
    case(2, "EP-invalid", "Logo kolom 1 dihapus", "tanpa logo", "detect", use_operator("K02i"))
    case(2, "EP-invalid", "Teks header diubah", "teks lain", "detect", use_operator("K02f"))
    for points, expected in ((14, "pass"), (13.5, "detect"), (14.5, "detect"), (12, "detect")):
        case(2, "BVA", "Ukuran huruf judul jurnal (nominal 14 pt)", f"{points:g} pt", expected,
             set_cell_size("header_first", 2, points))
    case(2, "EP-invalid", "Font judul jurnal Arial", "Arial", "detect", set_cell_font("header_first", 2, "Arial"))
    case(2, "EP-invalid", "Judul jurnal rata kiri dan rata atas", "kiri + atas", "detect", use_operator("K02e"))

    # K03 footer halaman pertama ---------------------------------------------------------------------------------
    for first, expected, label in ((6.0, "pass", "nominal"), (6.01, "pass", "dalam toleransi"),
                                   (6.03, "detect", "di luar toleransi"), (5.0, "detect", "jauh dari nominal")):
        case(3, "BVA", f"Lebar kolom 1 footer (nominal 6,00 inci), diuji {label}", f"{first:g} inci", expected,
             set_widths("footer_first", [first, round(6.5 - first, 2)]))
    case(3, "EP-invalid", "Nomor halaman diketik manual", "tanpa field PAGE", "detect", use_operator("K03a"))
    case(3, "EP-invalid", "Kolom 1 berisi teks", "kolom 1 terisi", "detect", use_operator("K03b"))
    case(3, "EP-invalid", "Nomor halaman rata kiri", "rata kiri", "detect", use_operator("K03c"))
    case(3, "EP-invalid", "Border tabel dihapus", "tanpa border", "detect", use_operator("K03e"))
    case(3, "EP-invalid", "Footer diketik sebagai paragraf biasa", "bukan tabel", "detect", use_operator("K03f"))

    # K04 header halaman genap -----------------------------------------------------------------------------------
    case(4, "EP-invalid", "Opsi Different Odd & Even dimatikan", "opsi nonaktif", "detect", use_operator("K04a"))
    case(4, "EP-invalid", "Nomor E-ISSN diubah", "0000-0000", "detect", use_operator("K04b"))
    case(4, "EP-invalid", "Font header Arial", "Arial", "detect", use_operator("K04c"))
    case(4, "EP-invalid", "Kolom 2 rata kiri", "rata kiri", "detect", use_operator("K04d"))
    for first, expected, label in ((4.0, "pass", "nominal"), (4.01, "pass", "dalam toleransi"),
                                   (4.03, "detect", "di luar toleransi"), (3.0, "detect", "jauh dari nominal")):
        case(4, "BVA", f"Lebar kolom 1 header genap (nominal 4,00 inci), diuji {label}", f"{first:g} inci", expected,
             set_widths("header_even", [first, 1.25, round(6.5 - first - 1.25, 2)]))
    case(4, "EP-invalid", "Border tabel dihapus", "tanpa border", "detect", use_operator("K04f"))
    case(4, "EP-invalid", "Header diketik sebagai paragraf biasa", "bukan tabel", "detect", use_operator("K04g"))

    # K05 footer halaman genap -----------------------------------------------------------------------------------
    case(5, "EP-invalid", "Footer hanya berisi nomor halaman", "1 elemen", "detect", use_operator("K05a"))
    case(5, "EP-invalid", "Baris 1 bukan judul artikel", "judul lain", "detect", use_operator("K05b"))
    case(5, "EP-invalid", "Judul pada footer tidak tebal", "tidak bold", "detect", use_operator("K05c"))
    case(5, "EP-invalid", "Baris 2 bukan daftar penulis artikel", "penulis lain", "detect", use_operator("K05d"))
    case(5, "BVA", "Jumlah paragraf kolom 1 = 1 (batas bawah, seharusnya 2)", "1 paragraf", "detect",
         footer_even_remove_line(2))
    case(5, "BVA", "Jumlah paragraf kolom 1 = 3 (di atas 2)", "3 paragraf", "detect", footer_even_add_line)
    for points, expected in ((8, "pass"), (8.5, "detect"), (7.5, "detect"), (10, "detect")):
        case(5, "BVA", "Ukuran huruf kolom 1 footer genap (nominal 8 pt)", f"{points:g} pt", expected,
             set_cell_size("footer_even", 1, points))
    case(5, "EP-invalid", "Nomor halaman rata kiri", "rata kiri", "detect", use_operator("K05f"))
    case(5, "EP-invalid", "Nomor halaman rata atas", "vertikal atas", "detect", use_operator("K05g"))
    case(5, "EP-invalid", "Nomor halaman diketik manual", "tanpa field PAGE", "detect", use_operator("K05h"))
    case(5, "EP-invalid", "Border tabel dihapus", "tanpa border", "detect", use_operator("K05i"))
    case(5, "EP-invalid", "Footer diketik sebagai paragraf biasa", "bukan tabel", "detect", use_operator("K05j"))

    # K06 header halaman ganjil ----------------------------------------------------------------------------------
    case(6, "EP-invalid", "Font header ganjil Arial", "Arial", "detect", use_operator("K06a"))
    for points, expected in ((9, "pass"), (9.5, "detect"), (8.5, "detect"), (11, "detect")):
        case(6, "BVA", "Ukuran huruf header ganjil (nominal 9 pt)", f"{points:g} pt", expected, header_odd_size(points))
    case(6, "EP-invalid", "Header ganjil rata kiri", "rata kiri", "detect", use_operator("K06c"))
    for size, expected, label in ((18, "pass", "2,25 pt (nominal)"), (16, "pass", "2,00 pt (batas bawah toleransi)"),
                                  (20, "pass", "2,50 pt (batas atas toleransi)"), (14, "detect", "1,75 pt"),
                                  (22, "detect", "2,75 pt"), (8, "detect", "1,00 pt")):
        case(6, "BVA", "Tebal border bawah header ganjil (nominal 2,25 pt)", label, expected, header_odd_border(size))
    case(6, "EP-invalid", "Border bawah dihapus", "tanpa border", "detect", use_operator("K06d"))
    case(6, "EP-invalid", "Header memiliki border atas", "border atas", "detect", use_operator("K06f"))
    case(6, "EP-invalid", "Kata JISINTA diganti", "tanpa JISINTA", "detect", use_operator("K06g"))

    # K07 footer halaman ganjil ----------------------------------------------------------------------------------
    for first, expected, label in ((6.0, "pass", "nominal"), (6.01, "pass", "dalam toleransi"),
                                   (6.03, "detect", "di luar toleransi"), (5.0, "detect", "jauh dari nominal")):
        case(7, "BVA", f"Lebar kolom 1 footer ganjil (nominal 6,00 inci), diuji {label}", f"{first:g} inci", expected,
             set_widths("footer_odd", [first, round(6.5 - first, 2)]))
    case(7, "EP-invalid", "Nomor halaman diketik manual", "tanpa field PAGE", "detect", use_operator("K07a"))
    case(7, "EP-invalid", "Teks tambahan di luar tabel", "paragraf tambahan", "detect", use_operator("K07b"))
    case(7, "EP-invalid", "Kolom 1 berisi teks", "kolom 1 terisi", "detect", use_operator("K07c"))
    case(7, "EP-invalid", "Nomor halaman rata kiri", "rata kiri", "detect", use_operator("K07d"))
    case(7, "EP-invalid", "Border tabel dihapus", "tanpa border", "detect", use_operator("K07e"))
    case(7, "EP-invalid", "Footer diketik sebagai paragraf biasa", "bukan tabel", "detect", use_operator("K07f"))

    # K08 judul -------------------------------------------------------------------------------------------------
    for count, expected in ((1, "pass"), (14, "pass"), (15, "pass"), (16, "detect"), (20, "detect")):
        case(8, "BVA", "Jumlah kata judul (maksimal 15)", f"{count} kata", expected, set_title_words(count))
    case(8, "EP-invalid", "Judul memuat kata terlarang (Analisis ... Studi Kasus)", "kata terlarang", "detect",
         use_operator("K08b"))
    for points, expected in ((16, "pass"), (15.5, "detect"), (12, "detect")):
        case(8, "BVA", "Ukuran huruf judul (nominal 16 pt)", f"{points:g} pt", expected, set_title_format(size_pt=points))
    case(8, "EP-invalid", "Judul rata kiri", "rata kiri", "detect", set_title_format(alignment=WD_ALIGN_PARAGRAPH.LEFT))
    for points, expected in ((6, "pass"), (5.5, "pass"), (6.5, "pass"), (5.4, "detect"), (6.6, "detect")):
        case(8, "BVA", "Spasi sesudah judul (nominal 6 pt, toleransi 0,5 pt)", f"{points:g} pt", expected,
             set_title_format(space_after_pt=points))
    case(8, "EP-invalid", "Font dan ukuran judul salah", "font/ukuran", "detect", use_operator("K08c"))

    # K09 penulis dan afiliasi -----------------------------------------------------------------------------------
    case(9, "EP-invalid", "Baris afiliasi dihapus", "tanpa afiliasi", "detect", use_operator("K09a"))
    case(9, "EP-invalid", "Penanda angka penulis-afiliasi tidak cocok", "penanda salah", "detect", use_operator("K09b"))
    case(9, "EP-invalid", "Format baris penulis/afiliasi salah", "format salah", "detect", use_operator("K09c"))
    case(9, "BVA", "Ukuran huruf penulis 10 pt (nominal)", "10 pt", "pass", set_author_sizes(author_pt=10))
    case(9, "BVA", "Ukuran huruf penulis 11 pt", "11 pt", "detect", set_author_sizes(author_pt=11))
    case(9, "BVA", "Ukuran huruf afiliasi 9 pt (nominal)", "9 pt", "pass", set_author_sizes(affiliation_pt=9))
    case(9, "BVA", "Ukuran huruf afiliasi 10 pt", "10 pt", "detect", set_author_sizes(affiliation_pt=10))

    # K10 tabel informasi artikel --------------------------------------------------------------------------------
    for count, expected in ((60, "detect"), (99, "detect"), (100, "pass"), (101, "pass"), (249, "pass"),
                            (250, "pass"), (251, "detect"), (320, "detect")):
        case(10, "BVA", "Jumlah kata abstrak (100-250)", f"{count} kata", expected, set_abstract_words(count))
    for count, expected in ((2, "detect"), (3, "pass"), (4, "pass"), (5, "pass"), (6, "detect"), (7, "detect")):
        case(10, "BVA", "Jumlah kata kunci (3-5)", f"{count} kata kunci", expected, set_keyword_count(count))
    case(10, "EP-valid", "Kata kunci urut abjad", "terurut", "pass",
         lambda ctx: write_keywords(ctx, sorted(ctx.pd.keywords, key=str.lower)))
    case(10, "EP-invalid", "Kata kunci tidak urut abjad", "urutan terbalik", "detect", reverse_keywords)
    case(10, "EP-valid", "Kata kunci 'naive bayes' (berakhiran s, bukan jamak)", "klasifikasi, naive bayes, teks", "pass",
         set_keywords(["klasifikasi", "naive bayes", "teks"]))
    case(10, "EP-valid", "Kata kunci 'k-means' (berakhiran s, bukan jamak)", "clustering, k-means, segmentasi", "pass",
         set_keywords(["clustering", "k-means", "segmentasi"]))
    case(10, "EP-invalid", "Kata kunci berbentuk jamak (kata ulang)", "data-data", "detect", use_operator("K10q"))
    case(10, "EP-invalid", "Kata kunci memuat kata penghubung 'dan'", "x dan y", "detect", use_operator("K10r"))
    case(10, "EP-invalid", "Abstrak memuat sitasi", "[n] / (Nama, tahun)", "detect", use_operator("K10c"))
    case(10, "EP-invalid", "Email penulis korespondensi dihapus", "tanpa email", "detect", use_operator("K10f"))
    for code, scenario in (("K10g", "Abstrak di luar tabel"), ("K10h", "Kata kunci di luar tabel"),
                           ("K10i", "Penulis korespondensi di luar tabel"),
                           ("K10j", "Informasi Artikel di luar tabel"), ("K10k", "Font abstrak Arial"),
                           ("K10l", "Ukuran huruf abstrak 12 pt"), ("K10m", "Abstrak rata kiri"),
                           ("K10n", "Kata kunci rata kiri-kanan"), ("K10o", "Penulis korespondensi satu baris"),
                           ("K10p", "Email di baris pertama korespondensi"), ("K10s", "Lebar kolom tabel diubah"),
                           ("K10t", "Border tabel dihapus"), ("K10u", "Sel abstrak tidak digabung"),
                           ("K10v", "Baris 4 tidak digabung dua kolom"), ("K10w", "Label 'Riwayat Artikel' diganti"),
                           ("K10x", "Label baris 1 tidak tebal"), ("K10y", "Spasi baris isi tabel 1,5"),
                           ("K10z", "Font label kolom kiri Arial")):
        case(10, "EP-invalid", scenario, code, "detect", use_operator(code))

    # K11 struktur IMRaD -----------------------------------------------------------------------------------------
    case(11, "EP-invalid", "Bagian Metodologi dihapus", "bagian hilang", "detect", use_operator("K11a"))
    case(11, "EP-invalid", "Urutan Hasil dan Kesimpulan tertukar", "urutan salah", "detect", use_operator("K11b"))
    case(11, "EP-invalid", "Bagian Tinjauan Pustaka ditambahkan", "bagian terlarang", "detect", use_operator("K11c"))

    # K12 subjudul -----------------------------------------------------------------------------------------------
    for code, scenario in (("K12a", "Judul bagian level 1 tidak kapital"), ("K12b", "Subjudul level 2 tidak tebal"),
                           ("K12c", "Subjudul level 3 tebal"), ("K12d", "Indentasi subjudul salah"),
                           ("K12e", "Spasi subjudul salah")):
        case(12, "EP-invalid", scenario, code, "detect", use_operator(code))

    for points, expected in ((10, "pass"), (10.5, "detect"), (9.5, "detect"), (12, "detect")):
        case(12, "BVA", "Ukuran huruf subjudul (nominal 10 pt)", f"{points:g} pt", expected, set_heading_size(points))
    for value, expected in ((1.15, "pass"), (1.2, "pass"), (1.21, "detect"), (1.5, "detect")):
        case(12, "BVA", "Spasi baris subjudul (nominal 1,15, toleransi 0,05)", f"{value:g}", expected,
             set_heading_spacing(value))
    case(12, "EP-valid", "Font subjudul Cambria", "Cambria", "pass", set_heading_font("Cambria"))
    case(12, "EP-invalid", "Font subjudul Arial", "Arial", "detect", set_heading_font("Arial"))

    # K13 paragraf isi -------------------------------------------------------------------------------------------
    for points, expected in ((10, "pass"), (10.5, "detect"), (9.5, "detect")):
        case(13, "BVA", "Ukuran huruf isi (nominal 10 pt)", f"{points:g} pt", expected, set_body_size(points))
    for value, expected in ((1.15, "pass"), (1.1, "pass"), (1.2, "pass"), (1.09, "detect"), (1.21, "detect"), (1.5, "detect")):
        case(13, "BVA", "Spasi baris isi (nominal 1,15, toleransi 0,05)", f"{value:g}", expected, set_body_spacing(value))
    for value, expected in ((1.27, "pass"), (1.15, "pass"), (1.4, "pass"), (1.05, "detect"), (1.45, "detect"), (0, "detect")):
        case(13, "BVA", "Indentasi baris pertama (nominal 1,27 cm, toleransi 0,15 cm)", f"{value:g} cm", expected,
             set_body_indent(value))
    for code, scenario in (("K13a", "Font isi salah"), ("K13b", "Ukuran huruf isi salah"), ("K13c", "Spasi baris isi salah"),
                           ("K13d", "Tanpa indentasi"), ("K13e", "Isi rata kiri (bukan justify)"),
                           ("K13f", "Istilah asing tidak dimiringkan"), ("K13g", "Istilah majemuk sebagian dimiringkan"),
                           ("K13h", "Spasi ganda di dalam kalimat"), ("K13i", "Baris kosong (Enter) antar paragraf")):
        case(13, "EP-invalid", scenario, code, "detect", use_operator(code))

    # K14 paragraf Pendahuluan -----------------------------------------------------------------------------------
    for count, expected in ((2, "detect"), (3, "pass"), (6, "pass"), (7, "detect"), (8, "detect")):
        case(14, "BVA", "Jumlah paragraf Pendahuluan (3-6)", f"{count} paragraf", expected, set_intro_count(count))

    # K15 caption dan isi tabel ----------------------------------------------------------------------------------
    for code, scenario in (("K15a", "Caption gambar hilang"), ("K15b", "Caption tabel di bawah tabel"),
                           ("K15c", "Format caption salah"), ("K15d", "Ukuran isi tabel salah"),
                           ("K15e", "Font isi tabel salah"), ("K15g", "Baris pertama tabel tidak tebal")):
        case(15, "EP-invalid", scenario, code, "detect", use_operator(code))

    # K16 gambar dan tabel disitasi ------------------------------------------------------------------------------
    case(16, "EP-invalid", "Rujukan Gambar 1 dihapus dari teks", "tanpa rujukan gambar", "detect", use_operator("K16a"))
    case(16, "EP-invalid", "Rujukan Tabel 1 dihapus dari teks", "tanpa rujukan tabel", "detect", use_operator("K16b"))

    # K17 referensi ----------------------------------------------------------------------------------------------
    for count, expected in ((20, "pass"), (19, "detect"), (15, "detect")):
        case(17, "BVA", "Jumlah referensi (minimal 20)", f"{count} referensi", expected, set_reference_count(count))
    for code, scenario in (("K17b", "Sitasi bernomor yang tidak ada di daftar"), ("K17c", "Entri bukan gaya IEEE"),
                           ("K17d", "Referensi tidak disitasi"), ("K17e", "Ukuran huruf referensi salah")):
        case(17, "EP-invalid", scenario, code, "detect", use_operator(code))


# ---------------------------------------------------------------------------------------------------------------
# Eksekusi
# ---------------------------------------------------------------------------------------------------------------
def make_checker(rules_path):
    database = m3_rules.load_rules(rules_path)
    engine = m3_rules.RuleEngine(database)
    citation_rule = next(rule for rule in database["kriteria"] if rule["modul"] == "M4")

    def run(path, jenis="orisinal"):
        parsed = m2_parser.parse(str(path))
        results = engine.run(parsed, {"jenis": jenis}) + [m4_citations.run(parsed, citation_rule)]
        return {result.id: result for result in results}
    return database, run


def summarize_findings(result, limit=2):
    messages = [finding.message for finding in result.findings if finding.severity != "info"][:limit]
    return " | ".join(message[:160] for message in messages)


def verdict_of(expected, actual):
    if expected == "pass":
        return "SESUAI" if actual == "pass" else "TIDAK SESUAI"
    return "SESUAI" if actual in ("warn", "fail") else "TIDAK SESUAI"


def run_case(item, base, workdir, params, soffice, seed, checker, base_status, save_dir):
    case_id = f"{item.criterion:02d}-{item.index:03d}"
    work = Path(workdir) / f"{base.stem}-BB{case_id}.docx"
    shutil.copy(base, work)
    ctx = mv.Ctx(work, random.Random(f"{seed}:{case_id}"), soffice, params)
    row = {"basis": base.stem, "id": f"BB-K{item.criterion:02d}-{item.index:03d}", "kriteria": f"K{item.criterion:02d}",
           "teknik": item.technique, "skenario": item.scenario, "nilai_uji": item.value,
           "diharapkan": item.expected, "aktual": "", "hasil": "", "temuan": "", "dampak_kriteria_lain": ""}
    try:
        item.build(ctx)
    except NotApplicable as exc:
        row.update(hasil="DILEWATI", temuan=str(exc))
        return row
    except Exception as exc:                                    # satu kasus gagal tidak menghentikan batch
        row.update(hasil="GALAT", temuan=f"penyuntingan: {type(exc).__name__}: {exc}")
        return row
    ctx.save()
    if "pages" in ctx.state:
        E.patch_pages(work, ctx.state["pages"])
    try:
        results = checker(work, item.jenis)
    except Exception as exc:
        row.update(hasil="GALAT", temuan=f"pemeriksaan: {type(exc).__name__}: {exc}")
        return row
    target = results[item.criterion]
    row["aktual"] = target.status
    row["hasil"] = verdict_of(item.expected, target.status)
    row["temuan"] = summarize_findings(target)
    changed = [f"K{rid:02d}" for rid, result in results.items()
               if rid != item.criterion and result.status != base_status.get(rid)]
    row["dampak_kriteria_lain"] = ",".join(changed)
    if save_dir:
        shutil.copy(work, Path(save_dir) / work.name)
    return row


def run_control(base, checker, criteria):
    results = checker(base)
    rows = []
    for criterion in criteria:
        result = results[criterion["id"]]
        rows.append({"basis": base.stem, "id": f"BB-K{criterion['id']:02d}-000", "kriteria": criterion["kode"],
                     "teknik": "Kontrol", "skenario": f"Naskah dasar tanpa perubahan: {criterion['nama'][:60]}",
                     "nilai_uji": "tanpa perubahan", "diharapkan": "pass", "aktual": result.status,
                     "hasil": verdict_of("pass", result.status), "temuan": summarize_findings(result),
                     "dampak_kriteria_lain": ""})
    return rows, {rid: result.status for rid, result in results.items()}


def write_outputs(rows, criteria, out_dir, bases, started):
    out_dir.mkdir(parents=True, exist_ok=True)
    columns = ["basis", "id", "kriteria", "teknik", "skenario", "nilai_uji", "diharapkan", "aktual", "hasil",
               "temuan", "dampak_kriteria_lain"]
    with open(out_dir / "blackbox_hasil.csv", "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=columns)
        writer.writeheader()
        writer.writerows(rows)

    summary = OrderedDict()
    for criterion in criteria:
        summary[criterion["kode"]] = {"nama": criterion["nama"], "kasus": 0, "sesuai": 0, "tidak_sesuai": 0,
                                      "dilewati": 0, "galat": 0}
    for row in rows:
        entry = summary[row["kriteria"]]
        entry["kasus"] += 1
        key = {"SESUAI": "sesuai", "TIDAK SESUAI": "tidak_sesuai", "DILEWATI": "dilewati", "GALAT": "galat"}[row["hasil"]]
        entry[key] += 1
    with open(out_dir / "blackbox_ringkasan.csv", "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(["kriteria", "nama", "kasus", "sesuai", "tidak_sesuai", "dilewati", "galat", "persen_sesuai"])
        for kode, entry in summary.items():
            executed = entry["sesuai"] + entry["tidak_sesuai"]
            percent = f"{100 * entry['sesuai'] / executed:.1f}" if executed else ""
            writer.writerow([kode, entry["nama"], entry["kasus"], entry["sesuai"], entry["tidak_sesuai"],
                             entry["dilewati"], entry["galat"], percent])

    lines = ["# Hasil pengujian black box", "",
             f"Dibuat {started:%Y-%m-%d %H:%M}, blackbox_test.py v{VERSION}; naskah dasar: {', '.join(bases)}.", "",
             "Teknik: partisi ekuivalensi (EP) dan analisis nilai batas (BVA). Hasil diharapkan *pass* = kriteria harus "
             "sesuai; *detect* = kriteria harus mendeteksi pelanggaran (peringatan atau tidak sesuai).", "",
             "## Ringkasan per kriteria", "", "| Kriteria | Kasus | Sesuai | Tidak sesuai | Dilewati | Galat | % sesuai |",
             "|---|---|---|---|---|---|---|"]
    for kode, entry in summary.items():
        executed = entry["sesuai"] + entry["tidak_sesuai"]
        percent = f"{100 * entry['sesuai'] / executed:.1f}" if executed else "-"
        lines.append(f"| {kode} {entry['nama'][:50]} | {entry['kasus']} | {entry['sesuai']} | {entry['tidak_sesuai']} "
                     f"| {entry['dilewati']} | {entry['galat']} | {percent} |")
    total_ok = sum(entry["sesuai"] for entry in summary.values())
    total_run = total_ok + sum(entry["tidak_sesuai"] for entry in summary.values())
    lines += ["", f"Total: {total_ok} dari {total_run} kasus yang dijalankan sesuai"
              + (f" ({100 * total_ok / total_run:.1f}%)." if total_run else "."), ""]
    for kode in summary:
        group = [row for row in rows if row["kriteria"] == kode]
        if not group:
            continue
        lines += [f"## {kode} {summary[kode]['nama']}", "",
                  "| ID | Basis | Teknik | Skenario | Nilai uji | Diharapkan | Aktual | Hasil |",
                  "|---|---|---|---|---|---|---|---|"]
        for row in group:
            lines.append(f"| {row['id']} | {row['basis']} | {row['teknik']} | {row['skenario']} | {row['nilai_uji']} "
                         f"| {row['diharapkan']} | {row['aktual'] or '-'} | {row['hasil']} |")
        lines.append("")
    (out_dir / "blackbox_laporan.md").write_text("\n".join(lines), encoding="utf-8")
    (out_dir / "blackbox_hasil.json").write_text(json.dumps({"versi": VERSION, "ringkasan": summary, "kasus": rows},
                                                           ensure_ascii=False, indent=2), encoding="utf-8")
    return summary


def main():
    parser = argparse.ArgumentParser(description="Pengujian black box (EP + BVA) untuk pemeriksa naskah JISINTA")
    parser.add_argument("bases", nargs="*", help="naskah dasar bebas cacat (boleh pola glob)")
    parser.add_argument("--out", default="hasil_blackbox")
    parser.add_argument("--rules", default=str(HERE.parent / "data" / "rules.json"))
    parser.add_argument("--only", default="", help="batasi kriteria, mis. K10,K13")
    parser.add_argument("--seed", default="42")
    parser.add_argument("--soffice", default=None, help="jalur LibreOffice untuk mengukur jumlah halaman")
    parser.add_argument("--simpan-dokumen", action="store_true", help="simpan docx tiap kasus uji di <out>/dokumen")
    parser.add_argument("--daftar", action="store_true", help="hanya tampilkan daftar kasus uji")
    args = parser.parse_args()

    define_cases()
    counters = {}
    for item in CASES:
        counters[item.criterion] = counters.get(item.criterion, 0) + 1
        item.index = counters[item.criterion]
    wanted = {int(code.strip().upper().lstrip("K")) for code in args.only.split(",") if code.strip()}
    selected = [item for item in CASES if not wanted or item.criterion in wanted]

    if args.daftar:
        for item in selected:
            print(f"BB-K{item.criterion:02d}-{item.index:03d}  {item.technique:10s} {item.expected:6s} "
                  f"{item.scenario} [{item.value}]")
        print(f"\n{len(selected)} kasus uji")
        return

    bases = []
    for pattern in args.bases:
        bases += [Path(found) for found in sorted(glob.glob(pattern))] or [Path(pattern)]
    bases = [base for base in bases if base.exists()]
    if not bases:
        parser.error("tidak ada naskah dasar yang ditemukan")

    database, checker = make_checker(args.rules)
    params = {rule["id"]: rule["params"] for rule in database["kriteria"]}
    criteria = [rule for rule in database["kriteria"] if not wanted or rule["id"] in wanted]
    out_dir = Path(args.out)
    save_dir = None
    if args.simpan_dokumen:
        save_dir = out_dir / "dokumen"
        save_dir.mkdir(parents=True, exist_ok=True)

    started = datetime.now()
    rows = []
    with tempfile.TemporaryDirectory() as workdir:
        for base in bases:
            print(f"[{base.name}] kontrol dan {len(selected)} kasus uji")
            control_rows, base_status = run_control(base, checker, criteria)
            rows += control_rows
            for position, item in enumerate(selected, 1):
                row = run_case(item, base, workdir, params, args.soffice, args.seed, checker, base_status, save_dir)
                rows.append(row)
                print(f"  {position:3d}/{len(selected)} {row['id']} {row['hasil']:13s} {item.scenario[:60]}")
    summary = write_outputs(rows, criteria, out_dir, [base.stem for base in bases], started)
    total_ok = sum(entry["sesuai"] for entry in summary.values())
    total_run = total_ok + sum(entry["tidak_sesuai"] for entry in summary.values())
    print(f"\nSelesai: {total_ok}/{total_run} kasus sesuai. Hasil di {out_dir}/")


if __name__ == "__main__":
    main()