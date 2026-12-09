#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""make_variants.py - pembangkit varian naskah (controlled error injection) secara batch.

Masukan : satu atau lebih naskah dasar BEBAS CACAT (golden), mis. T01-Base.docx, T02-Base.docx
Keluaran: folder berisi varian ber-nama pendek + manifest.json/manifest.csv (kunci jawaban) + skipped.csv

Penomoran kriteria mengikuti rules.json versi 3.0 (17 kriteria): K01 pengaturan dokumen, K02-K07 header/footer
(halaman pertama, genap, ganjil), K08 judul, K09 penulis dan afiliasi, K10 tabel informasi artikel, K11 IMRaD,
K12 subjudul, K13 format paragraf isi, K14 paragraf Pendahuluan, K15 caption/tabel, K16 rujukan gambar/tabel,
K17 referensi.

Penamaan (awalan diambil dari nama basis sebelum "-Base"):
    T01-V00   kontrol: salinan basis tanpa cacat (untuk mengukur alarm palsu)
    T01-K02a  varian TUNGGAL: satu cacat; K02 = nomor kriteria, huruf = jenis cacat (lihat KATALOG di bawah)
    T01-M03   varian MAJEMUK: 3 cacat dari kriteria berbeda (M06 = 6 cacat, M08 = 8 cacat; 3+6+8 = 17 kriteria)
    T01-R01   varian REFERENSI untuk verifikasi Crossref (9 referensi diberi cacat: DOI/judul/fiktif)
    T01-EA / T01-EB  sepasang varian setara untuk uji efisiensi (jenis & jumlah cacat sama, lokasi berbeda)
    T01-N13a  varian NETRAL (kontrol negatif): perubahan yang BUKAN cacat (mis. singkatan dfl/pkg/src tidak dimiringkan);
              sistem HARUS tetap menilai sesuai. Mengukur alarm palsu pada kriteria terkait.

Operator STANDAR (kind=std) masuk kolam varian majemuk dan EA/EB; tiap kriteria punya minimal satu. Operator
TAMBAHAN (kind=ext) hanya dibangkitkan sebagai varian tunggal supaya varian majemuk tidak berubah (--pool-ext untuk
memasukkannya). Ringkasan katalog:
    K01  a kertas Letter, b kertas A5, c margin atas, d margin kiri, e identitas 2 kolom, f isi bukan kolom wajib,
         g 13 halaman, h 16 halaman
    K02  header halaman pertama:  a tinggi baris 0,50" (std)  b lebar kolom  c border dihapus  d font/ukuran salah
         e rata kiri + vertikal atas  f teks diubah  g opsi Different First Page mati  h diketik paragraf biasa
         i logo dihapus
    K03  footer halaman pertama:  a nomor halaman diketik manual (std)  b kolom 1 berisi teks  c nomor rata kiri
         d lebar kolom  e border dihapus  f diketik paragraf biasa
    K04  header halaman genap:    a opsi Odd & Even mati (std)  b E-ISSN diubah  c font Arial  d kolom 2 rata kiri
         e lebar kolom  f border dihapus  g diketik paragraf biasa
    K05  footer halaman genap:    a hanya nomor halaman (std)  b judul footer beda dengan judul artikel
         c judul footer tidak tebal  d penulis footer beda  e ukuran 10 pt  f nomor rata kiri  g nomor rata atas
         h nomor diketik manual  i border dihapus  j diketik paragraf biasa  k lebar kolom
    K06  header halaman ganjil:   a font Arial (std)  b ukuran 11 pt  c rata kiri  d border bawah dihapus
         e border bawah 1 pt  f ada border atas  g kata JISINTA diganti
    K07  footer halaman ganjil:   a nomor halaman diketik manual (std)  b teks tambahan di luar tabel
         c kolom 1 berisi teks  d nomor rata kiri  e border dihapus  f diketik paragraf biasa  g lebar kolom
    K08  judul: a 20 kata, b kata terlarang, c font/ukuran, d perataan/spasi
    K09  penulis: a afiliasi dihapus, b penanda tidak cocok, c format penulis/afiliasi
    K10  tabel informasi artikel:
         a abstrak 60 kata  b abstrak 320 kata  c abstrak bersitasi  d 7 kata kunci  e kata kunci tak urut
         f email korespondensi dihapus  g abstrak di luar tabel  h kata kunci di luar tabel
         i korespondensi di luar tabel  j Informasi Artikel di luar tabel  k font abstrak Arial  l ukuran abstrak 12
         m abstrak rata kiri  n kata kunci justify  o korespondensi satu baris  p email di baris pertama
         q kata kunci bentuk jamak  r kata kunci memuat dan/dari  s lebar kolom tabel  t border tabel dihapus
         u sel abstrak tidak digabung  v baris 4 tidak digabung  w label Riwayat Artikel diganti
         x label baris 1 tidak tebal  y spasi baris isi tabel 1,5  z font label tabel Arial
    K11  struktur: a Metodologi dihapus, b Hasil-Kesimpulan tertukar, c Tinjauan Pustaka ditambah
    K12  subjudul: a H1 tidak kapital, b H2 tidak tebal, c H3 tebal, d indentasi, e spasi, f font Arial, g ukuran 12 pt, h spasi baris 1,5
    K13  paragraf isi: a font, b ukuran, c spasi baris, d tanpa indentasi, e rata kiri, f istilah asing tidak miring,
         g istilah majemuk sebagian miring, h spasi ganda, i baris kosong (Enter)
    K14  Pendahuluan: a 2 paragraf, b 8 paragraf
    K15  caption/tabel: a caption gambar hilang, b caption tabel di bawah, c format caption, d ukuran isi tabel,
         e font isi tabel, g baris pertama tabel tidak tebal
    K16  a rujukan Gambar 1 dihapus, b rujukan Tabel 1 dihapus
    K17  referensi: a 15 referensi, b sitasi nomor tak ada, c entri bukan IEEE, d referensi tak disitasi, e huruf 10 pt
    N13a/b/c, N15a  varian netral

Pemakaian:
    python tools/make_variants.py naskah/T01-Base.docx naskah/T02-Base.docx --out varian --seed 42
    python tools/make_variants.py "naskah/*-Base.docx" --out varian
    python tools/make_variants.py T01-Base.docx --only K02a,K08b --no-multi --no-ref --no-eff   # uji sebagian
    python tools/make_variants.py T01-Base.docx --selfcheck    # jalankan sistem pemeriksa pada hasilnya (sanity check)
    python tools/make_variants.py "naskah/*-Base.docx" --out varian --no-ext --no-benign   # tanpa operator tambahan
  Lalu evaluasi seluruh folder sekaligus:  python tools/run_batch.py varian

Catatan:
  * Hasil bersifat deterministik: seed sama + basis sama -> berkas identik.
  * Varian jumlah halaman (K01g/h) menulis <Pages> pada docProps/app.xml (yang dibaca sistem). Jumlah halaman diukur
    dengan LibreOffice bila tersedia (--soffice atau variabel SOFFICE), jika tidak diasumsikan sama dengan target.
  * Basis harus memenuhi 17 kriteria, termasuk header/footer dan tabel informasi artikel (Informasi Artikel, Abstrak,
    Kata Kunci, Penulis Korespondensi) dengan bentuk seperti template; basis dicek otomatis di awal
    (--no-check-base untuk melewati). Operator yang tidak berlaku pada basis (mis. tak ada Heading 3) dicatat di
    skipped.csv, bukan dipaksakan.
  * Varian header/footer mengubah header/footer SECTION PERTAMA saja (yang dibaca sistem).
"""
import argparse
import copy
import csv
import difflib
import glob
import hashlib
import json
import math
import random
import re
import shutil
import sys
import tempfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
sys.path.insert(0, str(HERE))

from docx import Document                                   # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH               # noqa: E402
from docx.oxml import OxmlElement                            # noqa: E402
from docx.oxml.ns import qn                                 # noqa: E402
from docx.shared import Cm, Pt                              # noqa: E402
from docx.text.paragraph import Paragraph                   # noqa: E402

import docx_edit as E                                       # noqa: E402
from checker import m2_parser, m3_rules                     # noqa: E402

VERSION = "2.0"


class NotApplicable(Exception):
    """Operator tidak berlaku pada basis ini (alasan dicatat)."""


@dataclass
class Op:
    code: str
    criterion: int
    desc: str
    func: object
    side: tuple = ()
    kind: str = "std"          # std | ref


OPS = {}


def op(code, crit, desc, side=(), kind="std"):
    def deco(fn):
        OPS[code] = Op(code, crit, desc, fn, tuple(side), kind)
        return fn
    return deco


# Urutan penerapan pada varian majemuk: yang mengubah struktur dulu, properti belakangan, halaman paling akhir.
ORDER = [11, 14, 15, 16, 17, 10, 8, 9, 12, 13, 2, 3, 4, 5, 6, 7, 1]
# Pasangan kriteria yang tidak boleh berada dalam satu varian majemuk (saling meniadakan).
CONFLICTS = {frozenset(p) for p in [(11, 15), (11, 16), (15, 16)]}


class Ctx:
    def __init__(self, work, rng, soffice, params):
        self.work, self.rng, self.soffice, self.params = str(work), rng, soffice, params
        self.doc = Document(self.work)
        self.pd = m2_parser.parse(self.work)
        self.paras = {i: p for i, p, _ in m2_parser.iter_paragraphs(self.doc)}
        self.marks, self.state = [], {}

    def mark(self, par, role="target"):
        self.marks.append((par, E.par_text(par)[:80], role))

    def save(self):
        self.doc.save(self.work)

    def body(self, min_words=15, section=None, roles=("body",)):
        return [p for p in self.pd.paras if p.role in roles and p.words >= min_words
                and (section is None or p.section == section)]

    def pick(self, items, frac=0.3, n_min=1):
        if not items:
            return []
        n = min(len(items), max(n_min, round(len(items) * frac)))
        return sorted(self.rng.sample(items, n), key=lambda x: getattr(x, "idx", 0))


def _strip_non_field_text(container_el):
    """Buang teks yang BUKAN bagian field (mis. nomor halaman) di semua paragraf, termasuk di dalam tabel.
    Struktur (tabel, sel, paragraf, field) dipertahankan. Mandiri: tidak memerlukan versi docx_edit tertentu."""
    for p in container_el.iter(qn("w:p")):
        depth = 0
        for ch in list(p):
            if ch.tag in (qn("w:pPr"), qn("w:fldSimple")):
                continue
            if ch.tag == qn("w:r"):
                fc = ch.find(qn("w:fldChar"))
                if fc is not None:
                    kind = fc.get(qn("w:fldCharType"))
                    depth += 1 if kind == "begin" else 0
                    depth -= 1 if kind == "end" else 0
                    continue
                if depth > 0:
                    continue
            p.remove(ch)


def _foreign_kwargs(pd, prm):
    """Argumen langid.foreign_spans; memakai m3_rules.foreign_kwargs bila ada (checker v1.1), jika tidak bentuk lama."""
    fk = getattr(m3_rules, "foreign_kwargs", None)
    if fk:
        return fk(pd, prm)
    return dict(allowlist=prm["allowlist"], force_terms=prm["force_terms"], extra_patterns=prm["extra_patterns"],
                title_case_phrases=prm["title_case_phrases"], sentence_detection=prm["sentence_detection"])


def _prev_text(c, idx):
    return next((p for p in reversed(c.pd.paras[:idx]) if p.text or p.has_drawing), None)


# KATALOG OPERATOR
# ---- K01 pengaturan dokumen: kertas, margin, kolom (identitas vs isi) ----------------------------------------------------------
@op("K01a", 1, "kertas Letter")
def k01a(c):
    for s in c.doc.sections:
        s.page_width, s.page_height = Cm(21.59), Cm(27.94)


@op("K01b", 1, "kertas A5")
def k01b(c):
    for s in c.doc.sections:
        s.page_width, s.page_height = Cm(14.8), Cm(21.0)


@op("K01c", 1, "margin atas 3,5 cm")
def k01c(c):
    for s in c.doc.sections:
        s.top_margin = Cm(3.5)


@op("K01d", 1, "margin kiri 1,5 cm")
def k01d(c):
    for s in c.doc.sections:
        s.left_margin = Cm(1.5)


def _split_section_before(c, sec_idx, heading_idx):
    """Pecah section `sec_idx` tepat sebelum heading pertama (seperti Layout > Breaks > Continuous di Word).
    Bagian atas mempertahankan pengaturan asli, bagian bawah (isi) dimulai sebagai section Continuous."""
    heading = c.paras[heading_idx]._p
    final_sp = c.doc.sections[sec_idx]._sectPr
    prev = heading.getprevious()
    if prev is None or prev.tag != qn("w:p"):                 # sebelum heading ada tabel: sisipkan paragraf kosong pembawa section
        prev = OxmlElement("w:p")
        heading.addprevious(prev)
    ppr = prev.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        prev.insert(0, ppr)
    ppr.append(copy.deepcopy(final_sp))                       # section atas = salinan pengaturan awal
    typ = final_sp.find(qn("w:type"))
    if typ is None:
        typ = OxmlElement("w:type")
        final_sp.find(qn("w:pgSz")).addprevious(typ)          # urutan skema: type sebelum pgSz
    typ.set(qn("w:val"), "continuous")


def _identity_body_sections(c):
    heads = c.pd.headings
    if not heads:
        raise NotApplicable("tidak ada heading (batas identitas/isi tidak diketahui)")
    cut = heads[0].idx
    ident = sorted({p.section_index for p in c.pd.paras if p.text and p.idx < cut})
    body = sorted({p.section_index for p in c.pd.paras if p.text and p.idx >= cut})
    shared = set(ident) & set(body)
    if shared:
        if len(shared) != 1:
            raise NotApplicable("batas section identitas/isi pada basis tidak dapat ditentukan")
        sec = shared.pop()                                    # basis satu section (mis. template 1 kolom): pecah dulu
        _split_section_before(c, sec, cut)
        body = sorted({i + 1 if i >= sec else i for i in body})
    return ident, body


@op("K01e", 1, "bagian identitas 2 kolom")
def k01e(c):
    ident, _ = _identity_body_sections(c)
    for i in ident:
        E.set_columns(c.doc.sections[i]._sectPr, 2)


@op("K01f", 1, "bagian isi bukan jumlah kolom yang diwajibkan")
def k01f(c):
    _, body = _identity_body_sections(c)
    wrong = 1 if c.params[1]["columns"]["params"]["body_columns"] != 1 else 2
    for i in body:
        E.set_columns(c.doc.sections[i]._sectPr, wrong)


# ---- K13 jenis dan ukuran huruf, spasi baris ---------------------------------------------------------------------------
def _on_body(c, fn):
    chosen = c.pick(c.body())
    if not chosen:
        raise NotApplicable("tidak ada paragraf isi")
    for info in chosen:
        par = c.paras[info.idx]
        c.mark(par)
        fn(par)


@op("K13a", 13, "font Times New Roman pada 30% paragraf isi")
def k13a(c):
    def f(par):
        for r in E.inline_runs(par):
            r.font.name = "Times New Roman"
    _on_body(c, f)


@op("K13b", 13, "ukuran huruf 12 pt pada 30% paragraf isi")
def k13b(c):
    def f(par):
        for r in E.inline_runs(par):
            r.font.size = Pt(12)
    _on_body(c, f)


@op("K13c", 13, "spasi baris 1,5 pada 30% paragraf isi")
def k13c(c):
    _on_body(c, lambda par: setattr(par.paragraph_format, "line_spacing", 1.5))


# ---- K08 judul (panjang, kata terlarang, format) -----------------------------------------------------------------------------------
NEUTRAL = ["pada", "berbagai", "jenis", "data", "yang", "berbeda", "secara", "bersama", "dalam", "konteks",
           "nyata", "terbaru", "untuk", "tujuan", "umum"]


def _title_par(c):
    if c.pd.title is None:
        raise NotApplicable("judul tidak ditemukan")
    return c.paras[c.pd.title.idx]


@op("K08a", 8, "judul 20 kata", side=(5,))
def k08a(c):
    par = _title_par(c)
    text = E.par_text(par)
    n = len(text.split())
    target = 20 if n <= 15 else n + 5
    extra = [NEUTRAL[i % len(NEUTRAL)] for i in range(target - n)]
    c.mark(par)
    E.replace_range(par, len(text), len(text), " " + " ".join(extra))


@op("K08b", 8, "judul memuat 'Analisis ... Studi Kasus'", side=(5,))
def k08b(c):
    par = _title_par(c)
    text = E.par_text(par)
    words = text.split()[:12]
    c.mark(par)
    E.replace_range(par, 0, len(text), "Analisis " + " ".join(words) + " Studi Kasus")


@op("K08c", 8, "font dan ukuran judul salah (Arial 12 pt, tidak tebal)")
def k08c(c):
    par = _title_par(c)
    c.mark(par)
    for r in E.inline_runs(par):
        r.font.name, r.font.size, r.font.bold = "Arial", Pt(12), False


@op("K08d", 8, "judul rata kiri dan tanpa spasi sesudah")
def k08d(c):
    par = _title_par(c)
    c.mark(par)
    par.alignment = WD_ALIGN_PARAGRAPH.LEFT
    par.paragraph_format.space_after = Pt(0)


# ---- K10 abstrak (tabel informasi artikel) ---------------------------------------------------------------------------------
def _abstract_pars(c):
    pd = c.pd
    if pd.abstract_idx is None or not pd.abstract_text:
        raise NotApplicable("abstrak tidak ditemukan")
    first = c.paras[pd.abstract_idx]
    parent = first._p.getparent()
    if parent.tag == qn("w:tc"):
        return [Paragraph(p, first._parent) for p in parent.findall(qn("w:p"))
                if "".join(t.text or "" for t in p.iter(qn("w:t"))).strip()]
    return [first]


def _set_abstract(c, new_body):
    pars = _abstract_pars(c)
    first = pars[0]
    text = E.par_text(first)
    m = re.match(r"(?i)^(abstrak|abstract)\b[\s:.\u2014-]*", text)
    start = len(m.group(0)) if m else 0                    # pertahankan label "Abstrak:" bila ada
    c.mark(first)
    E.replace_range(first, start, len(text), new_body)
    for p in pars[1:]:
        E.delete_paragraph(p)


@op("K10a", 10, "abstrak sekitar 60 kata")
def k10a(c):
    _abstract_pars(c)
    _set_abstract(c, " ".join(c.pd.abstract_text.split()[:60]))


@op("K10b", 10, "abstrak sekitar 320 kata")
def k10b(c):
    _abstract_pars(c)
    words = c.pd.abstract_text.split()
    out = []
    while len(out) < 320:
        out += words
    _set_abstract(c, " ".join(out[:320]))


@op("K10c", 10, "abstrak memuat sitasi [1]")
def k10c(c):
    first = _abstract_pars(c)[0]
    text = E.par_text(first)
    m = re.search(r"[.!?]", text[30:])
    pos = 30 + m.start() if m else len(text)
    c.mark(first)
    E.replace_range(first, pos, pos, " [1]")


@op("K09c", 9, "ukuran huruf, perataan, dan spasi penulis/afiliasi salah")
def k09c(c):
    if c.pd.authors is None:
        raise NotApplicable("baris penulis tidak ditemukan")
    for info in [c.pd.authors] + list(c.pd.affiliations):
        par = c.paras[info.idx]
        c.mark(par)
        for r in E.inline_runs(par):
            r.font.size = Pt(12)
        par.alignment = WD_ALIGN_PARAGRAPH.LEFT
        par.paragraph_format.space_after = Pt(0)


# ---- K10 kata kunci (tabel informasi artikel) ------------------------------------------------------------------------------
EXTRA_KW = ["klasifikasi teks", "evaluasi model", "analisis data", "pembelajaran mesin", "pemrosesan bahasa",
            "kualitas data", "validasi silang"]


def _kw_info(c):
    pd = c.pd
    if pd.keywords_idx is None or not pd.keywords:
        raise NotApplicable("kata kunci tidak ditemukan")
    label = c.paras[pd.keywords_idx]
    text = E.par_text(label)
    m = re.match(r"^\s*(kata kunci|keywords?)\s*:?\s*(.*)$", text, re.I)
    if m and m.group(2).strip():
        return "inline", label, m, []
    parent = label._p.getparent()
    if parent.tag != qn("w:tc"):
        raise NotApplicable("struktur kata kunci tidak dikenali")
    allp = [Paragraph(p, label._parent) for p in parent.findall(qn("w:p"))]
    i = next(k for k, p in enumerate(allp) if p._p is label._p)
    return "list", label, m, [p for p in allp[i + 1:] if E.par_text(p).strip()]


def _kw_sep(text):
    return "; " if ";" in text else ", "


@op("K10d", 10, "7 kata kunci")
def k10d(c):
    mode, label, m, kwp = _kw_info(c)
    kws = list(c.pd.keywords)
    have = {k.lower() for k in kws}
    add = []
    for e in EXTRA_KW:
        if len(kws) + len(add) >= max(7, len(kws) + 2):
            break
        if e.lower() not in have:
            add.append(e)
    c.mark(label)
    if mode == "inline":
        text = E.par_text(label)
        E.replace_range(label, m.start(2), len(text), _kw_sep(text).join(kws + add))
    else:
        last = kwp[-1]
        for kw in add:
            new = E.clone_after(last)
            E.replace_range(new, 0, len(E.par_text(new)), kw)
            last = new


@op("K10e", 10, "kata kunci tidak urut abjad")
def k10e(c):
    mode, label, m, kwp = _kw_info(c)
    kws = list(c.pd.keywords)
    if len(kws) < 2:
        raise NotApplicable("kata kunci kurang dari 2")
    new_order = sorted(kws, key=str.lower, reverse=True)
    c.mark(label)
    if mode == "inline":
        text = E.par_text(label)
        E.replace_range(label, m.start(2), len(text), _kw_sep(text).join(new_order))
    else:
        for p, kw in zip(kwp, new_order):
            E.replace_range(p, 0, len(E.par_text(p)), kw)


# ---- K11 struktur IMRaD --------------------------------------------------------------------------------
def _l1(c):
    return [h for h in c.pd.headings if h.level == 1]


def _block(c, key):
    heads = _l1(c)
    body_el = c.doc.element.body
    for i, h in enumerate(heads):
        if h.section == key:
            start = c.paras[h.idx]._p
            if start.getparent() is not body_el:
                raise NotApplicable("heading berada di struktur bersarang")
            nxt = c.paras[heads[i + 1].idx]._p if i + 1 < len(heads) else None
            els, el = [], start
            while el is not None and el is not nxt and el.tag != qn("w:sectPr"):
                els.append(el)
                el = el.getnext()
            if any(e.find(".//" + qn("w:sectPr")) is not None for e in els):
                raise NotApplicable("blok memuat section break")
            return h, els
    raise NotApplicable(f"bagian '{key}' tidak ditemukan")


@op("K11a", 11, "bagian Metodologi dihapus", side=(17,))
def k11a(c):
    h, els = _block(c, "metodologi")
    c.mark(c.paras[h.idx])
    for e in els:
        e.getparent().remove(e)


@op("K11b", 11, "urutan Hasil dan Kesimpulan ditukar", side=(17,))
def k11b(c):
    hh, hels = _block(c, "hasil_pembahasan")
    kh, kels = _block(c, "kesimpulan")
    if kh.idx < hh.idx:
        raise NotApplicable("Kesimpulan sudah mendahului Hasil")
    c.mark(c.paras[hh.idx])
    c.mark(c.paras[kh.idx])
    anchor = hels[0]
    for e in kels:
        anchor.addprevious(e)


@op("K11c", 11, "bagian 'Tinjauan Pustaka' ditambahkan")
def k11c(c):
    h, _ = _block(c, "metodologi")
    src = [i for i in _intro(c)]
    if not src:
        raise NotApplicable("tidak ada paragraf Pendahuluan untuk digandakan")
    heading = c.paras[h.idx]
    text = E.par_text(heading)
    pre = re.match(r"^\d+(?:\.\d+)*\.?\s*", text)
    name = "TINJAUAN PUSTAKA" if text.isupper() else "Tinjauan Pustaka"
    new_h = copy.deepcopy(heading._p)
    heading._p.addprevious(new_h)
    nh = Paragraph(new_h, heading._parent)
    E.replace_range(nh, len(pre.group(0)) if pre else 0, len(E.par_text(nh)), name)
    new_p = copy.deepcopy(c.paras[c.rng.choice(src).idx]._p)
    new_h.addnext(new_p)
    c.mark(nh)


# ---- K12 format subjudul ---------------------------------------------------------------------------------
def _heads(c, level):
    hs = [h for h in c.pd.headings if h.level == level]
    if not hs:
        raise NotApplicable(f"tidak ada Heading {level}")
    return hs


@op("K12a", 12, "Heading 1 tidak kapital")
def k12a(c):
    for h in _heads(c, 1):
        par = c.paras[h.idx]
        c.mark(par)
        t = E.par_text(par)
        E.replace_range(par, 0, len(t), t.title())
        for r in E.inline_runs(par):
            r.font.all_caps = False


@op("K12b", 12, "Heading 2 tidak tebal")
def k12b(c):
    for h in _heads(c, 2):
        par = c.paras[h.idx]
        c.mark(par)
        for r in E.inline_runs(par):
            r.font.bold = False


@op("K12c", 12, "Heading 3 tebal")
def k12c(c):
    for h in _heads(c, 3):
        par = c.paras[h.idx]
        c.mark(par)
        for r in E.inline_runs(par):
            r.font.bold = True


def _all_heads(c):
    if not c.pd.headings:
        raise NotApplicable("tidak ada heading")
    return c.pd.headings


@op("K12d", 12, "indentasi subjudul salah (kiri 1,27 cm tanpa gantung)")
def k12d(c):
    for h in _all_heads(c):
        par = c.paras[h.idx]
        c.mark(par)
        par.paragraph_format.left_indent = Cm(1.27)
        par.paragraph_format.first_line_indent = Cm(0)


@op("K12e", 12, "spasi subjudul salah (sebelum 0 pt, sesudah 12 pt)")
def k12e(c):
    for h in _all_heads(c):
        par = c.paras[h.idx]
        c.mark(par)
        par.paragraph_format.space_before = Pt(0)
        par.paragraph_format.space_after = Pt(12)


@op("K12f", 12, "font semua subjudul Arial (seharusnya Cambria)", kind="ext")
def k12f(ctx):
    for heading in _all_heads(ctx):
        paragraph = ctx.paras[heading.idx]
        ctx.mark(paragraph)
        for run in E.inline_runs(paragraph):
            run.font.name = "Arial"


@op("K12g", 12, "ukuran huruf semua subjudul 12 pt (seharusnya 10 pt)", kind="ext")
def k12g(ctx):
    for heading in _all_heads(ctx):
        paragraph = ctx.paras[heading.idx]
        ctx.mark(paragraph)
        for run in E.inline_runs(paragraph):
            run.font.size = Pt(12)


@op("K12h", 12, "spasi baris semua subjudul 1,5 (seharusnya 1,15)", kind="ext")
def k12h(ctx):
    for heading in _all_heads(ctx):
        paragraph = ctx.paras[heading.idx]
        ctx.mark(paragraph)
        paragraph.paragraph_format.line_spacing = 1.5


# ---- K14 paragraf Pendahuluan --------------------------------------------------------------------
def _intro(c):
    return c.body(15, "pendahuluan", ("body", "list"))


def _merge_into(dst, src):
    """Pindahkan isi `src` ke akhir `dst` (format run terjaga), lalu hapus `src`."""
    runs = list(E.inline_runs(dst))
    if runs:
        dst._p.append(E._new_run_like(runs[-1], " "))
    for ch in list(src._p):
        if ch.tag != qn("w:pPr"):
            dst._p.append(ch)
    src._p.getparent().remove(src._p)


@op("K14a", 14, "Pendahuluan 2 paragraf")
def k14a(c):
    objs = [c.paras[i.idx] for i in _intro(c)]
    if len(objs) < 3:
        raise NotApplicable(f"Pendahuluan sudah {len(objs)} paragraf")
    c.mark(objs[1])
    for p in objs[2:]:
        _merge_into(objs[1], p)


@op("K14b", 14, "Pendahuluan 8 paragraf")
def k14b(c):
    objs = [c.paras[i.idx] for i in _intro(c)]
    if not objs:
        raise NotApplicable("Pendahuluan tidak ditemukan")
    count = len(objs)
    for _ in range(60):
        if count >= 8:
            break
        best = None
        for p in objs:
            t = E.par_text(p)
            sp = E.sentence_spans(t)
            for k in range(1, len(sp)):
                left, right = t[:sp[k][0]], t[sp[k][0]:]
                if len(left.split()) >= 15 and len(right.split()) >= 15:
                    score = abs(len(left.split()) - len(right.split()))
                    if best is None or score < best[0]:
                        best = (score, p, sp[k][0], len(right) - len(right.lstrip()))
        if not best:
            break
        _, p, cut, ws = best
        t = E.par_text(p)
        new = E.clone_after(p)
        E.replace_range(p, cut, len(t), "")                 # potong ekor (format sisa terjaga)
        E.replace_range(new, 0, cut + ws, "")               # potong kepala pada salinan
        objs.insert(objs.index(p) + 1, new)
        c.mark(p)
        c.mark(new)
        count += 1
    if count < 8:
        raise NotApplicable(f"hanya dapat dipecah menjadi {count} paragraf")


# ---- K15 caption ---------------------------------------------------------------------------------
@op("K15a", 15, "caption gambar dihapus")
def k15a(c):
    caps = [cp for cp in c.pd.captions if cp["kind"] == "gambar"]
    if not caps:
        raise NotApplicable("tidak ada caption gambar")
    cap = c.rng.choice(caps)
    fig = _prev_text(c, cap["idx"])
    if fig is not None and fig.has_drawing:
        c.mark(c.paras[fig.idx], "figure")
    par = c.paras[cap["idx"]]
    c.mark(par, "caption")
    E.delete_paragraph(par)


@op("K15b", 15, "caption tabel dipindah ke bawah tabel")
def k15b(c):
    caps = {cp["idx"]: cp for cp in c.pd.captions if cp["kind"] == "tabel"}
    for t in (t for t in c.pd.tables if not t["front"]):
        prev = _prev_text(c, t["first_idx"])
        if prev is not None and prev.idx in caps:
            cap = c.paras[prev.idx]
            tbl = c.paras[t["first_idx"]]._p.xpath("ancestor::w:tbl")[-1]
            c.mark(cap, "caption")
            tbl.addnext(cap._p)
            return
    raise NotApplicable("tidak ada tabel dengan caption di atasnya")


@op("K15c", 15, "format caption 'Gambar 1: ...'")
def k15c(c):
    caps = [cp for cp in c.pd.captions if cp["kind"] == "gambar"] or [cp for cp in c.pd.captions if cp["kind"] == "tabel"]
    if not caps:
        raise NotApplicable("tidak ada caption")
    par = c.paras[caps[0]["idx"]]
    text = E.par_text(par)
    m = re.match(r"^(Gambar|Tabel)\s+\d+\.", text)
    if not m:
        raise NotApplicable("format caption asal tidak standar")
    c.mark(par, "caption")
    E.replace_range(par, m.end() - 1, m.end(), ":")


# ---- K16 rujukan gambar/tabel di teks ------------------------------------------------------------
def _uncite(c, kind):
    caps = [cp for cp in c.pd.captions if cp["kind"] == kind and cp["number"] == 1]
    if not caps:
        raise NotApplicable(f"tidak ada caption {kind} 1")
    rx = re.compile(r"\b(Gambar|Gbr\.?)\s*1\b" if kind == "gambar" else r"\bTabel\s*1\b", re.I)
    repl = "gambar berikut" if kind == "gambar" else "tabel berikut"
    hit = False
    for info in c.pd.paras:
        if info.role in ("body", "list") and info.raw_text:
            ms = list(rx.finditer(info.raw_text))
            if ms:
                par = c.paras[info.idx]
                hit = True
                for m in reversed(ms):
                    E.replace_range(par, m.start(), m.end(), repl)
    if not hit:
        raise NotApplicable("tidak ada rujukan di teks")
    c.mark(c.paras[caps[0]["idx"]], "caption")


@op("K16a", 16, "rujukan 'Gambar 1' dihapus dari teks")
def k16a(c):
    _uncite(c, "gambar")


@op("K16b", 16, "rujukan 'Tabel 1' dihapus dari teks")
def k16b(c):
    _uncite(c, "tabel")


# ---- K13 format paragraf isi (indentasi, perataan) -------------------------------------------------------------------------
@op("K13d", 13, "tanpa indentasi baris pertama pada 30% paragraf")
def k13d(c):
    _on_body(c, lambda par: setattr(par.paragraph_format, "first_line_indent", Cm(0)))


@op("K13e", 13, "rata kiri pada 30% paragraf")
def k13e(c):
    _on_body(c, lambda par: setattr(par, "alignment", WD_ALIGN_PARAGRAPH.LEFT))


# ---- K17 sitasi & daftar pustaka (M4) ------------------------------------------------------------
def _refs(c):
    if not c.pd.references:
        raise NotApplicable("tidak ada referensi")
    return c.pd.references


def _cite_edits(text, keep):
    edits, pairs = [], []
    for m in re.finditer(r"\[(\d+)\]\s*[\u2013\u2014-]\s*\[(\d+)\]", text):
        a, b = int(m.group(1)), int(m.group(2))
        pairs.append((m.start(), m.end()))
        if a > keep:
            edits.append((m.start(), m.end(), ""))
        elif b > keep:
            edits.append((m.start(), m.end(), f"[{a}]" if a == keep else f"[{a}]\u2013[{keep}]"))
    for m in m2_parser.CITE_RE.finditer(text):
        if any(s <= m.start() and m.end() <= e for s, e in pairs) or not m2_parser._is_citation_bracket(text, m):
            continue
        nums = m2_parser.extract_citations(m.group(0))
        kept = [n for n in nums if n <= keep]
        if len(kept) != len(nums):
            edits.append((m.start(), m.end(), "[" + ", ".join(map(str, kept)) + "]" if kept else ""))
    return sorted(edits)


@op("K17a", 17, "hanya 15 referensi (sitasi ikut dihapus)")
def k17a(c):
    refs = _refs(c)
    keep = 15
    if len(refs) <= keep:
        raise NotApplicable(f"referensi sudah {len(refs)}")
    for cit in c.pd.citations:
        if max(cit["nums"]) > keep:
            par = c.paras[cit["idx"]]
            teks = E.par_text(par)
            for s, e, r in reversed(_cite_edits(teks, keep)):
                if not r:                                    # sitasi dibuang: rapikan spasi dan koma di sekitarnya
                    if teks[e:e + 1] in ("", ".", ",", ";", ":", ")"):
                        while s > 0 and teks[s - 1] in " ,":
                            s -= 1
                    else:
                        while e < len(teks) and teks[e] == " ":
                            e += 1
                E.replace_range(par, s, e, r)
    first = True
    for r in refs:
        if r["num"] is not None and r["num"] > keep:
            par = c.paras[r["idx"]]
            if first:
                c.mark(par)
                first = False
            E.delete_paragraph(par)


@op("K17b", 17, "sitasi ke nomor yang tidak ada")
def k17b(c):
    n = len(_refs(c))
    cands = list(c.pd.citations)
    c.rng.shuffle(cands)
    for cit in cands:
        par = c.paras[cit["idx"]]
        text = E.par_text(par)
        for m in re.finditer(r"\[(\d+)\]", text):
            if m2_parser._is_citation_bracket(text, m):
                c.mark(par)
                E.replace_range(par, m.start(1), m.end(1), str(n + 5))
                return
    raise NotApplicable("tidak ada sitasi tunggal")


@op("K17c", 17, "entri bukan format IEEE (judul tanpa tanda kutip)")
def k17c(c):
    cands = [r for r in _refs(c) if r["has_quoted_title"]]
    if not cands:
        raise NotApplicable("tidak ada entri bertanda kutip")
    for r in sorted(c.rng.sample(cands, min(3, len(cands))), key=lambda x: x["idx"]):
        par = c.paras[r["idx"]]
        c.mark(par)
        text = E.par_text(par)
        for m in reversed(list(re.finditer(r"[\u201c\u201d\"]", text))):
            E.replace_range(par, m.start(), m.end(), "")


@op("K17d", 17, "satu referensi tidak pernah disitasi")
def k17d(c):
    refs = _refs(c)

    def removable(num):
        plain = total = 0
        for cit in c.pd.citations:
            text = E.par_text(c.paras[cit["idx"]])
            if re.search(rf"[\u2013\u2014-]\s*\[{num}\]|\[{num}\]\s*[\u2013\u2014-]", text):
                return False
            plain += len(re.findall(rf"\[{num}\]", text))
            total += cit["nums"].count(num)
        return plain > 0 and plain == total

    cands = [r for r in refs if r["num"] is not None and removable(r["num"])]
    if not cands:
        raise NotApplicable("tidak ada referensi yang aman dihapus sitasinya")
    r = c.rng.choice(cands)
    for cit in c.pd.citations:
        par = c.paras[cit["idx"]]
        text = E.par_text(par)
        for m in reversed(list(re.finditer(rf"\[{r['num']}\]", text))):
            s, e = m.start(), m.end()
            if text[e:e + 2] == ", ":
                e += 2
            elif text[max(0, s - 2):s] == ", ":
                s -= 2
            E.replace_range(par, s, e, "")
    c.mark(c.paras[r["idx"]])


@op("K17e", 17, "huruf entri referensi 10 pt pada 30% entri")
def k17e(c):
    infos = [SimpleNamespace(idx=r["idx"]) for r in _refs(c)]
    for info in c.pick(infos):
        par = c.paras[info.idx]
        c.mark(par)
        for run in E.inline_runs(par):
            run.font.size = Pt(10)


# ---- K01 batas halaman --------------------------------------------------------------------------
def _k16(c, target):
    pages, source = E.measure_pages(c.work, c.soffice), "libreoffice"
    if not pages:
        pages, source = c.pd.pages_meta, "metadata"
    if not pages:
        pages, source = max(1, math.ceil(c.pd.total_words / 600)), "estimasi"
    if pages >= target:
        raise NotApplicable(f"naskah dasar sudah {pages} halaman")
    wpp = max(150.0, c.pd.total_words / pages)
    pool = c.body(15)
    anchors = c.body(15, "hasil_pembahasan") or pool
    if not pool:
        raise NotApplicable("tidak ada paragraf untuk digandakan")
    cur = c.paras[anchors[-1].idx]
    c.mark(cur)
    added_total = 0

    def grow(words):
        nonlocal cur, added_total
        added = 0
        while added < words:
            src = c.paras[c.rng.choice(pool).idx]
            new = copy.deepcopy(src._p)
            cur._p.addnext(new)
            cur = Paragraph(new, src._parent)
            added += len(E.par_text(cur).split())
        added_total += added

    grow((target - pages + 0.6) * wpp)
    final = target
    if source == "libreoffice":
        reached = False
        for _ in range(8):
            c.save()
            measured = E.measure_pages(c.work, c.soffice)
            if measured is None:
                break
            final = measured
            if measured >= target:
                reached = True
                break
            if measured > pages:                       # laju kata/halaman sebenarnya dari hasil ukur
                wpp = max(100.0, added_total / (measured - pages))
            grow((target - measured + 0.6) * wpp)
        if not reached and final < target:
            raise NotApplicable(f"target {target} halaman tidak tercapai (terukur {final})")
    else:
        source = "diasumsikan"
    c.state["pages"], c.state["pages_source"] = final, source


@op("K01g", 1, "13 halaman")
def k01g(c):
    _k16(c, 13)


@op("K01h", 1, "16 halaman")
def k01h(c):
    _k16(c, 16)


# ---- K09 penulis & afiliasi, K10 penulis korespondensi ----------------------------------------------------------------------
@op("K09a", 9, "afiliasi dihapus")
def k09a(c):
    if not c.pd.affiliations:
        raise NotApplicable("tidak ada afiliasi")
    for info in c.pd.affiliations:
        par = c.paras[info.idx]
        c.mark(par)
        E.delete_paragraph(par)


@op("K09b", 9, "penanda afiliasi penulis tidak cocok")
def k09b(c):
    if c.pd.authors is None:
        raise NotApplicable("baris penulis tidak ditemukan")
    par = c.paras[c.pd.authors.idx]
    norm_text = m2_parser._with_superscripts(par)
    groups = list(m2_parser.MARKER_RE.finditer(norm_text))
    if not groups:
        raise NotApplicable("penulis tanpa penanda afiliasi")
    g = groups[-1]
    new_n = max(c.pd.affiliation_markers or [0]) + 3
    orig = E.par_text(par)[g.start():g.end()]
    new = str(new_n) if re.fullmatch(r"\d+", orig) else str(new_n).translate(m2_parser.DIGIT_TO_SUP)
    c.mark(par)
    E.replace_range(par, g.start(), g.end(), new)


@op("K10f", 10, "email penulis korespondensi dihapus")
def k10f(c):
    corr = c.pd.corresponding
    if not corr or not corr["email"]:
        raise NotApplicable("tidak ada email penulis korespondensi")
    for off in range(0, 4):
        par = c.paras.get(corr["idx"] + off)
        if par is None:
            break
        text = E.par_text(par)
        m = m2_parser.EMAIL_RE.search(text)
        if m:
            c.mark(par)
            E.replace_range(par, m.start(), m.end(), "")
            return
    raise NotApplicable("email tidak ditemukan pada paragraf")


# ---- K13f/g istilah asing miring --------------------------------------------------------------------
def _foreign_spans(c):
    from checker import langid
    prm, out = c.params[13]["foreign_italic"], []
    for info in c.body(3):
        spans = langid.foreign_spans(info.raw_text, **_foreign_kwargs(c.pd, prm))
        ital = [(s, e) for s, e, _ in spans if m3_rules._italic_coverage(info, s, e) >= prm["min_italic_ratio"]]
        if ital:
            out.append((info, ital))
    return out


@op("K13f", 13, "istilah asing tidak miring pada 30% paragraf")
def k13f(c):
    items = _foreign_spans(c)
    if not items:
        raise NotApplicable("tidak ada istilah asing bercetak miring pada basis")
    by = {i.idx: s for i, s in items}
    for info in c.pick([i for i, _ in items]):
        par = c.paras[info.idx]
        c.mark(par)
        for s, e in by[info.idx]:
            E.set_italic_range(par, s, e, False)


@op("K13g", 13, "istilah asing majemuk hanya sebagian miring")
def k13g(c):
    items = [(i, [(s, e) for s, e in sp if re.search(r"[\s\-]", E.par_text(c.paras[i.idx])[s:e])]) for i, sp in _foreign_spans(c)]
    items = [(i, sp) for i, sp in items if sp]
    if not items:
        raise NotApplicable("tidak ada istilah majemuk bercetak miring")
    by = {i.idx: s for i, s in items}
    for info in c.pick([i for i, _ in items]):
        par = c.paras[info.idx]
        c.mark(par)
        text = E.par_text(par)
        for s, e in by[info.idx]:
            m = re.search(r"[\s\-]+", text[s:e])
            E.set_italic_range(par, s + m.end(), e, False)


# OPERATOR TAMBAHAN v1.1 (kind="ext" dan "benign")
# Cek letak di tabel (header/footer K02-K07, tabel informasi artikel K10) dan kontrol negatif istilah asing (K13).
# Varian tunggal saja; tidak masuk kolam majemuk/EA-EB kecuali --pool-ext (lihat process_base).
HF_PARTS = ("first_page_header", "header", "even_page_header", "first_page_footer", "footer", "even_page_footer")


def _unwrap_tables(root):
    """Ganti tiap tabel tingkat-atas pada `root` dengan paragraf isi selnya (tampilan mirip, bukan tabel lagi)."""
    n = 0
    for tbl in list(root.findall(qn("w:tbl"))):
        for tc in tbl.iter(qn("w:tc")):
            for p in tc.findall(qn("w:p")):
                tbl.addprevious(copy.deepcopy(p))
        tbl.getparent().remove(tbl)
        n += 1
    return n


def _text_of(p_el):
    return "".join(t.text or "" for t in p_el.iter(qn("w:t"))).strip()


def _need_identity(c):
    if not hasattr(c.pd, "identity"):
        raise NotApplicable("parser tidak memuat letak identitas (butuh checker v1.1)")


def _tc_pars(par):
    """Semua paragraf pada sel tabel yang memuat `par`; NotApplicable bila `par` tidak berada di sel tabel."""
    tc = par._p.getparent()
    if tc.tag != qn("w:tc"):
        raise NotApplicable("elemen tidak berada di dalam tabel pada basis")
    return [Paragraph(p, par._parent) for p in tc.findall(qn("w:p"))]


def _move_out(c, pars, primary):
    """Pindahkan `pars` (paragraf dari sel tabel identitas) menjadi paragraf biasa tepat setelah tabel itu, urut dokumen.
    Sel asal tetap valid (diberi paragraf kosong bila habis). `primary` = paragraf yang ditandai sebagai lokasi cacat."""
    uniq, seen = [], set()
    for p in pars:
        if id(p._p) not in seen:
            seen.add(id(p._p))
            uniq.append(p)
    tbls = [a for a in uniq[0]._p.iterancestors() if a.tag == qn("w:tbl")]
    if not tbls or tbls[-1].getparent().tag != qn("w:body"):
        raise NotApplicable("tabel identitas tidak berada langsung di badan dokumen")
    tbl = tbls[-1]
    order = {id(x): i for i, x in enumerate(tbl.iter(qn("w:p")))}
    uniq.sort(key=lambda p: order.get(id(p._p), 0))
    anchor, moved = tbl, None
    for p in uniq:
        el = copy.deepcopy(p._p)
        anchor.addnext(el)
        anchor = el
        tc = p._p.getparent()
        tc.remove(p._p)
        if tc.find(qn("w:p")) is None:
            tc.append(OxmlElement("w:p"))
        if p._p is primary._p:
            moved = Paragraph(el, c.doc._body)
    c.mark(moved if moved is not None else Paragraph(anchor, c.doc._body))


@op("K10g", 10, "abstrak diketik di luar tabel identitas", kind="ext")
def k10g(c):
    _need_identity(c)
    body = _abstract_pars(c)
    _tc_pars(body[0])                                         # harus berada di sel tabel
    tbls = [a for a in body[0]._p.iterancestors() if a.tag == qn("w:tbl")]
    label = next((p for p in tbls[-1].iter(qn("w:p"))
                  if re.fullmatch(r"(?i)(abstrak|abstract)\s*:?", _text_of(p))), None)
    if label is None:
        raise NotApplicable("label 'ABSTRAK' pada tabel tidak ditemukan")
    lab = Paragraph(label, body[0]._parent)
    _move_out(c, [lab] + body, lab)             # parser menunjuk paragraf label 'ABSTRAK' sebagai lokasi abstrak di luar tabel


@op("K10h", 10, "kata kunci diketik di luar tabel identitas", kind="ext")
def k10h(c):
    _need_identity(c)
    _, label, _, _ = _kw_info(c)
    pars = [p for p in _tc_pars(label) if E.par_text(p).strip()]
    _move_out(c, pars, label)


@op("K10i", 10, "penulis korespondensi diketik di luar tabel identitas [catatan: paragraf hasil pindahan ikut terbaca parser sebagai baris afiliasi; temuan format afiliasi tambahan pada K09 wajar]", side=(9,), kind="ext")
def k10i(c):
    _need_identity(c)
    corr = c.pd.corresponding
    if not corr or c.paras.get(corr["idx"]) is None:
        raise NotApplicable("penulis korespondensi tidak ditemukan")
    label = c.paras[corr["idx"]]
    _move_out(c, [p for p in _tc_pars(label) if E.par_text(p).strip()], label)


@op("K10j", 10, "Informasi Artikel/Riwayat Artikel diketik di luar tabel identitas [catatan: paragraf hasil pindahan ikut terbaca parser sebagai baris afiliasi; temuan format afiliasi tambahan pada K09 wajar]", side=(9,), kind="ext")
def k10j(c):
    _need_identity(c)
    entries = c.pd.identity.get("informasi") or []
    if not entries:
        raise NotApplicable("blok Informasi Artikel tidak ditemukan pada basis")
    pars = []
    for e in entries:
        pars += [p for p in _tc_pars(c.paras[e["idx"]]) if E.par_text(p).strip()]
    _move_out(c, pars, c.paras[entries[0]["idx"]])


# ---- operator tambahan v1.2: format abstrak/kata kunci, penulis korespondensi, isi tabel, spasi kosong -------------
def _abstract_format(c, run_fn=None, align=None):
    for par in _abstract_pars(c):
        c.mark(par)
        if align is not None:
            par.alignment = align
        if run_fn is not None:
            for r in E.inline_runs(par):
                run_fn(r)


@op("K10k", 10, "font isi abstrak Arial (seharusnya Cambria)", kind="ext")
def k10k(c):
    _abstract_format(c, run_fn=lambda r: setattr(r.font, "name", "Arial"))


@op("K10l", 10, "ukuran huruf isi abstrak 12 pt (seharusnya 10 pt)", kind="ext")
def k10l(c):
    _abstract_format(c, run_fn=lambda r: setattr(r.font, "size", Pt(12)))


@op("K10m", 10, "isi abstrak rata kiri (seharusnya rata kiri-kanan)", kind="ext")
def k10m(c):
    _abstract_format(c, align=WD_ALIGN_PARAGRAPH.LEFT)


@op("K10n", 10, "kata kunci rata kiri-kanan (seharusnya rata kiri)", kind="ext")
def k10n(c):
    _, label, _, rest = _kw_info(c)
    for par in [label] + rest:
        c.mark(par)
        par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


def _corr_lines(c):
    """Paragraf label + tiga baris (nama, afiliasi, email) penulis korespondensi; NotApplicable bila basis berbeda bentuk."""
    corr = c.pd.corresponding
    if not corr or corr.get("inline") or len(corr.get("lines", [])) < 3:
        raise NotApplicable("penulis korespondensi pada basis tidak berbentuk label + tiga baris terpisah")
    return c.paras[corr["idx"]], [c.paras[ln["idx"]] for ln in corr["lines"]]


@op("K10o", 10, "nama, afiliasi, dan email penulis korespondensi digabung dalam satu baris", kind="ext")
def k10o(c):
    label, pars = _corr_lines(c)
    joined = ", ".join(E.par_text(q).strip() for q in pars if E.par_text(q).strip())
    first = pars[0]
    c.mark(label)
    E.replace_range(first, 0, len(E.par_text(first)), joined)
    for q in pars[1:]:
        E.delete_paragraph(q)


@op("K10p", 10, "email penulis korespondensi ditulis di baris pertama (urutan nama, afiliasi, email terbalik)", kind="ext")
def k10p(c):
    _, pars = _corr_lines(c)
    first, last = pars[0], pars[-1]
    ta, tz = E.par_text(first), E.par_text(last)
    E.replace_range(first, 0, len(ta), tz)
    E.replace_range(last, 0, len(tz), ta)
    c.mark(first)


def _table_cells(c, header=None):
    """Paragraf bersuara di sel tabel isi (di luar kotak identitas). header=True: hanya baris pertama; False: selain baris pertama."""
    front = {t["index"] for t in c.pd.tables if t["front"]}
    items = [p for p in c.pd.paras if p.table_index is not None and p.table_index not in front and p.text
             and (header is None or (p.table_row == 0) == header)]
    if not items:
        raise NotApplicable("tidak ada tabel isi pada basis")
    return items


def _on_cells(c, fn, header=None):
    chosen = c.pick(_table_cells(c, header))
    for info in chosen:
        par = c.paras[info.idx]
        c.mark(par)
        fn(par)


@op("K15d", 15, "ukuran huruf isi tabel 10 pt pada 30% sel (seharusnya 8 pt)", kind="ext")
def k15d(c):
    _on_cells(c, lambda par: [setattr(r.font, "size", Pt(10)) for r in E.inline_runs(par)])


@op("K15e", 15, "font isi tabel Arial pada 30% sel (seharusnya Cambria)", kind="ext")
def k15e(c):
    _on_cells(c, lambda par: [setattr(r.font, "name", "Arial") for r in E.inline_runs(par)])


@op("K15g", 15, "teks baris pertama tabel (judul kolom) tidak tebal", kind="ext")
def k15g(c):
    head = _table_cells(c, header=True)
    if not any(p.bold for p in head):
        raise NotApplicable("baris pertama tabel pada basis memang tidak tebal")
    for info in head:
        par = c.paras[info.idx]
        c.mark(par)
        for r in E.inline_runs(par):
            r.font.bold = False


@op("K13h", 13, "spasi ganda di dalam kalimat pada 30% paragraf isi", kind="ext")
def k13h(c):
    def f(par):
        t = E.par_text(par)
        i = t.find(" ", 20)
        if i < 0:
            raise NotApplicable("paragraf tanpa spasi untuk digandakan")
        E.replace_range(par, i, i, " ")
    _on_body(c, f)


@op("K13i", 13, "baris kosong (Enter) di antara paragraf isi pada 30% paragraf", kind="ext")
def k13i(c):
    order = {p.idx: i for i, p in enumerate(c.pd.paras)}
    paras = c.pd.paras
    cand = [p for p in c.body(15) if order[p.idx] + 1 < len(paras)
            and paras[order[p.idx] + 1].role == "body" and paras[order[p.idx] + 1].text]
    if not cand:
        raise NotApplicable("tidak ada pasangan paragraf isi berurutan")
    for info in c.pick(cand):
        par = c.paras[info.idx]
        c.mark(par)                                          # lokasi temuan = paragraf tepat sebelum baris kosong
        blank = E.clone_after(par)
        for ch in list(blank._p):
            if ch.tag != qn("w:pPr"):
                blank._p.remove(ch)


# ---- varian NETRAL (kontrol negatif): bukan cacat, sistem harus tetap menilai sesuai -----------------------------
BENIGN_ABBR = " Kolom dfl dan pkg dibaca dari berkas src, lalu parameter cfg dan env diatur."
BENIGN_CODE = " Berkas model.pkl dan pkg_1 disimpan di src/utils; contoh tersedia di https://github.com/user/pkg/dfl."


def _append_benign(c, text):
    items = c.body(15)
    if not items:
        raise NotApplicable("tidak ada paragraf isi")
    for info in c.pick(items, frac=0.2, n_min=2):
        par = c.paras[info.idx]
        t = E.par_text(par)
        c.mark(par)
        E.replace_range(par, len(t), len(t), text)


@op("N13a", 13, "NETRAL: singkatan huruf kecil (dfl, pkg, src, cfg, env) tanpa miring; seharusnya BUKAN istilah asing",
    kind="benign")
def n13a(c):
    _append_benign(c, BENIGN_ABBR)


@op("N13b", 13, "NETRAL: nama berkas, identifier kode, jalur, dan URL tanpa miring; seharusnya BUKAN istilah asing",
    kind="benign")
def n13b(c):
    _append_benign(c, BENIGN_CODE)


@op("N13c", 13, "NETRAL: Tab di awal paragraf (indentasi baris pertama tetap 1,27 cm); seharusnya BUKAN pelanggaran blank space",
    kind="benign")
def n13c(c):
    items = c.body(15)
    if not items:
        raise NotApplicable("tidak ada paragraf isi")
    for info in c.pick(items, frac=0.2, n_min=2):
        par = c.paras[info.idx]
        first = next(iter(E.inline_runs(par)), None)
        if first is None:
            continue
        c.mark(par)
        r = OxmlElement("w:r")
        r.append(OxmlElement("w:tab"))
        first._r.addprevious(r)


@op("N15a", 15, "NETRAL: teks pada baris data tabel (bukan baris pertama) dicetak tebal; seharusnya BUKAN pelanggaran",
    kind="benign")
def n15a(c):
    _on_cells(c, lambda par: [setattr(r.font, "bold", True) for r in E.inline_runs(par)], header=False)


# ---- OPERATOR HEADER/FOOTER (K02-K07) dan TABEL INFORMASI ARTIKEL (K10 tambahan) ------------------------------------
# Semua operator di bagian ini bertipe "ext" (varian tunggal) kecuali yang bertanda (std) pada docstring modul.
# Header/footer yang diubah selalu milik section pertama, sama dengan yang dibaca sistem pemeriksa.
HF_REGIONS = {
    "header_first": ("first_page_header", "header halaman pertama"),
    "footer_first": ("first_page_footer", "footer halaman pertama"),
    "header_even": ("even_page_header", "header halaman genap"),
    "footer_even": ("even_page_footer", "footer halaman genap"),
    "header_odd": ("header", "header halaman ganjil"),
    "footer_odd": ("footer", "footer halaman ganjil"),
}
REGION_CRITERION = {"header_first": 2, "footer_first": 3, "header_even": 4, "footer_even": 5,
                    "header_odd": 6, "footer_odd": 7}
BORDER_ORDER = ("top", "left", "bottom", "right", "between", "bar")
PPR_AFTER_BORDER = ("w:shd", "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap", "w:overflowPunct",
                    "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd", "w:snapToGrid",
                    "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap", "w:jc",
                    "w:textDirection", "w:textAlignment", "w:textboxTightWrap", "w:outlineLvl", "w:divId",
                    "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange")
TBL_PR_AFTER_BORDERS = ("w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook", "w:tblCaption", "w:tblDescription")
TRPR_BEFORE_HEIGHT = ("w:cnfStyle", "w:divId", "w:gridBefore", "w:gridAfter", "w:wBefore", "w:wAfter", "w:cantSplit")


def _hf_part(ctx, region):
    attribute, label = HF_REGIONS[region]
    part = getattr(ctx.doc.sections[0], attribute)
    if part.is_linked_to_previous:
        raise NotApplicable(f"{label} tidak terdefinisi pada basis")
    return part


def _hf_table(ctx, region):
    part = _hf_part(ctx, region)
    table = part._element.find(qn("w:tbl"))
    if table is None:
        raise NotApplicable(f"{HF_REGIONS[region][1]} pada basis tidak memakai tabel")
    return part, table


def _first_row_cells(table):
    return table.find(qn("w:tr")).findall(qn("w:tc"))


def _cell_paragraphs(part, cell_element):
    return [Paragraph(para_element, part) for para_element in cell_element.findall(qn("w:p"))]


def _text_paragraphs(paragraphs):
    return [paragraph for paragraph in paragraphs if E.par_text(paragraph).strip()]


def _region_cell(ctx, region, column):
    """(part, tabel, sel) pada baris pertama; column dimulai dari 1."""
    part, table = _hf_table(ctx, region)
    cells = _first_row_cells(table)
    if column > len(cells):
        raise NotApplicable(f"{HF_REGIONS[region][1]} tidak punya kolom {column} pada basis")
    return part, table, cells[column - 1]


def _every_run(paragraphs):
    for paragraph in paragraphs:
        yield from E.inline_runs(paragraph)


def _set_cell_width(cell_element, twips):
    cell_properties = cell_element.find(qn("w:tcPr"))
    if cell_properties is None:
        cell_properties = OxmlElement("w:tcPr")
        cell_element.insert(0, cell_properties)
    width = cell_properties.find(qn("w:tcW"))
    if width is None:
        width = OxmlElement("w:tcW")
        cell_properties.insert(0, width)
    width.set(qn("w:w"), str(twips))
    width.set(qn("w:type"), "dxa")


def _set_column_widths(table, widths_in):
    """Atur lebar kolom (inci) pada tblGrid dan semua sel; sel gabungan horizontal mendapat jumlah lebar kolomnya."""
    twips = [round(width * 1440) for width in widths_in]
    grid = table.find(qn("w:tblGrid"))
    for grid_column, width in zip(grid.findall(qn("w:gridCol")), twips):
        grid_column.set(qn("w:w"), str(width))
    for row in table.findall(qn("w:tr")):
        pointer = 0
        for cell in row.findall(qn("w:tc")):
            span_element = cell.find(qn("w:tcPr") + "/" + qn("w:gridSpan"))
            span = int(span_element.get(qn("w:val"))) if span_element is not None else 1
            _set_cell_width(cell, sum(twips[pointer:pointer + span]))
            pointer += span


def _shift_column_width(table, inches=1.0):
    """Pindahkan `inches` dari kolom terlebar ke kolom terakhir (atau ke kolom pertama bila terlebar = terakhir);
    lebar total tetap."""
    grid = table.find(qn("w:tblGrid")).findall(qn("w:gridCol"))
    widths = [int(column.get(qn("w:w"))) / 1440 for column in grid]
    widest = widths.index(max(widths))
    target = len(widths) - 1 if widest != len(widths) - 1 else 0
    if widest == target:
        raise NotApplicable("tabel hanya punya satu kolom")
    widths[widest] -= inches
    widths[target] += inches
    _set_column_widths(table, widths)


def _remove_table_borders(table):
    table_properties = table.find(qn("w:tblPr"))
    existing = table_properties.find(qn("w:tblBorders"))
    if existing is not None:
        table_properties.remove(existing)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "nil")
        borders.append(element)
    anchor = next((found for found in (table_properties.find(qn(tag)) for tag in TBL_PR_AFTER_BORDERS)
                   if found is not None), None)
    if anchor is not None:
        anchor.addprevious(borders)
    else:
        table_properties.append(borders)
    for cell_borders in list(table.iter(qn("w:tcBorders"))):
        cell_borders.getparent().remove(cell_borders)


def _set_row_height(table, twips, rule="atLeast"):
    row = table.find(qn("w:tr"))
    row_properties = row.find(qn("w:trPr"))
    if row_properties is None:
        row_properties = OxmlElement("w:trPr")
        row.find(qn("w:tc")).addprevious(row_properties)
    height = row_properties.find(qn("w:trHeight"))
    if height is None:
        height = OxmlElement("w:trHeight")
        before = [found for found in (row_properties.find(qn(tag)) for tag in TRPR_BEFORE_HEIGHT) if found is not None]
        if before:
            before[-1].addnext(height)
        else:
            row_properties.insert(0, height)
    height.set(qn("w:val"), str(twips))
    height.set(qn("w:hRule"), rule)


def _set_vertical_align(cell_element, value):
    cell_properties = cell_element.find(qn("w:tcPr"))
    if cell_properties is None:
        cell_properties = OxmlElement("w:tcPr")
        cell_element.insert(0, cell_properties)
    element = cell_properties.find(qn("w:vAlign"))
    if element is None:
        element = OxmlElement("w:vAlign")
        cell_properties.append(element)
    element.set(qn("w:val"), value)


def _set_paragraph_border(paragraph, edge, value, size=None):
    """Border paragraf langsung (menimpa style). value 'nil' = tanpa garis; size dalam seperdelapan poin."""
    paragraph_properties = paragraph._p.get_or_add_pPr()
    borders = paragraph_properties.find(qn("w:pBdr"))
    if borders is None:
        borders = OxmlElement("w:pBdr")
        anchor = next((found for found in (paragraph_properties.find(qn(tag)) for tag in PPR_AFTER_BORDER)
                       if found is not None), None)
        if anchor is not None:
            anchor.addprevious(borders)
        else:
            paragraph_properties.append(borders)
    existing = borders.find(qn(f"w:{edge}"))
    if existing is not None:
        borders.remove(existing)
    element = OxmlElement(f"w:{edge}")
    element.set(qn("w:val"), value)
    if value != "nil":
        element.set(qn("w:sz"), str(size))
        element.set(qn("w:space"), "1")
        element.set(qn("w:color"), "auto")
    position = BORDER_ORDER.index(edge)
    for child in list(borders):
        name = child.tag.split("}")[-1]
        if name in BORDER_ORDER and BORDER_ORDER.index(name) > position:
            child.addprevious(element)
            return
    borders.append(element)


def _page_field_paragraphs(paragraphs):
    return [paragraph for paragraph in paragraphs if m2_parser._has_page_field(paragraph._p)]


# --- operator generik per wilayah -------------------------------------------------------------------------------
def _op_unwrap(region):
    def run(ctx):
        part = _hf_part(ctx, region)
        if not _unwrap_tables(part._element):
            raise NotApplicable(f"{HF_REGIONS[region][1]} pada basis tidak memakai tabel")
    return run


def _op_column_width(region):
    def run(ctx):
        _, table = _hf_table(ctx, region)
        _shift_column_width(table)
    return run


def _op_borders(region):
    def run(ctx):
        _, table = _hf_table(ctx, region)
        _remove_table_borders(table)
    return run


def _op_page_typed(region):
    def run(ctx):
        part = _hf_part(ctx, region)
        if not E.replace_page_fields(part._element, "1"):
            raise NotApplicable(f"tidak ada field PAGE di {HF_REGIONS[region][1]}")
    return run


def _op_first_column_text(region):
    def run(ctx):
        part, _, cell = _region_cell(ctx, region, 1)
        paragraphs = _cell_paragraphs(part, cell)
        paragraphs[0].add_run("Halaman")
    return run


def _op_page_align_left(region):
    def run(ctx):
        part, table = _hf_table(ctx, region)
        targets = _page_field_paragraphs(_cell_paragraphs(part, _first_row_cells(table)[-1]))
        if not targets:
            raise NotApplicable("kolom terakhir tidak memuat field PAGE")
        for paragraph in targets:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    return run


def _op_page_valign_top(region):
    def run(ctx):
        _, table = _hf_table(ctx, region)
        _set_vertical_align(_first_row_cells(table)[-1], "top")
    return run


def _register(code, region, description, function, kind="ext"):
    op(code, REGION_CRITERION[region], description, kind=kind)(function)


# --- K02 header halaman pertama ---------------------------------------------------------------------------------
def _header_first_height(ctx):
    _, table = _hf_table(ctx, "header_first")
    _set_row_height(table, 720)


def _header_first_font(ctx):
    part, _, cell = _region_cell(ctx, "header_first", 2)
    runs = list(_every_run(_text_paragraphs(_cell_paragraphs(part, cell))))
    if not runs:
        raise NotApplicable("kolom 2 header halaman pertama tidak bertulisan")
    for run in runs:
        run.font.name, run.font.size, run.font.bold = "Arial", Pt(11), False


def _header_first_align(ctx):
    part, _, cell = _region_cell(ctx, "header_first", 2)
    for paragraph in _cell_paragraphs(part, cell):
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _set_vertical_align(cell, "top")


def _header_first_text(ctx):
    part, _, cell = _region_cell(ctx, "header_first", 2)
    targets = _text_paragraphs(_cell_paragraphs(part, cell))
    if not targets:
        raise NotApplicable("kolom 2 header halaman pertama tidak bertulisan")
    E.replace_range(targets[0], 0, len(E.par_text(targets[0])), "JURNAL INFORMATIKA UNTIRTA")


def _header_first_flag(ctx):
    section = ctx.doc.sections[0]
    if not section.different_first_page_header_footer:
        raise NotApplicable("opsi Different First Page sudah nonaktif")
    section.different_first_page_header_footer = False


def _header_first_logo(ctx):
    _, _, cell = _region_cell(ctx, "header_first", 1)
    drawings = list(cell.iter(qn("w:drawing"), qn("w:pict")))
    if not drawings:
        raise NotApplicable("kolom 1 header halaman pertama tidak memuat logo")
    for drawing in drawings:
        run = next((ancestor for ancestor in drawing.iterancestors() if ancestor.tag == qn("w:r")), None)
        if run is not None and run.getparent() is not None:
            run.getparent().remove(run)


_register("K02a", "header_first", "tinggi baris tabel header halaman pertama 0,50\" (seharusnya minimal 0,81\")",
          _header_first_height, kind="std")
_register("K02b", "header_first", "lebar kolom tabel header halaman pertama diubah (total tetap 6,50\")",
          _op_column_width("header_first"))
_register("K02c", "header_first", "border tabel header halaman pertama dihapus", _op_borders("header_first"))
_register("K02d", "header_first", "teks header halaman pertama Arial 11 pt tidak tebal", _header_first_font)
_register("K02e", "header_first", "teks header halaman pertama rata kiri dan rata atas", _header_first_align)
_register("K02f", "header_first", "teks header halaman pertama diubah", _header_first_text)
_register("K02g", "header_first", "opsi Different First Page dimatikan", _header_first_flag)
_register("K02h", "header_first", "header halaman pertama diketik sebagai paragraf biasa (bukan tabel)",
          _op_unwrap("header_first"))
_register("K02i", "header_first", "logo pada kolom 1 header halaman pertama dihapus", _header_first_logo)

# --- K03 footer halaman pertama ---------------------------------------------------------------------------------
_register("K03a", "footer_first", "nomor halaman footer pertama diketik manual (field PAGE dihapus)",
          _op_page_typed("footer_first"), kind="std")
_register("K03b", "footer_first", "kolom 1 footer halaman pertama berisi teks (seharusnya kosong)",
          _op_first_column_text("footer_first"))
_register("K03c", "footer_first", "nomor halaman footer pertama rata kiri (seharusnya rata kanan)",
          _op_page_align_left("footer_first"))
_register("K03d", "footer_first", "lebar kolom tabel footer halaman pertama diubah (total tetap 6,50\")",
          _op_column_width("footer_first"))
_register("K03e", "footer_first", "border tabel footer halaman pertama dihapus", _op_borders("footer_first"))
_register("K03f", "footer_first", "footer halaman pertama diketik sebagai paragraf biasa (bukan tabel)",
          _op_unwrap("footer_first"))


# --- K04 header halaman genap -----------------------------------------------------------------------------------
def _header_even_flag(ctx):
    if not ctx.doc.settings.odd_and_even_pages_header_footer:
        raise NotApplicable("opsi sudah nonaktif")
    ctx.doc.settings.odd_and_even_pages_header_footer = False


def _header_even_issn(ctx):
    part, _, cell = _region_cell(ctx, "header_even", 2)
    for paragraph in _text_paragraphs(_cell_paragraphs(part, cell)):
        text = E.par_text(paragraph)
        start = text.find("3163-7434")
        if start >= 0:
            E.replace_range(paragraph, start, start + len("3163-7434"), "0000-0000")
            return
    raise NotApplicable("nomor E-ISSN tidak ditemukan pada kolom 2")


def _header_even_font(ctx):
    part = _hf_part(ctx, "header_even")
    runs = list(_every_run([Paragraph(element, part) for element in part._element.iter(qn("w:p"))]))
    if not runs:
        raise NotApplicable("header genap tidak bertulisan")
    for run in runs:
        run.font.name = "Arial"


def _header_even_align(ctx):
    part, _, cell = _region_cell(ctx, "header_even", 2)
    for paragraph in _cell_paragraphs(part, cell):
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT


_register("K04a", "header_even", "opsi halaman ganjil-genap dimatikan", _header_even_flag, kind="std")
_register("K04b", "header_even", "nomor E-ISSN pada header halaman genap diubah", _header_even_issn)
_register("K04c", "header_even", "font seluruh header halaman genap Arial (seharusnya Cambria)", _header_even_font)
_register("K04d", "header_even", "kolom 2 header halaman genap rata kiri (seharusnya rata kanan)", _header_even_align)
_register("K04e", "header_even", "lebar kolom tabel header halaman genap diubah (total tetap 6,50\")",
          _op_column_width("header_even"))
_register("K04f", "header_even", "border tabel header halaman genap dihapus", _op_borders("header_even"))
_register("K04g", "header_even", "header halaman genap diketik sebagai paragraf biasa (bukan tabel)",
          _op_unwrap("header_even"))


# --- K05 footer halaman genap -----------------------------------------------------------------------------------
def _footer_even_page_only(ctx):
    part = _hf_part(ctx, "footer_even")
    element = part._element
    paragraphs = list(element.iter(qn("w:p")))
    if not paragraphs:
        raise NotApplicable("footer genap tidak memuat paragraf")
    _strip_non_field_text(element)                   # tabel footer dipertahankan: hanya satu cacat (isi), bukan letak
    if not m2_parser._has_page_field(element):
        E.add_page_field(Paragraph(paragraphs[0], part))


def _footer_even_line(ctx, number):
    part, _, cell = _region_cell(ctx, "footer_even", 1)
    lines = _text_paragraphs(_cell_paragraphs(part, cell))
    if len(lines) < number:
        raise NotApplicable(f"footer genap pada basis tidak punya baris {number}")
    return lines[number - 1]


def _footer_even_title(ctx):
    line = _footer_even_line(ctx, 1)
    E.replace_range(line, 0, len(E.par_text(line)), "Judul Lain yang Berbeda dengan Artikel")


def _footer_even_title_plain(ctx):
    line = _footer_even_line(ctx, 1)
    if not any(run.font.bold or run.bold for run in E.inline_runs(line)):
        raise NotApplicable("judul pada footer genap basis memang tidak tebal")
    for run in E.inline_runs(line):
        run.font.bold = False


def _footer_even_authors(ctx):
    line = _footer_even_line(ctx, 2)
    E.replace_range(line, 0, len(E.par_text(line)), "Penulis Lain")


def _footer_even_size(ctx):
    part, _, cell = _region_cell(ctx, "footer_even", 1)
    runs = list(_every_run(_text_paragraphs(_cell_paragraphs(part, cell))))
    if not runs:
        raise NotApplicable("kolom 1 footer genap tidak bertulisan")
    for run in runs:
        run.font.size = Pt(10)


_register("K05a", "footer_even", "footer halaman genap hanya berisi nomor halaman", _footer_even_page_only, kind="std")
_register("K05b", "footer_even", "baris 1 footer genap bukan judul artikel", _footer_even_title)
_register("K05c", "footer_even", "judul pada footer genap tidak tebal", _footer_even_title_plain)
_register("K05d", "footer_even", "baris 2 footer genap bukan daftar penulis artikel", _footer_even_authors)
_register("K05e", "footer_even", "ukuran huruf kolom 1 footer genap 10 pt (seharusnya 8 pt)", _footer_even_size)
_register("K05f", "footer_even", "nomor halaman footer genap rata kiri (seharusnya rata kanan)",
          _op_page_align_left("footer_even"))
_register("K05g", "footer_even", "nomor halaman footer genap rata atas (seharusnya tengah vertikal)",
          _op_page_valign_top("footer_even"))
_register("K05h", "footer_even", "nomor halaman footer genap diketik manual (field PAGE dihapus)",
          _op_page_typed("footer_even"))
_register("K05i", "footer_even", "border tabel footer halaman genap dihapus", _op_borders("footer_even"))
_register("K05j", "footer_even", "footer halaman genap diketik sebagai paragraf biasa (bukan tabel)",
          _op_unwrap("footer_even"))
_register("K05k", "footer_even", "lebar kolom tabel footer halaman genap diubah (total tetap 6,50\")",
          _op_column_width("footer_even"))


# --- K06 header halaman ganjil ----------------------------------------------------------------------------------
def _header_odd_paragraphs(ctx):
    part = _hf_part(ctx, "header_odd")
    paragraphs = _text_paragraphs([Paragraph(element, part) for element in part._element.findall(qn("w:p"))])
    if not paragraphs:
        raise NotApplicable("header ganjil tidak memuat paragraf bertulisan di luar tabel")
    return paragraphs


def _header_odd_font(ctx):
    for run in _every_run(_header_odd_paragraphs(ctx)):
        run.font.name = "Arial"


def _header_odd_size(ctx):
    for run in _every_run(_header_odd_paragraphs(ctx)):
        run.font.size = Pt(11)


def _header_odd_align(ctx):
    for paragraph in _header_odd_paragraphs(ctx):
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT


def _header_odd_no_border(ctx):
    for paragraph in _header_odd_paragraphs(ctx):
        _set_paragraph_border(paragraph, "bottom", "nil")


def _header_odd_thin_border(ctx):
    for paragraph in _header_odd_paragraphs(ctx):
        _set_paragraph_border(paragraph, "bottom", "single", 8)


def _header_odd_top_border(ctx):
    for paragraph in _header_odd_paragraphs(ctx):
        _set_paragraph_border(paragraph, "top", "single", 4)


def _header_odd_word(ctx):
    hit = False
    for paragraph in _header_odd_paragraphs(ctx):
        text = E.par_text(paragraph)
        for match in reversed(list(re.finditer("JISINTA", text))):
            E.replace_range(paragraph, match.start(), match.end(), "JURNAL")
            hit = True
    if not hit:
        raise NotApplicable("kata JISINTA tidak ditemukan pada header ganjil")


_register("K06a", "header_odd", "font header halaman ganjil Arial (seharusnya Quattrocento Sans)", _header_odd_font,
          kind="std")
_register("K06b", "header_odd", "ukuran huruf header halaman ganjil 11 pt (seharusnya 9 pt)", _header_odd_size)
_register("K06c", "header_odd", "header halaman ganjil rata kiri (seharusnya rata kiri-kanan)", _header_odd_align)
_register("K06d", "header_odd", "border bawah header halaman ganjil dihapus", _header_odd_no_border)
_register("K06e", "header_odd", "border bawah header halaman ganjil 1 pt (seharusnya 2,25 pt)", _header_odd_thin_border)
_register("K06f", "header_odd", "header halaman ganjil memiliki border atas (seharusnya hanya border bawah)",
          _header_odd_top_border)
_register("K06g", "header_odd", "kata JISINTA pada header halaman ganjil diganti", _header_odd_word)


# --- K07 footer halaman ganjil ----------------------------------------------------------------------------------
def _footer_odd_extra_paragraph(ctx):
    part, _ = _hf_table(ctx, "footer_odd")
    part.add_paragraph("Halaman")


_register("K07a", "footer_odd", "nomor halaman footer ganjil diketik manual (field PAGE dihapus)",
          _op_page_typed("footer_odd"), kind="std")
_register("K07b", "footer_odd", "teks tambahan di luar tabel pada footer halaman ganjil", _footer_odd_extra_paragraph)
_register("K07c", "footer_odd", "kolom 1 footer halaman ganjil berisi teks (seharusnya kosong)",
          _op_first_column_text("footer_odd"))
_register("K07d", "footer_odd", "nomor halaman footer ganjil rata kiri (seharusnya rata kanan)",
          _op_page_align_left("footer_odd"))
_register("K07e", "footer_odd", "border tabel footer halaman ganjil dihapus", _op_borders("footer_odd"))
_register("K07f", "footer_odd", "footer halaman ganjil diketik sebagai paragraf biasa (bukan tabel)",
          _op_unwrap("footer_odd"))
_register("K07g", "footer_odd", "lebar kolom tabel footer halaman ganjil diubah (total tetap 6,50\")",
          _op_column_width("footer_odd"))


# --- K10 tabel informasi artikel: bentuk, label, kata kunci ------------------------------------------------------
def _article_table_element(ctx):
    model = ctx.pd.article_table
    if model is None:
        raise NotApplicable("tabel informasi artikel tidak ditemukan pada basis")
    for cell in model["cells"]:
        for index in cell["idxs"]:
            tables = [ancestor for ancestor in ctx.paras[index]._p.iterancestors() if ancestor.tag == qn("w:tbl")]
            if tables:
                return tables[-1], model
    raise NotApplicable("tabel informasi artikel tidak memuat paragraf")


def _article_cell(model, row, column):
    return next((cell for cell in model["cells"] if cell["row"] == row and cell["col"] == column), None)


def _mark_article_table(ctx, model):
    for cell in model["cells"]:
        if cell["idxs"]:
            ctx.mark(ctx.paras[cell["idxs"][0]])
            return


def _keyword_paragraph_edit(ctx, edit):
    """Terapkan `edit(keywords)` -> daftar kata kunci baru, pada bentuk satu paragraf maupun satu paragraf per kata."""
    mode, label, match, keyword_paragraphs = _kw_info(ctx)
    keywords = list(ctx.pd.keywords)
    new_keywords = edit(keywords)
    ctx.mark(label)
    if mode == "inline":
        text = E.par_text(label)
        E.replace_range(label, match.start(2), len(text), _kw_sep(text).join(new_keywords))
    else:
        for paragraph, keyword in zip(keyword_paragraphs, new_keywords):
            E.replace_range(paragraph, 0, len(E.par_text(paragraph)), keyword)


@op("K10q", 10, "kata kunci berbentuk jamak (kata ulang 'x-x')", kind="ext")
def k10q(ctx):
    _keyword_paragraph_edit(ctx, lambda keywords: [f"{keywords[0]}-{keywords[0]}"] + keywords[1:])


@op("K10r", 10, "kata kunci memuat kata penghubung 'dan'", kind="ext")
def k10r(ctx):
    _keyword_paragraph_edit(ctx, lambda keywords: keywords[:-1] + [f"{keywords[-1]} dan analisis"])


@op("K10s", 10, "lebar kolom tabel informasi artikel diubah (total tetap 6,50\")", kind="ext")
def k10s(ctx):
    table, model = _article_table_element(ctx)
    _mark_article_table(ctx, model)
    grid = [int(column.get(qn("w:w"))) / 1440 for column in table.find(qn("w:tblGrid")).findall(qn("w:gridCol"))]
    if len(grid) != 2:
        raise NotApplicable("tabel informasi artikel pada basis tidak 2 kolom")
    _set_column_widths(table, [grid[0] + 1.0, grid[1] - 1.0])


@op("K10t", 10, "border tabel informasi artikel dihapus", kind="ext")
def k10t(ctx):
    table, model = _article_table_element(ctx)
    _mark_article_table(ctx, model)
    _remove_table_borders(table)


@op("K10u", 10, "sel abstrak tidak digabung (kolom kanan baris 2-3 terpisah)", kind="ext")
def k10u(ctx):
    table, model = _article_table_element(ctx)
    rows = table.findall(qn("w:tr"))
    if len(rows) < 3:
        raise NotApplicable("tabel informasi artikel kurang dari 3 baris")
    for cell in rows[2].findall(qn("w:tc")):
        merge = cell.find(qn("w:tcPr") + "/" + qn("w:vMerge"))
        if merge is not None and merge.get(qn("w:val")) != "restart":
            merge.getparent().remove(merge)
            _mark_article_table(ctx, model)
            return
    raise NotApplicable("tidak ada sel gabungan vertikal pada baris 3")


@op("K10v", 10, "baris 4 tidak digabung dua kolom (Penulis Korespondensi di kolom 1 saja)", kind="ext")
def k10v(ctx):
    table, model = _article_table_element(ctx)
    rows = table.findall(qn("w:tr"))
    if len(rows) < 4:
        raise NotApplicable("tabel informasi artikel kurang dari 4 baris")
    cell = rows[3].find(qn("w:tc"))
    span = cell.find(qn("w:tcPr") + "/" + qn("w:gridSpan"))
    if span is None:
        raise NotApplicable("baris 4 pada basis tidak digabung")
    widths = [int(column.get(qn("w:w"))) for column in table.find(qn("w:tblGrid")).findall(qn("w:gridCol"))]
    span.getparent().remove(span)
    _set_cell_width(cell, widths[0])
    empty = OxmlElement("w:tc")
    _set_cell_width(empty, sum(widths[1:]))
    empty.append(OxmlElement("w:p"))
    cell.addnext(empty)
    _mark_article_table(ctx, model)


@op("K10w", 10, "label 'Riwayat Artikel' diganti 'Sejarah Artikel'", kind="ext")
def k10w(ctx):
    _, model = _article_table_element(ctx)
    cell = _article_cell(model, 1, 0)
    for index in (cell["idxs"] if cell else []):
        paragraph = ctx.paras[index]
        text = E.par_text(paragraph)
        if re.match(r"(?i)riwayat artikel", text):
            ctx.mark(paragraph)
            E.replace_range(paragraph, 0, len("Riwayat Artikel"), "Sejarah Artikel")
            return
    raise NotApplicable("label 'Riwayat Artikel' tidak ditemukan pada baris 2")


@op("K10x", 10, "label 'Informasi Artikel' pada baris 1 tidak tebal", kind="ext")
def k10x(ctx):
    _, model = _article_table_element(ctx)
    cell = _article_cell(model, 0, 0)
    if cell is None or not cell["idxs"]:
        raise NotApplicable("sel label baris 1 tidak ditemukan")
    for index in cell["idxs"]:
        paragraph = ctx.paras[index]
        ctx.mark(paragraph)
        for run in E.inline_runs(paragraph):
            run.font.bold = False


@op("K10y", 10, "spasi baris isi tabel informasi artikel 1,5 (seharusnya 1,15)", kind="ext")
def k10y(ctx):
    _, model = _article_table_element(ctx)
    marked = False
    for cell in model["cells"]:
        for index in cell["idxs"]:
            paragraph = ctx.paras[index]
            if E.par_text(paragraph).strip():
                if not marked:
                    ctx.mark(paragraph)
                    marked = True
                paragraph.paragraph_format.line_spacing = 1.5


@op("K10z", 10, "font label kolom kiri tabel informasi artikel Arial (seharusnya Cambria)", kind="ext")
def k10z(ctx):
    _, model = _article_table_element(ctx)
    marked = False
    for row in (0, 1, 2):
        cell = _article_cell(model, row, 0)
        for index in (cell["idxs"] if cell else []):
            paragraph = ctx.paras[index]
            if not marked:
                ctx.mark(paragraph)
                marked = True
            for run in E.inline_runs(paragraph):
                run.font.name = "Arial"
    if not marked:
        raise NotApplicable("label kolom kiri tidak ditemukan")



# ---- R01 verifikasi Crossref (varian referensi) --------------------------------------------------
def _ref_title_span(text):
    m = re.search(r"[\u201c\"](.+?)[\u201d\"]", text)
    return (m.start(1), m.end(1)) if m else None


@op("R01", 17, "verifikasi Crossref: DOI tak terdaftar / judul tak cocok / referensi fiktif", kind="ref")
def r01(c):
    refs = [r for r in c.pd.references if r["doi"] and r["has_quoted_title"] and r["num"] is not None]
    if len(refs) < 3:
        raise NotApplicable("kurang dari 3 referensi ber-DOI dan berjudul")
    sel = c.rng.sample(refs, min(9, len(refs)))
    ga, gb, gc = sel[0::3], sel[1::3], sel[2::3]
    spare = [r for r in refs if r not in sel]
    labels = {}
    for r in ga:                                                  # (a) DOI tidak terdaftar
        par = c.paras[r["idx"]]
        text = E.par_text(par)
        m = m2_parser.DOI_RE.search(text)
        end = m.start() + len(m.group(0).rstrip(".,;)"))
        c.mark(par)
        E.replace_range(par, end, end, "zz9")
        labels[r["num"]] = "R01a"
    titles = []
    for r in gb:
        s, e = _ref_title_span(E.par_text(c.paras[r["idx"]]))
        titles.append(E.par_text(c.paras[r["idx"]])[s:e])
    if len(gb) == 1 and spare:
        s, e = _ref_title_span(E.par_text(c.paras[spare[0]["idx"]]))
        titles = [E.par_text(c.paras[spare[0]["idx"]])[s:e]]
    elif len(gb) > 1:
        titles = titles[1:] + titles[:1]
    for r, new_title in zip(gb, titles):                          # (b) judul tidak cocok dengan DOI
        par = c.paras[r["idx"]]
        s, e = _ref_title_span(E.par_text(par))
        c.mark(par)
        E.replace_range(par, s, e, new_title)
        labels[r["num"]] = "R01b"
    for n, r in enumerate(gc, 1):                                 # (c) referensi fiktif tanpa DOI
        par = c.paras[r["idx"]]
        text = E.par_text(par)
        pre = re.match(r"^\[\d+\]\s*", text)
        fake = (f"A. Fiktif, \u201cPenerapan Metode Hipotetis untuk Verifikasi Tidak Terdaftar {n},\u201d "
                "Jurnal Fiktif Nusantara, vol. 99, no. 9, pp. 1\u201310, 2024.")
        c.mark(par)
        E.replace_range(par, len(pre.group(0)) if pre else 0, len(text), fake)
        labels[r["num"]] = "R01c"
    c.state["ref_labels"] = labels


# PEMBANGUNAN VARIAN
def sha256(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def prefix_of(base):
    stem = Path(base).stem
    m = re.match(r"^(.*?)[-_ ]?base$", stem, re.I)
    return m.group(1) if m and m.group(1) else stem


def para_texts(path):
    return [E.par_text(p) for _, p, _ in m2_parser.iter_paragraphs(Document(str(path)))]


def build_variant(base, codes, key, seed, workdir, soffice, params):
    """Terapkan `codes` (urut ORDER) pada salinan basis. Kembalikan (path_kerja, defects, skipped, state)."""
    work = Path(workdir) / f"{key}.docx"
    shutil.copy(base, work)
    rng = random.Random(f"{seed}:{key}")
    defects, skipped, state = [], [], {}
    for code in sorted(codes, key=lambda cd: ORDER.index(OPS[cd].criterion)):
        o = OPS[code]
        ctx = Ctx(work, rng, soffice, params)
        try:
            o.func(ctx)
        except NotApplicable as exc:
            skipped.append({"code": code, "reason": str(exc)})
            continue
        except Exception as exc:                      # satu operator gagal tidak boleh menghentikan batch
            skipped.append({"code": code, "reason": f"galat penyuntingan ({type(exc).__name__}: {exc})"})
            print(f"  ! {key}: {code} dilewati karena galat: {type(exc).__name__}: {exc}")
            continue
        ctx.save()
        locs = []
        for par, before, role in ctx.marks:
            attached = par._p.getparent() is not None
            locs.append({"role": role, "before": before, "after": E.par_text(par)[:80] if attached else None})
        rec = {"code": code, "criterion": o.criterion, "description": o.desc,
               "side_effects": list(o.side), "locations": locs}
        if "ref_labels" in ctx.state:
            rec["reference_labels"] = ctx.state["ref_labels"]
        defects.append(rec)
        state.update(ctx.state)
    return work, defects, skipped, state


def finalize(work, out_path, defects, state):
    """Tulis metadata halaman (bila ada), salin ke folder keluaran, dan resolusikan indeks paragraf akhir."""
    if "pages" in state:
        E.patch_pages(work, state["pages"])
    E.normalize_zip(work)                                   # cap waktu ZIP seragam -> hasil deterministik
    shutil.copy(work, out_path)
    texts = para_texts(out_path)
    for d in defects:
        for loc in d["locations"]:
            key = (loc["after"] or "")[:40]
            loc["idx_final"] = next((i for i, t in enumerate(texts) if key and t.startswith(key)), None)
    return texts


def changed_paragraphs(base_texts, texts):
    sm = difflib.SequenceMatcher(None, base_texts, texts, autojunk=False)
    return sum(max(i2 - i1, j2 - j1) for tag, i1, i2, j1, j2 in sm.get_opcodes() if tag != "equal")


def partition(rng, ok_by_crit, sizes):
    crits = sorted(ok_by_crit)
    for _ in range(3000):
        rng.shuffle(crits)
        groups, i = [], 0
        for k in sizes:
            groups.append(crits[i:i + k])
            i += k
        if all(frozenset((a, b)) not in CONFLICTS for g in groups for n, a in enumerate(g) for b in g[n + 1:]):
            return groups
    raise RuntimeError("tidak menemukan pembagian kriteria tanpa konflik")


def pick_eff_set(rng, ok_by_crit, n=6):
    crits = sorted(ok_by_crit)
    for _ in range(3000):
        s = rng.sample(crits, min(n, len(crits)))
        if all(frozenset((a, b)) not in CONFLICTS for i, a in enumerate(s) for b in s[i + 1:]):
            return s
    raise RuntimeError("tidak menemukan himpunan efisiensi tanpa konflik")


def process_base(base, out, args, soffice, params):
    base = Path(base)
    prefix = prefix_of(base)
    work = Path(tempfile.mkdtemp(prefix=f"mv_{prefix}_"))
    base_texts = para_texts(base)
    entries, skipped, ok_by_crit = [], [], {}

    def emit(name, vtype, defects, sk, state, work_path):
        path = Path(out) / f"{prefix}-{name}.docx"
        texts = finalize(work_path, path, defects, state)
        try:
            Document(str(path))
            valid = True
        except Exception:
            valid = False
        entries.append({"file": path.name, "type": vtype, "defects": defects, "sha256": sha256(path),
                        "changed_paragraphs": changed_paragraphs(base_texts, texts), "valid_docx": valid,
                        "pages": state.get("pages"), "pages_source": state.get("pages_source")})
        skipped.extend({"variant": path.name, **s} for s in sk)
        return path

    # kontrol
    ctl = Path(out) / f"{prefix}-V00.docx"
    shutil.copy(base, ctl)
    entries.append({"file": ctl.name, "type": "control", "defects": [], "sha256": sha256(ctl),
                    "changed_paragraphs": 0, "valid_docx": True, "pages": None, "pages_source": None})

    # tunggal (std; + ext bila aktif). --only boleh menyebut kode std/ext/benign apa pun.
    only = set(args.only.split(",")) if args.only else None
    use_ext = getattr(args, "ext", False)            # tanpa atribut (pemanggilan programatik lama) = perilaku v1.0
    use_benign = getattr(args, "benign", False)
    pool_ext = getattr(args, "pool_ext", False)
    for code in [c for c, o in sorted(OPS.items(), key=lambda kv: (kv[1].criterion, kv[0]))
                 if o.kind == "std" or (o.kind == "ext" and (use_ext or only))]:
        if only and code not in only:
            continue
        w, d, sk, st = build_variant(base, [code], code, args.seed + f":{prefix}", work, soffice, params)
        if not d:
            skipped.extend({"variant": f"{prefix}-{code}", **s} for s in sk)
            print(f"  - {prefix}-{code}: dilewati ({sk[0]['reason']})")
            continue
        emit(code, "single", d, sk, st, w)
        if OPS[code].kind == "std" or pool_ext:      # operator ext di luar kolam -> varian majemuk/EA-EB lama tak berubah
            ok_by_crit.setdefault(OPS[code].criterion, []).append(code)
    # netral (kontrol negatif): perubahan yang bukan cacat; sistem harus tetap menilai sesuai
    for code in [c for c, o in sorted(OPS.items(), key=lambda kv: (kv[1].criterion, kv[0])) if o.kind == "benign"]:
        if (only and code not in only) or (not only and not use_benign):
            continue
        w, d, sk, st = build_variant(base, [code], code, args.seed + f":{prefix}", work, soffice, params)
        if not d:
            skipped.extend({"variant": f"{prefix}-{code}", **s} for s in sk)
            print(f"  - {prefix}-{code}: dilewati ({sk[0]['reason']})")
            continue
        emit(code, "benign", d, sk, st, w)
        entries[-1]["expected"] = "unchanged"        # kriteria terkait harus berstatus sama dengan kontrol V00
    full = not only

    rng = random.Random(f"{args.seed}:{prefix}:plan")
    if full and not args.no_multi and ok_by_crit:
        sizes = [int(x) for x in args.sizes.split(",")]
        for k, group in zip(sizes, partition(rng, ok_by_crit, sizes)):
            codes = [rng.choice(ok_by_crit[cr]) for cr in group]
            w, d, sk, st = build_variant(base, codes, f"M{k:02d}", args.seed + f":{prefix}", work, soffice, params)
            emit(f"M{k:02d}", "multi", d, sk, st, w)
    if full and not args.no_ref and "R01" in OPS:
        w, d, sk, st = build_variant(base, ["R01"], "R01", args.seed + f":{prefix}", work, soffice, params)
        if d:
            emit("R01", "ref", d, sk, st, w)
        else:
            skipped.extend({"variant": f"{prefix}-R01", **s} for s in sk)
    if full and not args.no_eff and ok_by_crit:
        crits = pick_eff_set(rng, ok_by_crit)
        codes = [rng.choice(ok_by_crit[cr]) for cr in crits]
        for name in ("EA", "EB"):
            w, d, sk, st = build_variant(base, codes, name, args.seed + f":{prefix}", work, soffice, params)
            emit(name, "eff", d, sk, st, w)
    shutil.rmtree(work, ignore_errors=True)
    return {"base": base.name, "prefix": prefix, "sha256": sha256(base), "variants": entries}, skipped


# KELUARAN & SELFCHECK
def write_outputs(out, bases, skipped, args):
    out = Path(out)
    catalog = {c: {"criterion": o.criterion, "description": o.desc, "side_effects": list(o.side), "kind": o.kind}
               for c, o in OPS.items()}
    manifest = {"generator": "make_variants.py", "version": VERSION, "seed": args.seed,
                "created": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "catalog": catalog, "bases": bases}
    (out / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    with open(out / "manifest.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(["file", "base", "type", "defect_code", "criterion", "description", "idx_final", "before", "after",
                    "side_effects", "changed_paragraphs", "sha256"])
        for b in bases:
            for v in b["variants"]:
                rows = v["defects"] or [{"code": "V00", "criterion": "", "description": "kontrol (tanpa cacat)",
                                         "locations": [], "side_effects": []}]
                for d in rows:
                    loc = d["locations"][0] if d["locations"] else {}
                    w.writerow([v["file"], b["base"], v["type"], d["code"], d["criterion"], d["description"],
                                loc.get("idx_final", ""), loc.get("before", ""), loc.get("after", ""),
                                ";".join(f"K{n:02d}" for n in d["side_effects"]), v["changed_paragraphs"], v["sha256"]])
    with open(out / "skipped.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(["variant", "code", "reason"])
        for s in skipped:
            w.writerow([s["variant"], s["code"], s["reason"]])


def _status_runner(rules_path=None):
    """Kembalikan fungsi path -> {id kriteria: status} (M3 + M4, tanpa Crossref)."""
    from checker import m4_citations
    db = m3_rules.load_rules(rules_path)
    eng = m3_rules.RuleEngine(db)
    crit14 = next(c for c in db["kriteria"] if c["modul"] == "M4")

    def run(path):
        pd = m2_parser.parse(str(path))
        res = eng.run(pd, {"jenis": "orisinal"}) + [m4_citations.run(pd, crit14)]
        return {r.id: r.status for r in res}
    return run


def check_bases(files, rules_path=None):
    """Peringatkan bila basis tidak 100% sesuai (basis harus bebas cacat agar pengukuran sah). Tanpa Crossref."""
    run = _status_runner(rules_path)
    for f in files:
        status = run(f)
        bad = {k: v for k, v in status.items() if v != "pass"}
        if bad:
            print(f"  ! BASIS {Path(f).name} belum 100% sesuai: " + ", ".join(f"K{k:02d}={v}" for k, v in sorted(bad.items()))
                  + "  (hasil evaluasi pada kriteria ini tidak sahih)")
        else:
            print(f"  basis {Path(f).name}: {len(status)}/{len(status)} sesuai")


def selfcheck(out, bases, rules_path=None):
    """Jalankan sistem pemeriksa pada hasil (tanpa Crossref). BUKAN evaluasi independen: hanya memeriksa bahwa
    cacat tersisip terbaca, varian netral tidak memicu alarm, dan memperlihatkan perubahan status pada kriteria lain
    (isolasi). Evaluasi menyeluruh per kriteria: tools/run_batch.py."""
    run = _status_runner(rules_path)
    rows = []
    for b in bases:
        base_status = run(Path(out) / f"{b['prefix']}-V00.docx")
        for v in b["variants"]:
            if v["type"] in ("control", "ref"):
                continue
            st = run(Path(out) / v["file"])
            if v["type"] == "benign":
                want = {d["criterion"] for d in v["defects"]}
                for d in v["defects"]:
                    rows.append([v["file"], d["code"], d["criterion"], st.get(d["criterion"]) == base_status[d["criterion"]], "netral"])
                extra = sorted(k for k in st if st[k] != base_status[k] and k not in want)
                if extra:
                    rows.append([v["file"], "EFEK-LAIN", extra, False, "efek-lain"])
                continue
            want = {d["criterion"] for d in v["defects"]}
            side = {n for d in v["defects"] for n in d["side_effects"]}
            for d in v["defects"]:
                rows.append([v["file"], d["code"], d["criterion"], st.get(d["criterion"]) != "pass", "cacat"])
            extra = sorted(k for k in st if st[k] != base_status[k] and k not in want and k not in side)
            if extra:
                rows.append([v["file"], "EFEK-LAIN", extra, False, "efek-lain"])
    with open(Path(out) / "selfcheck.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(["file", "code", "criterion", "terbaca", "jenis"])      # netral: terbaca=True berarti TIDAK ada alarm palsu
        w.writerows(rows)
    det = [r for r in rows if r[4] == "cacat"]
    neu = [r for r in rows if r[4] == "netral"]
    print(f"\nSelfcheck: {sum(r[3] for r in det)}/{len(det)} cacat terbaca oleh sistem")
    if neu:
        print(f"Selfcheck: {sum(r[3] for r in neu)}/{len(neu)} varian netral tanpa alarm palsu")
    for r in rows:
        if r[4] == "efek-lain":
            print(f"  ! {r[0]}: kriteria lain ikut berubah status: {['K%02d' % k for k in r[2]]}")
        elif not r[3] and r[4] == "cacat":
            print(f"  ! {r[0]}: {r[1]} TIDAK terbaca (operator kurang kuat atau celah sistem; periksa manual)")
        elif not r[3]:
            print(f"  ! {r[0]}: {r[1]} memicu ALARM PALSU (sistem salah menandai perubahan netral)")


def main(argv=None):
    ap = argparse.ArgumentParser(description="Pembangkit varian naskah (controlled error injection)")
    ap.add_argument("bases", nargs="+", help="naskah dasar bebas cacat (.docx), boleh pola glob")
    ap.add_argument("--out", default="varian", help="folder keluaran")
    ap.add_argument("--seed", default="42", help="seed (teks atau angka)")
    ap.add_argument("--only", help="hanya kode tunggal ini, mis. K02a,K08b (menonaktifkan multi/ref/eff)")
    ap.add_argument("--sizes", default="3,6,8", help="jumlah cacat varian majemuk (jumlahnya = 17 kriteria)")
    ap.add_argument("--no-multi", action="store_true")
    ap.add_argument("--no-ref", action="store_true")
    ap.add_argument("--no-eff", action="store_true")
    ap.add_argument("--soffice", help="path LibreOffice (soffice) untuk mengukur jumlah halaman")
    ap.add_argument("--rules", help="rules.json alternatif (untuk parameter, mis. istilah asing di K13)")
    ap.add_argument("--selfcheck", action="store_true", help="jalankan sistem pemeriksa pada hasil (sanity check)")
    ap.add_argument("--no-ext", dest="ext", action="store_false",
                    help="tanpa operator tambahan (kind=ext): hanya operator standar")
    ap.add_argument("--no-benign", dest="benign", action="store_false", help="tanpa varian netral (N13a/b/c, N15a)")
    ap.add_argument("--pool-ext", action="store_true",
                    help="masukkan operator tambahan ke kolam varian majemuk/EA-EB (MENGUBAH M03/M06/M08/EA/EB)")
    ap.add_argument("--no-check-base", dest="check_base", action="store_false", help="lewati pengecekan basis 17/17")
    ap.set_defaults(ext=True, benign=True, check_base=True)
    args = ap.parse_args(argv)

    files = []
    for pat in args.bases:
        files += sorted(glob.glob(pat)) or [pat]
    missing = [f for f in files if not Path(f).is_file()]
    if missing:
        ap.error(f"berkas tidak ditemukan: {missing}")
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    params = {c["id"]: c["params"] for c in m3_rules.load_rules(args.rules)["kriteria"]}

    if args.check_base:
        print("Pengecekan basis (tanpa Crossref):")
        check_bases(files, args.rules)
        print()
    bases, skipped = [], []
    for f in files:
        print(f"Basis: {f}")
        b, sk = process_base(f, out, args, args.soffice, params)
        bases.append(b)
        skipped += sk
        print(f"  -> {len(b['variants'])} berkas, {len(sk)} operator dilewati")
    write_outputs(out, bases, skipped, args)
    print(f"\nSelesai: {sum(len(b['variants']) for b in bases)} varian di {out.resolve()} (manifest.json, manifest.csv, skipped.csv)")
    if args.selfcheck:
        selfcheck(out, bases, args.rules)
    return 0


if __name__ == "__main__":
    sys.exit(main())