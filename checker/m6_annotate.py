"""M6 - Anotasi Komentar: menempatkan temuan sebagai komentar Word pada paragraf terkait.

Dokumen asli tidak diubah; hasilnya disimpan sebagai salinan berkomentar.

Aturan penempatan komentar:
  1. Temuan yang punya lokasi (para_index) dipasang pada paragraf itu. Beberapa temuan pada satu paragraf
     digabung menjadi satu komentar (satu baris per temuan, urut dari yang paling berat).
  2. Temuan tanpa lokasi dipasang pada paragraf tujuan menurut jenis pemeriksanya (lihat `default_anchors`),
     dan tiap kriteria mendapat komentar sendiri supaya tidak bercampur dengan kriteria lain di paragraf yang sama.
  3. Header/footer tidak bisa diberi komentar di Word, jadi komentarnya diletakkan di awal naskah dengan catatan.
  4. Paragraf kosong tidak punya teks; komentarnya dipindah ke paragraf bertulisan terdekat.
"""
import copy
from collections import OrderedDict

from docx import Document

from .m2_parser import iter_paragraphs

AUTHOR, INITIALS = "Pemeriksa Naskah", "PN"
LABEL = {"error": "KESALAHAN", "warning": "PERINGATAN", "info": "SARAN"}
SEVERITY_RANK = {"error": 0, "warning": 1, "info": 2}
HEADER_FOOTER_NOTE = ("Catatan: Word tidak mendukung komentar di header/footer, jadi komentar ini diletakkan di awal "
                      "naskah. Periksa header/footer lewat Insert > Header/Footer.")


def _tetangga_bertulisan(pmap, idx, jarak=3):
    """Paragraf terdekat yang punya teks: cari ke atas dulu, lalu ke bawah. Mengembalikan (idx, arah)."""
    for arah in (-1, 1):
        for step in range(1, jarak + 1):
            neighbour = pmap.get(idx + arah * step)
            if neighbour is not None and neighbour.runs:
                return idx + arah * step, arah
    return None, 0


def default_anchors(parsed):
    """Paragraf tujuan temuan tanpa lokasi, menurut nama pemeriksa pada rules.json.
    Pemeriksa yang tidak terdaftar memakai judul naskah."""
    text_idxs = [para.idx for para in parsed.paras if para.text]
    first_text = text_idxs[0] if text_idxs else None
    last_text = text_idxs[-1] if text_idxs else None
    title = parsed.title.idx if parsed.title else first_text
    references_heading = next((heading.idx for heading in parsed.headings
                               if heading.section == "referensi" and heading.level == 1), None)
    table = parsed.article_table
    table_first = None
    if table is not None:
        table_first = next((cell["idxs"][0] for cell in table["cells"] if cell["idxs"]), None)
    return {
        "document_setup": first_text,          # kertas, margin: pengaturan berlaku untuk seluruh naskah
        "hf_region": first_text,               # header/footer tidak bisa diberi komentar di Word
        "article_table": table_first if table_first is not None else title,
        "citations": references_heading if references_heading is not None else last_text,
    }, title


def annotate(src_path, dst_path, results, parsed):
    doc = Document(src_path)
    pmap = {idx: para for idx, para, _ in iter_paragraphs(doc)}
    anchors, fallback = default_anchors(parsed)

    # kunci kelompok: (paragraf, None) untuk temuan berlokasi; (paragraf, id kriteria) untuk temuan tanpa lokasi
    grouped = OrderedDict()
    for result in results:
        for finding in result.findings:
            if not finding.comment:
                continue
            if finding.para_index in pmap:
                key = (finding.para_index, None)
            else:
                target = anchors.get(result.check, fallback)
                key = (target if target in pmap else fallback, result.id)
            grouped.setdefault(key, []).append((result, finding, key[1] is not None))

    placed, skipped = 0, []
    merged = OrderedDict()
    for (idx, owner), items in grouped.items():
        paragraph = pmap.get(idx)
        if paragraph is not None and not paragraph.runs:
            alt, direction = _tetangga_bertulisan(pmap, idx)
            if alt is not None:
                prefix = "Setelah paragraf ini: " if direction < 0 else "Sebelum paragraf ini: "
                for result, finding, is_general in items:
                    finding = copy.copy(finding)
                    finding.message = prefix + finding.message
                    merged.setdefault((alt, owner), []).append((result, finding, is_general))
                continue
        merged.setdefault((idx, owner), []).extend(items)

    for (idx, owner), items in merged.items():
        paragraph = pmap.get(idx)
        runs = paragraph.runs if paragraph is not None else []
        if not runs:
            skipped += [finding for _, finding, _ in items]
            continue
        items.sort(key=lambda item: (SEVERITY_RANK[item[1].severity], item[0].id))
        lines = []
        if owner is not None and items[0][0].check == "hf_region":
            lines.append(HEADER_FOOTER_NOTE)
        for result, finding, is_general in items:
            tag = "[Umum] " if is_general and result.check != "hf_region" else ""
            line = f"{tag}[{result.code}] {LABEL[finding.severity]}: {finding.message}"
            if finding.suggestion:
                line += f" Saran: {finding.suggestion}"
            lines.append(line)
        comment = doc.add_comment(runs=[runs[0], runs[-1]], text=lines[0], author=AUTHOR, initials=INITIALS)
        for extra in lines[1:]:
            comment.add_paragraph(extra)
        placed += 1
    doc.save(dst_path)
    return {"comments": placed, "unplaced": len(skipped)}