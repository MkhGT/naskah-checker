"""cek_lokasi_komentar.py - mengukur ketepatan LETAK KOMENTAR Word pada dokumen berkomentar.

Berbeda dengan metrik lokasi di run_batch.py (yang membandingkan para_index pada laporan JSON), skrip ini membuka
dokumen berkomentar hasil M6 dan membaca di paragraf mana komentar benar-benar menempel (commentRangeStart pada
word/document.xml), lalu membandingkannya dengan kunci jawaban (manifest.json dari make_variants.py).

Alur:
    1.  python tools/make_variants.py "naskah/*-Base.docx" --out varian
    2.  python tools/run_batch.py varian --simpan-berkomentar          # menghasilkan varian/hasil_evaluasi/berkomentar/
    3.  python tools/cek_lokasi_komentar.py varian

Kategori hasil per cacat yang disisipkan (kriteria cacat = kriteria komentar yang diperiksa):
    tepat                 ada komentar kriteria itu yang menempel di paragraf target cacat
    dekat                 tidak ada yang tepat, tetapi ada yang berjarak paling jauh --toleransi paragraf dari target
                          (mis. komentar dipindah dari paragraf kosong ke paragraf bertulisan terdekat)
    meleset               ada komentar kriteria itu, tetapi semuanya jauh dari target
    tidak ada komentar    cacat terdeteksi sistem tetapi tidak ada komentarnya (mis. komentar gagal ditempatkan)
    tidak terdeteksi      sistem tidak mendeteksi cacat (tidak masuk penyebut metrik lokasi)
    sesuai kebijakan      cacat tanpa paragraf target (header/footer, kertas, margin, jumlah halaman): komentar ada
                          di paragraf tujuan bawaan M6 (awal naskah untuk header/footer, kertas, margin; akhir naskah
                          untuk jumlah halaman)
    tidak sesuai kebijakan  komentar ada, tetapi bukan di paragraf tujuan bawaan
    tanpa target          cacat tanpa paragraf target dan tanpa kebijakan penempatan; hanya dicatat ada/tidaknya komentar

Keluaran (folder --out, bawaan <hasil>/lokasi_komentar):
    lokasi_komentar_detail.csv       satu baris per cacat
    lokasi_komentar_ringkasan.csv    ringkasan per kriteria
    komentar_lain.csv                komentar pada kriteria yang tidak disisipi cacat (termasuk kontrol V00 dan netral)
    lokasi_komentar_laporan.md       tabel siap tempel ke Bab 4

Metrik per kriteria:
    persen_tepat           tepat / (tepat + dekat + meleset + tidak ada komentar)
    persen_tepat_atau_dekat
    presisi_komentar       komentar kriteria itu yang menempel di target / semua komentar kriteria itu pada varian bercacat
    persen_sesuai_kebijakan  untuk cacat tanpa paragraf target
"""
import argparse
import csv
import json
import re
import sys
import zipfile
from collections import defaultdict
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

from docx import Document                             # noqa: E402
from docx.oxml.ns import qn                           # noqa: E402
from lxml import etree                                # noqa: E402

from checker import m2_parser                         # noqa: E402

VERSION = "1.0"
WORD_NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
TAG_PATTERN = re.compile(r"\[K(\d{2})\]\s*(KESALAHAN|PERINGATAN|SARAN):\s*(.*)", re.S)
LOCATION_CATEGORIES = ("tepat", "dekat", "meleset", "tidak ada komentar")


def paragraph_text(paragraph_element):
    return "".join(node.text or "" for node in paragraph_element.iter(qn("w:t"))).strip()


def read_comment_texts(path):
    """{id komentar: [baris teks]} dari word/comments.xml (kosong bila dokumen tanpa komentar)."""
    with zipfile.ZipFile(path) as archive:
        if "word/comments.xml" not in archive.namelist():
            return {}
        root = etree.fromstring(archive.read("word/comments.xml"))
    comments = {}
    for comment in root.findall("w:comment", WORD_NS):
        lines = ["".join(node.text or "" for node in paragraph.iter(qn("w:t")))
                 for paragraph in comment.findall("w:p", WORD_NS)]
        comments[comment.get(qn("w:id"))] = lines
    return comments


def read_comment_items(path):
    """Daftar komentar bertag kriteria: {kriteria, idx paragraf jangkar, tingkat, pesan}. Juga idx teks pertama/terakhir."""
    comment_texts = read_comment_texts(path)
    document = Document(str(path))
    items, first_text, last_text = [], None, None
    for idx, paragraph, _ in m2_parser.iter_paragraphs(document):
        if paragraph_text(paragraph._p):
            first_text = idx if first_text is None else first_text
            last_text = idx
        for start in paragraph._p.findall(qn("w:commentRangeStart")):
            for line in comment_texts.get(start.get(qn("w:id")), []):
                match = TAG_PATTERN.match(line.strip())
                if match:
                    items.append({"kriteria": int(match.group(1)), "idx": idx, "tingkat": match.group(2),
                                  "pesan": match.group(3).strip()})
    return items, first_text, last_text


def placement_policy(defect):
    """Tujuan bawaan M6 untuk cacat tanpa paragraf target: 'first' | 'last' | None."""
    code, criterion = defect["code"], defect["criterion"]
    if code in ("K01a", "K01b", "K01c", "K01d"):
        return "first"
    if code in ("K01g", "K01h"):
        return "last"
    if 2 <= criterion <= 7:
        return "first"
    return None


def detected_in_report(report_path, criterion):
    """True/False menurut laporan JSON (temuan non-Crossref); None bila laporan tidak tersedia."""
    if not report_path.is_file():
        return None
    report = json.loads(report_path.read_text(encoding="utf-8"))
    for item in report["kriteria"]:
        if item["id"] == criterion:
            severities = {finding["severity"] for finding in item["findings"] if finding.get("source") != "M5"}
            return bool(severities & {"error", "warning"})
    return None


def classify(defect, items, first_text, last_text, tolerance, detected):
    criterion = defect["criterion"]
    own = [item for item in items if item["kriteria"] == criterion]
    targets = [loc["idx_final"] for loc in defect.get("locations", []) if loc.get("idx_final") is not None]
    if detected is False and not own:
        return "tidak terdeteksi", own, targets
    if targets:
        if not own:
            return "tidak ada komentar", own, targets
        positions = [item["idx"] for item in own]
        if any(position in targets for position in positions):
            return "tepat", own, targets
        if any(abs(position - target) <= tolerance for position in positions for target in targets):
            return "dekat", own, targets
        return "meleset", own, targets
    policy = placement_policy(defect)
    if not own:
        return ("tidak terdeteksi" if detected is False else "tidak ada komentar"), own, targets
    if policy is None:
        return "tanpa target", own, targets
    expected = first_text if policy == "first" else last_text
    ok = any(item["idx"] == expected for item in own)
    return ("sesuai kebijakan" if ok else "tidak sesuai kebijakan"), own, targets


def percent(part, whole):
    return f"{100 * part / whole:.1f}" if whole else ""


def main():
    parser = argparse.ArgumentParser(description="Ukur ketepatan letak komentar Word pada dokumen berkomentar")
    parser.add_argument("folder", help="folder varian (berisi manifest.json) keluaran make_variants.py")
    parser.add_argument("--hasil", help="folder hasil run_batch.py (bawaan: <folder>/hasil_evaluasi)")
    parser.add_argument("--manifest", help="manifest.json (bawaan: <folder>/manifest.json)")
    parser.add_argument("--berkomentar", help="folder docx berkomentar (bawaan: <hasil>/berkomentar)")
    parser.add_argument("--toleransi", type=int, default=3, help="jarak paragraf maksimal untuk kategori 'dekat'")
    parser.add_argument("--out", help="folder keluaran (bawaan: <hasil>/lokasi_komentar)")
    args = parser.parse_args()

    folder = Path(args.folder)
    result_dir = Path(args.hasil) if args.hasil else folder / "hasil_evaluasi"
    manifest_path = Path(args.manifest) if args.manifest else folder / "manifest.json"
    annotated_dir = Path(args.berkomentar) if args.berkomentar else result_dir / "berkomentar"
    out_dir = Path(args.out) if args.out else result_dir / "lokasi_komentar"
    if not manifest_path.is_file():
        parser.error(f"manifest tidak ditemukan: {manifest_path}")
    if not annotated_dir.is_dir():
        parser.error(f"folder dokumen berkomentar tidak ditemukan: {annotated_dir} "
                     f"(jalankan run_batch.py dengan --simpan-berkomentar)")
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))

    detail_rows, other_rows = [], []
    totals = defaultdict(lambda: defaultdict(int))
    for base in manifest.get("bases", []):
        for variant in base["variants"]:
            document_path = annotated_dir / variant["file"]
            if not document_path.is_file():
                print(f"  ! {variant['file']}: dokumen berkomentar tidak ada, dilewati")
                continue
            items, first_text, last_text = read_comment_items(document_path)
            report_path = result_dir / "laporan" / (Path(variant["file"]).stem + ".json")
            is_neutral = variant["type"] == "benign"        # varian netral: semua komentar dianggap komentar palsu
            injected = set() if is_neutral else {defect["criterion"] for defect in variant["defects"]}
            side_effects = set() if is_neutral else {number for defect in variant["defects"]
                                                     for number in defect.get("side_effects", [])}
            for defect in variant["defects"]:
                if variant["type"] == "benign":
                    continue
                detected = detected_in_report(report_path, defect["criterion"])
                category, own, targets = classify(defect, items, first_text, last_text, args.toleransi, detected)
                on_target = sum(1 for item in own if item["idx"] in targets)
                criterion_code = f"K{defect['criterion']:02d}"
                totals[criterion_code][category] += 1
                totals[criterion_code]["cacat"] += 1
                totals[criterion_code]["komentar"] += len(own)
                totals[criterion_code]["komentar_di_target"] += on_target
                detail_rows.append({
                    "file": variant["file"], "basis": base["prefix"], "tipe": variant["type"], "kode": defect["code"],
                    "kriteria": criterion_code, "kategori": category,
                    "target_idx": ",".join(str(target) for target in targets),
                    "komentar_idx": ",".join(str(item["idx"]) for item in own),
                    "n_komentar": len(own), "n_di_target": on_target,
                    "pesan": own[0]["pesan"][:160] if own else ""})
            for item in items:
                if item["kriteria"] not in injected and item["kriteria"] not in side_effects:
                    other_rows.append({"file": variant["file"], "tipe": variant["type"],
                                       "kriteria": f"K{item['kriteria']:02d}", "idx": item["idx"],
                                       "tingkat": item["tingkat"], "pesan": item["pesan"][:160]})

    out_dir.mkdir(parents=True, exist_ok=True)
    detail_columns = ["file", "basis", "tipe", "kode", "kriteria", "kategori", "target_idx", "komentar_idx",
                      "n_komentar", "n_di_target", "pesan"]
    with open(out_dir / "lokasi_komentar_detail.csv", "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=detail_columns)
        writer.writeheader()
        writer.writerows(detail_rows)
    with open(out_dir / "komentar_lain.csv", "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=["file", "tipe", "kriteria", "idx", "tingkat", "pesan"])
        writer.writeheader()
        writer.writerows(other_rows)

    summary_columns = ["kriteria", "cacat", "tepat", "dekat", "meleset", "tidak_ada_komentar", "tidak_terdeteksi",
                       "sesuai_kebijakan", "tidak_sesuai_kebijakan", "tanpa_target", "persen_tepat",
                       "persen_tepat_atau_dekat", "presisi_komentar", "persen_sesuai_kebijakan"]
    summary_rows = []
    for criterion_code in sorted(totals):
        counts = totals[criterion_code]
        located = sum(counts[name] for name in LOCATION_CATEGORIES)
        policy = counts["sesuai kebijakan"] + counts["tidak sesuai kebijakan"]
        summary_rows.append([
            criterion_code, counts["cacat"], counts["tepat"], counts["dekat"], counts["meleset"],
            counts["tidak ada komentar"], counts["tidak terdeteksi"], counts["sesuai kebijakan"],
            counts["tidak sesuai kebijakan"], counts["tanpa target"],
            percent(counts["tepat"], located), percent(counts["tepat"] + counts["dekat"], located),
            percent(counts["komentar_di_target"], counts["komentar"]), percent(counts["sesuai kebijakan"], policy)])
    with open(out_dir / "lokasi_komentar_ringkasan.csv", "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(summary_columns)
        writer.writerows(summary_rows)

    all_counts = defaultdict(int)
    for counts in totals.values():
        for name, value in counts.items():
            all_counts[name] += value
    located_all = sum(all_counts[name] for name in LOCATION_CATEGORIES)
    lines = ["# Ketepatan letak komentar", "",
             f"cek_lokasi_komentar.py v{VERSION}; toleransi 'dekat' = {args.toleransi} paragraf; "
             f"sumber: {annotated_dir}.", "",
             "| Kriteria | Cacat | Tepat | Dekat | Meleset | Tanpa komentar | Tak terdeteksi | Sesuai kebijakan "
             "| Tidak sesuai kebijakan | % tepat | % tepat/dekat | Presisi |",
             "|---|---|---|---|---|---|---|---|---|---|---|---|"]
    for row in summary_rows:
        lines.append(f"| {row[0]} | {row[1]} | {row[2]} | {row[3]} | {row[4]} | {row[5]} | {row[6]} | {row[7]} "
                     f"| {row[8]} | {row[10] or '-'} | {row[11] or '-'} | {row[12] or '-'} |")
    lines += ["", f"Keseluruhan (cacat dengan paragraf target): tepat {all_counts['tepat']} dari {located_all} "
              f"({percent(all_counts['tepat'], located_all) or '-'}%), tepat atau dekat "
              f"{all_counts['tepat'] + all_counts['dekat']} ({percent(all_counts['tepat'] + all_counts['dekat'], located_all) or '-'}%).",
              f"Komentar pada kriteria yang tidak disisipi cacat: {len(other_rows)} (lihat komentar_lain.csv).", ""]
    (out_dir / "lokasi_komentar_laporan.md").write_text("\n".join(lines), encoding="utf-8")

    print(f"{len(detail_rows)} cacat dinilai; tepat {all_counts['tepat']}/{located_all} "
          f"({percent(all_counts['tepat'], located_all) or '-'}%); komentar pada kriteria lain: {len(other_rows)}")
    print(f"Hasil di {out_dir}/")


if __name__ == "__main__":
    main()