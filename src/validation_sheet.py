"""
Counselor validation sheet: stratified random sample per label (by self-label), no labels shown.

    python src/lembar_validasi.py                         # first sheet + answer key
    python src/lembar_validasi.py lembar_konselor_2.xlsx  # blank sheet, same sample, key not overwritten

Output in data/annotated/validasi/:
    lembar_konselor.xlsx   sent to counselor (number and text only, shuffled; Indonesian label dropdown)
    kunci_konselor.csv     DO NOT send: text_id, self_label, and set (example / test)

Set "contoh" is used for LLM prompt examples, set "uji" for measuring agreement. No overlap.
"""

import csv
import random
import sys
import re
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

from trial_annotation_llm import LABELS, ROOT, SEED, SYSTEM_PROMPT, load_rows

N_CONTOH, N_UJI = 5, 25  # per label (example / test)
OUT = ROOT / "data/annotated/validasi"
TIDAK_BISA = "tidak bisa dinilai"


def unique_texts(rows):
    """One row per text; exact duplicates with conflicting self-labels are dropped."""
    groups = defaultdict(list)
    for row in rows:
        text = row["raw_text"].lower()
        groups[re.sub(r"[\W_]+", "", text) or text].append(row)
    return [g[0] for g in groups.values() if len({r["self_label"] for r in g}) == 1]


def sample(rows):
    rng = random.Random(SEED)
    picked = []
    for label in LABELS:
        pool = [r for r in unique_texts(rows) if r["self_label"] == label]
        for i, row in enumerate(rng.sample(pool, N_CONTOH + N_UJI)):
            picked.append({**row, "set": "contoh" if i < N_CONTOH else "uji"})
    rng.shuffle(picked)
    return picked


def style(sheet, widths):
    for letter, width in widths.items():
        sheet.column_dimensions[letter].width = width
    for row in sheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")


def header(sheet, row=1):
    for cell in sheet[row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="E2E8F0")


# label code -> (display name in dropdown, short definition, example text, contrast with similar label)
TAMPIL = {
    "frustration": ("Frustrasi", "Ada hambatan atau kegagalan, DAN penulis kesal, lelah, atau ingin menyerah.",
                    "udah 5x dicoba masih error juga, nyerah deh", "Tidak paham tanpa kesal = Bingung. Kesal atau menyerah = Frustrasi."),
    "anxiety": ("Cemas", "Khawatir atau takut pada sesuatu yang BELUM terjadi (nilai, ujian, presentasi, tenggat).",
              "besok kuis, takut banget blank", "Masalah yang sedang terjadi dan bikin kesal = Frustrasi. Takut akan akibatnya = Cemas."),
    "confusion": ("Bingung", "Tidak memahami materi, penjelasan, atau instruksi, tanpa kekesalan yang dominan.",
                  "maksud langkah ketiga itu apa ya, aku gagal paham", "\"aku nggak bingung\" bukan Bingung. Negasi dibaca apa adanya."),
    "curiosity": ("Penasaran", "Ingin tahu lebih jauh atau ingin mencoba, ada penanda minat tertulis.",
                  "penasaran, kalau datanya sejuta masih kuat ga? pengen coba", "Bertanya hanya demi jawaban = Netral. Bertanya karena tertarik = Penasaran."),
    "enjoyment": ("Senang", "Senang atau menikmati aktivitas yang sedang atau baru dijalani (seru, asyik, lucu).",
                  "wkwk seru juga belajar pake tebak-tebakan, lagi dong", "Hanya berterima kasih atau lega karena hasilnya = Netral."),
    "boredom": ("Bosan", "Bosan, jenuh, monoton, kurang tertantang, atau mengantuk karena aktivitasnya membosankan.",
              "soalnya gini-gini mulu, jenuh", "Capek karena gagal terus = Frustrasi. Capek karena membosankan = Bosan."),
    "neutral": ("Netral", "Pertanyaan, perintah, sapaan, atau pernyataan biasa tanpa bukti emosi di atas. Juga untuk sedih, lega, bangga.",
                "jelasin perbedaan stack sama queue", "Bentuk kalimat tanya saja tidak cukup untuk Penasaran."),
}
NAMA = {kode: v[0] for kode, v in TAMPIL.items()}
KODE = {v[0]: kode for kode, v in TAMPIL.items()}
OPSI_UTAMA = [NAMA[k] for k in LABELS] + [TIDAK_BISA]
OPSI_KEDUA = [NAMA[k] for k in LABELS]
BIRU = PatternFill("solid", fgColor="DBEAFE")
KUNING = PatternFill("solid", fgColor="FEF9C3")


def guide(sheet):
    """Short instructions and label table. Definitions mirror the LLM prompt for consistency."""
    sheet.append(["CARA MENGISI (sekitar 1-2 menit untuk 5 teks)"])
    sheet["A1"].font = Font(bold=True, size=14)
    steps = [
        "1. Buka sheet \"Profil validator\", isi data singkat.",
        "2. Buka sheet \"Lembar\". Baca teks di kolom B. Itu pesan mahasiswa kepada asisten AI saat belajar.",
        "3. Klik sel kolom C (Label), klik tanda panah, lalu pilih SATU emosi yang paling terasa dari teks tersebut.",
        "4. Bila ada emosi kedua yang sama kuat, pilih di kolom D (boleh dikosongkan). Kolom E untuk catatan (boleh kosong).",
        f"5. Bila teks tidak bisa dipahami, pilih \"{TIDAK_BISA}\". Teks pendek tetap dinilai.",
        "6. Nilai tiap teks sendiri-sendiri, berdasarkan apa yang tertulis saja. Jangan menebak konteks yang tidak ada.",
        "7. Mohon diisi sendiri, tanpa bantuan AI. Tidak ada jawaban benar atau salah; yang dicari adalah penilaian Anda.",
    ]
    for line in steps:
        sheet.append([line])
    sheet.append([])
    sheet.append(["Label", "Arti", "Contoh teks", "Bedanya dengan label yang mirip"])
    head = sheet.max_row
    for kode in LABELS:
        nama, arti, contoh, beda = TAMPIL[kode]
        sheet.append([nama, arti, f"\"{contoh}\"", beda])
    sheet.append([])
    sheet.append(["Bila dua emosi sama kuat, pilih yang paling dominan. Bila tetap sama kuat, utamakan urutan: "
                  "Frustrasi, Cemas, Bingung, Penasaran, Senang, Bosan, dan tulis yang satunya di kolom Emosi kedua."])
    for cell in sheet[head]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="E2E8F0")
    for row in sheet.iter_rows(min_row=head + 1, max_row=head + len(LABELS)):
        row[0].font = Font(bold=True)
    for row in range(2, 9):
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    last = sheet.max_row
    sheet.merge_cells(start_row=last, start_column=1, end_row=last, end_column=4)
    style(sheet, {"A": 16, "B": 55, "C": 45, "D": 50})
    sheet.row_dimensions[1].height = 24
    for row in list(range(2, 9)) + [last]:
        sheet.row_dimensions[row].height = 32


def main():
    nama = sys.argv[1] if len(sys.argv) > 1 else "lembar_konselor.xlsx"  # alternate name: blank sheet for next validator
    sheet_path, key_path = OUT / nama, OUT / "kunci_konselor.csv"
    if sheet_path.exists():
        raise SystemExit(f"{sheet_path} already exists; not overwritten to preserve existing entries.")
    picked = sample(load_rows())
    OUT.mkdir(parents=True, exist_ok=True)

    book = Workbook()
    first = book.active
    first.title = "Petunjuk"
    guide(first)

    profile = book.create_sheet("Profil validator")
    profile.append(["Isian", "Jawaban"])
    for item in ["Nama", "Pendidikan terakhir dan jurusan", "Pekerjaan / jabatan",
                 "Lama pengalaman konseling (tahun)", "Tanggal pengisian",
                 "Bersedia nama dicantumkan di artikel? (ya/tidak)"]:
        profile.append([item, ""])
    style(profile, {"A": 48, "B": 55})
    header(profile)

    daftar = book.create_sheet("Daftar")  # dropdown source
    daftar.append(["Pilihan Label", "Pilihan Emosi kedua"])
    for n, nama in enumerate(OPSI_UTAMA):
        daftar.append([nama, OPSI_KEDUA[n] if n < len(OPSI_KEDUA) else None])
    daftar.sheet_state = "hidden"

    work = book.create_sheet("Lembar")
    work.append(["No", "Teks dari mahasiswa", "Label (pilih dari daftar)", "Emosi kedua (boleh kosong)", "Catatan (boleh kosong)"])
    for number, row in enumerate(picked, 1):
        work.append([number, row["raw_text"], "", "", ""])
        work.cell(work.max_row, 2).data_type = "s"  # prevent text starting with "=" from being read as formula
        for col in (3, 4):
            work.cell(work.max_row, col).fill = KUNING if col == 3 else BIRU
    style(work, {"A": 6, "B": 80, "C": 26, "D": 24, "E": 30})
    header(work)
    work.row_dimensions[1].height = 32
    work.freeze_panes = "C2"
    last = len(picked) + 1
    for column, source, n in (("C", "A", len(OPSI_UTAMA)), ("D", "B", len(OPSI_KEDUA))):
        choice = DataValidation(type="list", formula1=f"=Daftar!${source}$2:${source}${n + 1}", allow_blank=True,
                                showErrorMessage=True, errorTitle="Pilih dari daftar",
                                error="Mohon pilih salah satu dari daftar yang tersedia.",
                                showInputMessage=True, promptTitle="Pilih emosi",
                                prompt="Klik panah di sel ini, lalu pilih satu.")
        work.add_data_validation(choice)
        choice.add(f"{column}2:{column}{last}")
    book.move_sheet("Lembar", offset=-1)  # order: Petunjuk, Profil, Lembar, Daftar (hidden)
    book.save(sheet_path)

    if len(sys.argv) > 1:  # same sample (fixed seed), existing key not overwritten
        print(f"Blank sheet: {sheet_path}")
        return
    with open(key_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["no", "text_id", "set", "self_label"])
        for number, row in enumerate(picked, 1):
            writer.writerow([number, row["text_id"], row["set"], row["self_label"]])
    print(f"{len(picked)} texts ({N_CONTOH} example + {N_UJI} test per label): {sheet_path}")


if __name__ == "__main__":
    main()
