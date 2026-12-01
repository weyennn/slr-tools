# SLR Toolkit (Unified Auditable SLR Pipeline)

Satu skrip CLI umum (`slr_pipeline.py`) yang menggabungkan alur kerja SLR teraudit dari seluruh proyek SLR sebelumnya ke dalam 7 tahap berantai berbasis PRISMA 2020.

## Alur Kerja (7 Tahap)

```text
1. init      -> Buat folder standar (00..12, _private_internal, 99_archive) + slr_config.yaml
2. ingest    -> Baca raw export (.ris/.csv/.tsv/.bib) secara immutable -> canonical ID + dedup
3. triage    -> Buat OFFICIAL_SCREENING_REGISTER.xlsx untuk manusia (+ opsi AI triage privat)
4. retrieve  -> Cek/unduh OA legal + validasi %PDF-/judul/SHA-256 + HTML checklist manual
5. qc        -> Audit kesepakatan berpasangan (Cohen's kappa), cek Crossref, kunci korpus
6. prisma    -> Hitung PRISMA 2020 resmi -> ledger MD, diagram PNG, DOCX checklist, Excel, HTML
7. package   -> Rakit paket publik bersih + pindai kebocoran AI/path/PDF + SHA-256 manifest
```

## Prasyarat

Gunakan interpreter Python yang sudah memiliki dependensi lengkap di Mac ini:

```bash
/usr/local/bin/python3 --version
```

Dependensi yang dipakai: `PyYAML`, `openpyxl`, `python-docx`, `matplotlib`, `PyMuPDF` (`fitz`), `requests`, `aiohttp`.

## Pemakaian Cepat (Copy-Paste)

Ganti `~/Documents/proyek-slr-baru` dengan folder proyek Anda:

```bash
# 1. Inisialisasi proyek baru
/usr/local/bin/python3 ~/Documents/slr-toolkit/slr_pipeline.py init \
  -p ~/Documents/proyek-slr-baru \
  --title "Judul Systematic Literature Review Anda" \
  --prefix SLR

# Edit ~/Documents/proyek-slr-baru/slr_config.yaml sesuai RQ dan kriteria protokol.
# Lalu taruh file ekspor mentah (.ris / .csv Scopus / WoS / .bib) di 02_raw_exports/

# 2. Ingest & deduplikasi (DOI -> judul ternormalisasi)
/usr/local/bin/python3 ~/Documents/slr-toolkit/slr_pipeline.py ingest \
  -p ~/Documents/proyek-slr-baru

# 3. Buat register screening manusia (opsional: --dry-run atau --run-ai ke _private_internal/)
/usr/local/bin/python3 ~/Documents/slr-toolkit/slr_pipeline.py triage \
  -p ~/Documents/proyek-slr-baru --dry-run

# (Opsional) Jalankan AI prescreening privat via 9Router/OpenAI-compatible:
# export SLR_API_KEY="..."   # bila endpoint membutuhkan key
/usr/local/bin/python3 ~/Documents/slr-toolkit/slr_pipeline.py triage \
  -p ~/Documents/proyek-slr-baru --run-ai --limit 10

# Isi keputusan manusia di 04_title_abstract_screening/OFFICIAL_SCREENING_REGISTER.xlsx

# 4. Retrieval full-text (cek OA legal + validasi PDF + buat HTML checklist manual)
/usr/local/bin/python3 ~/Documents/slr-toolkit/slr_pipeline.py retrieve \
  -p ~/Documents/proyek-slr-baru --fetch-oa --verify-pdfs

# Setelah menambah PDF manual ke 05_full_text_retrieval/pdfs/ (format nama: SLR-0001_judul.pdf):
/usr/local/bin/python3 ~/Documents/slr-toolkit/slr_pipeline.py retrieve \
  -p ~/Documents/proyek-slr-baru --verify-pdfs

# Isi keputusan kelayakan naskah penuh di 06_full_text_eligibility/FINAL_ELIGIBILITY_REGISTER.xlsx

# 5. QC berpasangan (kappa), cek Crossref, dan kunci korpus final + buat workbook ekstraksi
/usr/local/bin/python3 ~/Documents/slr-toolkit/slr_pipeline.py qc \
  -p ~/Documents/proyek-slr-baru --stage fulltext --verify-crossref --lock-corpus

# 6. Bangun PRISMA 2020 (PRISMA_LEDGER.md, diagram PNG, checklist DOCX, Excel, HTML)
/usr/local/bin/python3 ~/Documents/slr-toolkit/slr_pipeline.py prisma \
  -p ~/Documents/proyek-slr-baru

# 7. Rakit paket publik bersih + pindai kebocoran + MANIFEST_SHA256.csv + FINAL_QC_REPORT.md
/usr/local/bin/python3 ~/Documents/slr-toolkit/slr_pipeline.py package \
  -p ~/Documents/proyek-slr-baru

# Cek status & funnel PRISMA ASCII kapan saja
/usr/local/bin/python3 ~/Documents/slr-toolkit/slr_pipeline.py status \
  -p ~/Documents/proyek-slr-baru
```

## Batas Tata Kelola (Built-in Guardrails)

- **Raw exports immutable**: berkas di `02_raw_exports/` tidak pernah diubah atau ditimpa.
- **Pemisahan AI vs manusia**: output `--run-ai` hanya masuk ke `_private_internal/ai_triage/`; kolom keputusan resmi manusia di `04_title_abstract_screening/` tidak pernah diisi otomatis oleh AI.
- **Validasi PDF ketat**: berkas HTML paywall/CAPTCHA yang menyamar sebagai `.pdf` otomatis ditolak (cek header `%PDF-`, jumlah halaman, duplikat hash SHA-256, dan kecocokan judul halaman 1).
- **Pemisahan `not retrieved`**: laporan yang gagal diakses tidak dimasukkan ke alasan eksklusi full-text.
- **Pindai kebersihan paket publik**: tahap `package` menghapus kolom berawalan `ai_`/`draf_ai`/`provisional_ai`, menolak PDF berhak cipta, serta memindai kebocoran path lokal, komentar sel Excel, sheet tersembunyi, dan placeholder belum selesai.
- **Gaya workbook**: seluruh berkas `.xlsx` dibuat monokrom hitam-putih dengan font Arial.

## Uji Mandiri (Smoke Test)

```bash
/usr/local/bin/python3 ~/Documents/slr-toolkit/smoke_test.py
```
