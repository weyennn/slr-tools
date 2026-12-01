#!/usr/local/bin/python3
"""End-to-end smoke test untuk slr_pipeline.py (tahap 1 sampai 7 + status).

Berjalan sepenuhnya offline di folder temporer /tmp/slr_toolkit_smoke_test
tanpa menyentuh folder proyek nyata mana pun.
"""

from __future__ import annotations

import csv
import shutil
import subprocess
import sys
from pathlib import Path

import fitz

TOOLKIT_DIR = Path(__file__).resolve().parent
SCRIPT = TOOLKIT_DIR / "slr_pipeline.py"
WORK_DIR = Path("/tmp/slr_toolkit_smoke_test")


def run_cli(*args: str) -> subprocess.CompletedProcess:
    cmd = [sys.executable, str(SCRIPT), *args]
    res = subprocess.run(cmd, capture_output=True, text=True)
    if res.returncode != 0:
        print("FAILED:", " ".join(cmd))
        print("STDOUT:\n", res.stdout)
        print("STDERR:\n", res.stderr)
        raise SystemExit(res.returncode)
    return res


def make_dummy_pdf(path: Path, text: str) -> None:
    doc = fitz.open()
    page = doc.new_page()
    filler = (
        "\n\nAbstract: This empirical peer-reviewed article evaluates workplace mechanisms, "
        "sample characteristics, statistical findings, and methodological limitations in full detail. "
    ) * 10
    page.insert_textbox(fitz.Rect(72, 72, 520, 750), text + filler, fontsize=11)
    doc.save(path)
    doc.close()


def main() -> int:
    if WORK_DIR.exists():
        shutil.rmtree(WORK_DIR)
    WORK_DIR.mkdir(parents=True)

    proj = WORK_DIR / "demo_slr"
    raw_fixtures = WORK_DIR / "fixtures"
    raw_fixtures.mkdir()

    # 1. Buat fixture RIS (3 rekaman) + CSV (2 rekaman: 1 duplikat DOI, 1 unik)
    ris_file = raw_fixtures / "scopus.ris"
    ris_file.write_text(
        """TY  - JOUR
TI  - Digital Work Stressors and Employee Burnout in Remote Teams
AU  - Smith, Alice
AU  - Tan, Budi
PY  - 2023
JO  - Journal of Occupational Psychology
DO  - 10.1016/j.jocp.2023.100001
AB  - Empirical survey of 420 employees examining technostress and burnout.
ER  -

TY  - JOUR
TI  - Algorithmic Management and Worker Psychological Distress
AU  - Lee, Chen
PY  - 2024
JO  - Work and Stress
DO  - 10.1080/02678373.2024.200002
AB  - Longitudinal study of 310 platform workers and psychological distress.
ER  -

TY  - JOUR
TI  - Classroom Smartphone Policies Among High School Students
AU  - Doe, Jane
PY  - 2022
JO  - Education Today
DO  - 10.1007/s10639-022-300003
AB  - Qualitative study of secondary school students.
ER  -
""",
        encoding="utf-8",
    )

    csv_file = raw_fixtures / "wos.csv"
    with open(csv_file, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Title", "Authors", "Year", "Source title", "DOI", "Abstract", "Document Type"])
        w.writerow([
            "Digital Work Stressors and Employee Burnout in Remote Teams",
            "Smith, A.; Tan, B.",
            "2023",
            "Journal of Occupational Psychology",
            "https://doi.org/10.1016/j.jocp.2023.100001",
            "Duplicate record from WoS.",
            "Article",
        ])
        w.writerow([
            "Enterprise Messaging Overload and Job Satisfaction in Finance Firms",
            "Nugroho, Andi",
            "2025",
            "Computers in Human Behavior",
            "10.1016/j.chb.2025.400004",
            "Survey of 280 finance workers on after-hours messaging and satisfaction.",
            "Article",
        ])

    # Tahap 1: init
    run_cli("init", "-p", str(proj), "--title", "Smoke Test SLR Pipeline", "--prefix", "SLR")

    # Tahap 2: ingest (5 raw -> 1 dup -> 4 unique)
    out2 = run_cli("ingest", "-p", str(proj), "-i", str(ris_file), str(csv_file))
    assert "Mentah: 5 | Duplikat: 1 | Unik: 4" in out2.stdout, out2.stdout

    # Tahap 3: triage (dry-run + official screening register)
    out3 = run_cli("triage", "-p", str(proj), "--dry-run")
    assert "Total rekaman kanonik: 4" in out3.stdout, out3.stdout

    # Simulasikan keputusan screening manusia (2 reviewer) pada CSV lalu hapus XLSX lama agar CSV dibaca sebagai terbaru
    reg_csv = proj / "04_title_abstract_screening" / "OFFICIAL_SCREENING_REGISTER.csv"
    reg_xlsx = proj / "04_title_abstract_screening" / "OFFICIAL_SCREENING_REGISTER.xlsx"
    rows = list(csv.DictReader(open(reg_csv, encoding="utf-8-sig")))
    decisions = {
        "SLR-0001": ("include", "", "include", "", "include", ""),
        "SLR-0002": ("include", "", "include", "", "include", ""),
        "SLR-0003": ("exclude", "E1", "exclude", "E1", "exclude", "E1"),
        "SLR-0004": ("include", "", "maybe", "", "include", ""),
    }
    for r in rows:
        d1, c1, d2, c2, dc, cc = decisions[r["canonical_id"]]
        r["reviewer_1_decision"] = d1
        r["reviewer_1_reason_code"] = c1
        r["reviewer_2_decision"] = d2
        r["reviewer_2_reason_code"] = c2
        r["consensus_decision"] = dc
        r["consensus_reason_code"] = cc
    with open(reg_csv, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)
    reg_xlsx.unlink(missing_ok=True)

    # Tahap 4: retrieve (2 PDF valid + 1 tidak diperoleh)
    pdf_dir = proj / "05_full_text_retrieval" / "pdfs"
    make_dummy_pdf(pdf_dir / "SLR-0001_digital_burnout.pdf", "Digital Work Stressors and Employee Burnout in Remote Teams\nSmith & Tan (2023)")
    make_dummy_pdf(pdf_dir / "SLR-0002_algorithmic_distress.pdf", "Algorithmic Management and Worker Psychological Distress\nLee (2024)")
    run_cli("retrieve", "-p", str(proj), "--verify-pdfs")

    # Tandai SLR-0004 sebagai NOT_RETRIEVED di ledger retrieval
    ret_csv = proj / "05_full_text_retrieval" / "RETRIEVAL_LEDGER.csv"
    ret_xlsx = proj / "05_full_text_retrieval" / "RETRIEVAL_LEDGER.xlsx"
    rrows = list(csv.DictReader(open(ret_csv, encoding="utf-8-sig")))
    for r in rrows:
        if r["canonical_id"] == "SLR-0004":
            r["retrieval_status"] = "NOT_RETRIEVED"
            r["validation_note"] = "PAYWALL_NO_CAMPUS_ACCESS"
    with open(ret_csv, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(rrows[0].keys()))
        w.writeheader()
        w.writerows(rrows)
    ret_xlsx.unlink(missing_ok=True)

    # Isi keputusan full-text eligibility (SLR-0001 include, SLR-0002 exclude E7)
    ft_csv = proj / "06_full_text_eligibility" / "FINAL_ELIGIBILITY_REGISTER.csv"
    ft_xlsx = proj / "06_full_text_eligibility" / "FINAL_ELIGIBILITY_REGISTER.xlsx"
    frows = list(csv.DictReader(open(ft_csv, encoding="utf-8-sig")))
    for r in frows:
        if r["canonical_id"] == "SLR-0001":
            r["reviewer_1_decision"] = "include"
            r["reviewer_2_decision"] = "include"
            r["final_decision"] = "include"
        else:
            r["reviewer_1_decision"] = "exclude"
            r["reviewer_2_decision"] = "exclude"
            r["final_decision"] = "exclude"
            r["final_exclusion_reason"] = "E7: Non-eligible design"
    with open(ft_csv, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(frows[0].keys()))
        w.writeheader()
        w.writerows(frows)
    ft_xlsx.unlink(missing_ok=True)

    # Tahap 5: QC + lock corpus
    out5_sc = run_cli("qc", "-p", str(proj), "--stage", "screening")
    assert "Cohen's kappa" in out5_sc.stdout, out5_sc.stdout
    out5_ft = run_cli("qc", "-p", str(proj), "--stage", "fulltext", "--lock-corpus")
    assert "Korpus final dikunci (1 studi)" in out5_ft.stdout, out5_ft.stdout

    # Tahap 6: PRISMA 2020
    run_cli("prisma", "-p", str(proj))
    assert (proj / "10_manuscript" / "figures" / "PRISMA_2020_flow.png").exists()
    assert (proj / "10_manuscript" / "PRISMA_2020_Report.docx").exists()
    assert (proj / "09_synthesis" / "SLR_SUMMARY_REPORT.xlsx").exists()
    assert (proj / "09_synthesis" / "SLR_DASHBOARD.html").exists()

    # Tahap 7: Package + Leak Scan
    out7 = run_cli("package", "-p", str(proj))
    assert "PASS (READY_FOR_FINAL_VISUAL_QC)" in out7.stdout, out7.stdout

    # Tahap 8: Status
    out8 = run_cli("status", "-p", str(proj))
    print(out8.stdout)
    print("[ALL PASS] Seluruh 7 tahap + status berhasil diuji di", proj)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
