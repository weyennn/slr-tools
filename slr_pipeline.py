#!/usr/local/bin/python3
"""
Unified Auditable Systematic Literature Review (SLR) Pipeline
=============================================================

Satu skrip CLI umum untuk menjalankan alur SLR teraudit dari awal sampai
paket publik/submission (PRISMA 2020):

  1. init      : Buat struktur folder standar, berkas kontrol, dan slr_config.yaml
  2. ingest    : Baca raw export (.ris/.csv/.tsv/.bib), normalisasi, canonical ID, dedup
  3. triage    : Siapkan register screening manusia (+ opsi AI prescreening privat)
  4. retrieve  : Cek/unduh OA legal + validasi %PDF- & judul + HTML checklist manual
  5. qc        : Audit kesepakatan reviewer berpasangan (kappa), cek Crossref, kunci korpus
  6. prisma    : Hitung PRISMA 2020 resmi, render diagram PNG, DOCX checklist, Excel, HTML
  7. package   : Rakit paket publik bersih, pindai kebocoran AI/path/PDF, SHA-256 manifest
  8. status    : Ringkasan status tahap, funnel PRISMA ASCII, dan gate berikutnya

Aturan inti yang ditanamkan:
- Berkas mentah di 02_raw_exports/ tidak pernah diubah (immutable).
- Keputusan screening/eligibilitas/ekstraksi resmi adalah milik manusia.
- Output AI triage disimpan terpisah di _private_internal/ dan tidak pernah
  menimpa kolom manusia atau angka PRISMA resmi.
- Artikel yang gagal diakses dicatat sebagai "reports not retrieved", bukan
  sebagai "full-text excluded".
- Workbook Excel diformat monokrom hitam-putih dengan font Arial.
"""

from __future__ import annotations

import argparse
import asyncio
import base64
import csv
import datetime
import hashlib
import html
import io
import json
import math
import os
import re
import shutil
import sys
import time
import urllib.parse
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

try:
    import yaml
except ImportError:
    yaml = None

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None

try:
    import requests
except ImportError:
    requests = None

try:
    import aiohttp
except ImportError:
    aiohttp = None

try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyArrowPatch, FancyBboxPatch
except ImportError:
    matplotlib = None
    plt = None

try:
    import docx
    from docx.enum.table import WD_ALIGN_VERTICAL
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Inches, Pt, RGBColor
except ImportError:
    docx = None


VERSION = "1.0.0"

STAGE_DIRS = [
    "00_protocol_and_management",
    "01_search_strategy",
    "02_raw_exports",
    "03_normalized_deduplicated",
    "04_title_abstract_screening",
    "05_full_text_retrieval/pdfs",
    "05_full_text_retrieval/unmatched_external",
    "06_full_text_eligibility",
    "07_final_included_pdfs",
    "08_data_extraction",
    "09_synthesis/FIGURE_SOURCE_DATA",
    "10_manuscript/figures",
    "10_manuscript/rendered_qc",
    "11_extended_data_public",
    "12_submission_ready/manuscript",
    "12_submission_ready/figures",
    "12_submission_ready/supporting_files",
    "_private_internal/ai_triage",
    "_private_internal/logs",
    "99_archive",
]

PUBLISHER_PREFIX_MAP = {
    "10.1016": "Elsevier / ScienceDirect",
    "10.1007": "Springer",
    "10.1038": "Nature / Springer Nature",
    "10.1186": "BMC / Springer Nature",
    "10.1002": "Wiley",
    "10.1111": "Wiley",
    "10.1080": "Taylor & Francis",
    "10.1177": "SAGE",
    "10.1108": "Emerald",
    "10.3390": "MDPI",
    "10.1109": "IEEE",
    "10.1145": "ACM",
    "10.3389": "Frontiers",
    "10.1371": "PLOS",
    "10.1093": "Oxford University Press",
    "10.1017": "Cambridge University Press",
    "10.1037": "APA",
    "10.12688": "F1000Research",
    "10.2196": "JMIR",
    "10.7717": "PeerJ",
    "10.1098": "Royal Society",
    "10.1136": "BMJ",
    "10.1001": "JAMA",
    "10.1162": "MIT Press",
}

DEFAULT_CONFIG: Dict[str, Any] = {
    "project": {
        "title": "Systematic Literature Review (Edit Judul Proyek)",
        "short_name": "slr_project",
        "id_prefix": "SLR",
        "owner": "research_team",
        "created_date": "",
        "language": "en",
        "research_questions": [
            "RQ1: Bagaimana perkembangan dan karakteristik literatur pada topik ini?",
            "RQ2: Apa determinan, mekanisme, dan temuan empiris utamanya?",
            "RQ3: Apa kesenjangan riset dan agenda penelitian lanjutan?",
        ],
    },
    "criteria": {
        "population_or_context": "Tulis populasi / konteks studi yang dituju",
        "exposure_or_intervention": "Tulis paparan / intervensi / fenomena inti",
        "outcomes": "Tulis luaran (outcome) yang diamati",
        "year_min": 2015,
        "year_max": 2026,
        "allowed_languages": ["English"],
        "allowed_document_types": ["Journal Article", "Conference Paper"],
        "inclusion": [
            "Studi empiris peer-reviewed yang meneliti topik inti dan luaran target.",
            "Tersedia abstrak dan naskah penuh (full text) yang dapat diverifikasi.",
        ],
        "exclusion": [
            "E1: Populasi atau konteks di luar cakupan protokol.",
            "E2: Tidak menguji variabel/fenomena inti.",
            "E3: Tidak mengukur luaran target.",
            "E4: Bukan artikel riset empiris (editorial, opini, abstrak konferensi, buku, review sekunder).",
            "E5: Di luar rentang tahun atau bahasa yang ditetapkan.",
            "E6: Duplikat terdeteksi pada tahap lanjut.",
            "E7: Metode/desain tidak relevan (misalnya simulasi murni tanpa data empiris bila protokol mensyaratkan empiris).",
        ],
    },
    "databases": ["Scopus", "Web of Science", "SpringerLink", "Wiley", "EBSCO"],
    "ai_triage": {
        "enabled": False,
        "base_url": "http://localhost:20128/v1",
        "model": "kr/claude-haiku-4.5",
        "api_key_env": "SLR_API_KEY",
        "concurrency": 3,
        "batch_delay_seconds": 1.5,
        "timeout_seconds": 60,
        "max_retries": 3,
        "temperature": 0.0,
    },
    "retrieval": {
        "polite_email": "",
        "proxy_prefix": "",
        "timeout_seconds": 30,
        "min_title_overlap": 0.45,
        "max_oa_downloads": 0,
    },
    "extraction_fields": [
        "study_design",
        "country_or_setting",
        "sample_size",
        "population",
        "exposure_or_intervention",
        "outcome_measure",
        "key_findings",
        "limitations",
        "quality_appraisal_score",
        "source_page_locator",
    ],
    "public_package": {
        "license": "CC BY 4.0",
        "forbidden_column_prefixes": [
            "ai_",
            "draf_ai",
            "provisional_ai",
            "ai_prefill",
            "prompt_",
            "model_",
        ],
        "forbidden_text_patterns": [
            "/Users/",
            "C:\\Users\\",
            "localhost:20128",
            "9router",
            "ai_triage",
            "BELUM DIPUTUSKAN",
            "[AUTHOR INPUT]",
        ],
    },
}

PRISMA_27_ITEMS = [
    ("TITLE", "1", "Title", "Identify the report as a systematic review."),
    ("ABSTRACT", "2", "Abstract", "See the PRISMA 2020 for Abstracts checklist."),
    ("INTRODUCTION", "3", "Rationale", "Describe the rationale for the review in the context of existing knowledge."),
    ("INTRODUCTION", "4", "Objectives", "Provide an explicit statement of the objective(s) or question(s) the review addresses."),
    ("METHODS", "5", "Eligibility criteria", "Specify the inclusion and exclusion criteria for the review and how studies were grouped for the syntheses."),
    ("METHODS", "6", "Information sources", "Specify all databases, registers, websites, organisations, reference lists and other sources searched or consulted."),
    ("METHODS", "7", "Search strategy", "Present the full search strategies for all databases, registers and websites, including any filters and limits used."),
    ("METHODS", "8", "Selection process", "Specify the methods used to decide whether a study met the inclusion criteria of the review."),
    ("METHODS", "9", "Data collection process", "Specify the methods used to collect data from reports, including how many reviewers collected data."),
    ("METHODS", "10a", "Data items (outcomes)", "List and define all outcomes for which data were sought."),
    ("METHODS", "10b", "Data items (other)", "List and define all other variables for which data were sought."),
    ("METHODS", "11", "Study risk of bias assessment", "Specify the methods used to assess risk of bias in the included studies."),
    ("METHODS", "12", "Effect measures", "Specify for each outcome the effect measure(s) used in the synthesis or presentation of results."),
    ("METHODS", "13a", "Synthesis methods (eligibility)", "Describe the processes used to decide which studies were eligible for each synthesis."),
    ("METHODS", "13b", "Synthesis methods (preparation)", "Describe any methods required to prepare the data for presentation or synthesis."),
    ("METHODS", "13c", "Synthesis methods (tabulation)", "Describe any methods used to tabulate or visually display results of individual studies and syntheses."),
    ("METHODS", "13d", "Synthesis methods (synthesis)", "Describe any methods used to synthesize results and provide a rationale for the choice(s)."),
    ("METHODS", "13e", "Synthesis methods (heterogeneity)", "Describe any methods used to explore possible causes of heterogeneity among study results."),
    ("METHODS", "13f", "Synthesis methods (sensitivity)", "Describe any sensitivity analyses conducted to assess robustness of the synthesized results."),
    ("METHODS", "14", "Reporting bias assessment", "Describe any methods used to assess risk of bias due to missing results in a synthesis."),
    ("METHODS", "15", "Certainty assessment", "Describe any methods used to assess certainty (or confidence) in the body of evidence for an outcome."),
    ("RESULTS", "16a", "Study selection (flow)", "Describe the results of the search and selection process, ideally using a flow diagram."),
    ("RESULTS", "16b", "Study selection (excluded)", "Cite studies that might appear to meet the inclusion criteria, but which were excluded, and explain why."),
    ("RESULTS", "17", "Study characteristics", "Cite each included study and present its characteristics."),
    ("RESULTS", "18", "Risk of bias in studies", "Present assessments of risk of bias for each included study."),
    ("RESULTS", "19", "Results of individual studies", "For all outcomes, present summary statistics and effect estimates for each study."),
    ("RESULTS", "20a", "Results of syntheses (summary)", "For each synthesis, briefly summarise the characteristics and risk of bias among contributing studies."),
    ("RESULTS", "20b", "Results of syntheses (results)", "Present results of all statistical syntheses conducted."),
    ("RESULTS", "20c", "Results of syntheses (heterogeneity)", "Present results of all investigations of possible causes of heterogeneity."),
    ("RESULTS", "20d", "Results of syntheses (sensitivity)", "Present results of all sensitivity analyses conducted."),
    ("RESULTS", "21", "Reporting biases", "Present assessments of risk of bias due to missing results for each synthesis assessed."),
    ("RESULTS", "22", "Certainty of evidence", "Present assessments of certainty (or confidence) in the body of evidence for each outcome assessed."),
    ("DISCUSSION", "23a", "Discussion (interpretation)", "Provide a general interpretation of the results in the context of other evidence."),
    ("DISCUSSION", "23b", "Discussion (limitations evidence)", "Discuss any limitations of the evidence included in the review."),
    ("DISCUSSION", "23c", "Discussion (limitations process)", "Discuss any limitations of the review processes used."),
    ("DISCUSSION", "23d", "Discussion (implications)", "Discuss implications of the results for practice, policy, and future research."),
    ("OTHER", "24a", "Registration", "Provide registration information for the review or state that the review was not registered."),
    ("OTHER", "24b", "Protocol access", "Indicate where the review protocol can be accessed, or state that a protocol was not prepared."),
    ("OTHER", "24c", "Protocol amendments", "Describe and explain any amendments to information provided at registration or in the protocol."),
    ("OTHER", "25", "Support", "Describe sources of financial or non-financial support for the review."),
    ("OTHER", "26", "Competing interests", "Declare any competing interests of review authors."),
    ("OTHER", "27", "Availability of data and code", "Report which of the following are publicly available and where they can be found."),
]


# =============================================================================
# Utilitas Umum
# =============================================================================

def today_str() -> str:
    return datetime.date.today().isoformat()


def now_iso() -> str:
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def normalize_doi(value: str) -> str:
    if not value:
        return ""
    v = str(value).strip().lower()
    v = re.sub(r"^https?://(dx\.)?doi\.org/", "", v)
    v = re.sub(r"^doi:\s*", "", v)
    v = v.strip(" .;,)\t\r\n")
    return v


def normalize_title(value: str) -> str:
    if not value:
        return ""
    s = str(value).lower()
    s = re.sub(r"[^a-z0-9\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def title_overlap(title: str, page_text: str) -> float:
    t_tokens = [w for w in normalize_title(title).split() if len(w) >= 4]
    if not t_tokens:
        return 0.0
    p_norm = normalize_title(page_text)
    if not p_norm:
        return 0.0
    p_words = set(p_norm.split())
    matched = sum(1 for w in t_tokens if w in p_words)
    return matched / len(t_tokens)


def publisher_from_doi(doi: str) -> str:
    d = normalize_doi(doi)
    if "/" not in d:
        return "Unknown / No DOI"
    prefix = d.split("/", 1)[0]
    return PUBLISHER_PREFIX_MAP.get(prefix, f"Other ({prefix})")


def clean_str(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, list):
        return "; ".join(str(x).strip() for x in val if str(x).strip())
    return str(val).strip()


def extract_year(val: str) -> str:
    if not val:
        return ""
    m = re.search(r"(19|20)\d{2}", str(val))
    return m.group(0) if m else str(val).strip()


def normalize_decision(val: str) -> str:
    s = clean_str(val).lower()
    if s in ("include", "included", "yes", "ya", "keep", "in"):
        return "include"
    if s in ("exclude", "excluded", "no", "tidak", "out"):
        return "exclude"
    if s in ("maybe", "uncertain", "unsure", "borderline", "ragu"):
        return "maybe"
    return ""


def load_config(project_dir: Path) -> Dict[str, Any]:
    yml_path = project_dir / "slr_config.yaml"
    json_path = project_dir / "slr_config.json"
    if yml_path.exists():
        if yaml is None:
            raise RuntimeError(
                "PyYAML tidak tersedia di interpreter Python ini. "
                "Jalankan dengan /usr/local/bin/python3 atau simpan config sebagai slr_config.json."
            )
        with open(yml_path, "r", encoding="utf-8") as f:
            return yaml.safe_load(f) or {}
    if json_path.exists():
        with open(json_path, "r", encoding="utf-8") as f:
            return json.load(f)
    raise FileNotFoundError(
        f"Konfigurasi tidak ditemukan di {project_dir}. Jalankan subcommand 'init' terlebih dahulu."
    )


def save_config(project_dir: Path, cfg: Dict[str, Any]) -> Path:
    if yaml is not None:
        out = project_dir / "slr_config.yaml"
        with open(out, "w", encoding="utf-8") as f:
            yaml.safe_dump(cfg, f, sort_keys=False, allow_unicode=True)
        return out
    out = project_dir / "slr_config.json"
    with open(out, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2, ensure_ascii=False)
    return out


def read_csv_rows(path: Path) -> List[Dict[str, str]]:
    if not path.exists():
        return []
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def write_csv_rows(path: Path, fieldnames: List[str], rows: List[Dict[str, Any]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        for r in rows:
            writer.writerow({k: clean_str(r.get(k, "")) for k in fieldnames})


def read_table_auto(csv_path: Path, xlsx_path: Optional[Path] = None, sheet_name: Optional[str] = None) -> Tuple[List[Dict[str, str]], Path]:
    """Membaca register terbaru: jika XLSX lebih baru dari CSV, baca XLSX."""
    use_xlsx = False
    if xlsx_path and xlsx_path.exists() and openpyxl is not None:
        if not csv_path.exists() or xlsx_path.stat().st_mtime > csv_path.stat().st_mtime + 1.0:
            use_xlsx = True
    if use_xlsx and xlsx_path is not None:
        wb = openpyxl.load_workbook(xlsx_path, data_only=True)
        ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
        rows_iter = list(ws.iter_rows(values_only=True))
        if not rows_iter:
            return [], xlsx_path
        headers = [clean_str(h) for h in rows_iter[0]]
        records = []
        for vals in rows_iter[1:]:
            if not any(v is not None and str(v).strip() != "" for v in vals):
                continue
            rec = {headers[i]: clean_str(vals[i] if i < len(vals) else "") for i in range(len(headers)) if headers[i]}
            records.append(rec)
        return records, xlsx_path
    return read_csv_rows(csv_path), csv_path


def write_monochrome_xlsx(
    path: Path,
    sheets: List[Tuple[str, List[str], List[Dict[str, Any]]]],
    col_widths: Optional[Dict[str, int]] = None,
) -> Optional[Path]:
    """Menulis workbook Excel monokrom hitam-putih berfont Arial."""
    if openpyxl is None:
        print(f"[WARN] openpyxl tidak tersedia; melewati pembuatan {path.name}")
        return None
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    default_ws = wb.active
    wb.remove(default_ws)

    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(start_color="E6E6E6", end_color="E6E6E6", fill_type="solid")
    header_font = Font(name="Arial", size=10, bold=True, color="000000")
    body_font = Font(name="Arial", size=10, bold=False, color="000000")

    for sheet_title, headers, rows in sheets:
        ws = wb.create_sheet(title=sheet_title[:31])
        ws.append(headers)
        for col_idx, h in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill
            cell.border = border_all
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        for r_idx, row in enumerate(rows, start=2):
            for c_idx, h in enumerate(headers, start=1):
                val = row.get(h, "")
                cell = ws.cell(row=r_idx, column=c_idx, value=val if isinstance(val, (int, float)) else clean_str(val))
                cell.font = body_font
                cell.border = border_all
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(max(1, len(headers)))}{max(1, len(rows) + 1)}"

        for c_idx, h in enumerate(headers, start=1):
            width = (col_widths or {}).get(h)
            if width is None:
                sample_lens = [len(str(h))] + [min(60, len(clean_str(r.get(h, "")))) for r in rows[:40]]
                width = max(12, min(48, max(sample_lens) + 3))
            ws.column_dimensions[get_column_letter(c_idx)].width = width

    wb.save(path)
    return path


def update_project_state(project_dir: Path, stage_label: str, next_gate: str, counts: Optional[Dict[str, Any]] = None, blockers: Optional[List[str]] = None) -> None:
    state_path = project_dir / "00_protocol_and_management" / "PROJECT_STATE.md"
    cfg = load_config(project_dir)
    title = cfg.get("project", {}).get("title", "SLR Project")
    c = counts or {}
    blocker_lines = "\n".join(f"- {b}" for b in (blockers or [])) or "- none"

    def ptr(rel: str) -> str:
        p = project_dir / rel
        return rel if p.exists() else "pending"

    content = f"""# Project State: {title}
Updated: {today_str()} ({now_iso()})

## Current stage
{stage_label}

## Active source-of-truth artifacts
- Config: {ptr('slr_config.yaml')}
- Protocol: {ptr('00_protocol_and_management/PROTOCOL.md')}
- PRISMA ledger: {ptr('00_protocol_and_management/PRISMA_LEDGER.md')}
- Raw export manifest: {ptr('01_search_strategy/RAW_EXPORT_MANIFEST.csv')}
- Canonical records: {ptr('03_normalized_deduplicated/CANONICAL_RECORD_MASTER.csv')}
- Duplicate map: {ptr('03_normalized_deduplicated/DUPLICATE_RECONCILIATION_MAP.csv')}
- Official screening register: {ptr('04_title_abstract_screening/OFFICIAL_SCREENING_REGISTER.xlsx')}
- Retrieval ledger: {ptr('05_full_text_retrieval/RETRIEVAL_LEDGER.xlsx')}
- Final eligibility register: {ptr('06_full_text_eligibility/FINAL_ELIGIBILITY_REGISTER.xlsx')}
- Locked included corpus: {ptr('07_final_included_pdfs/LOCKED_CORPUS.csv')}
- Canonical extraction workbook: {ptr('08_data_extraction/EXTRACTION_WORKBOOK_SOURCE_OF_TRUTH.xlsx')}
- Public package candidate: {ptr('11_extended_data_public/PUBLIC_PACKAGE')}
- Submission QC report: {ptr('12_submission_ready/FINAL_QC_REPORT.md')}

## Counts snapshot
- identified records: {c.get('identified', 'pending')}
- duplicates removed: {c.get('duplicates', 'pending')}
- screened records: {c.get('screened', 'pending')}
- excluded title/abstract: {c.get('excluded_ta', 'pending')}
- reports sought: {c.get('sought', 'pending')}
- reports not retrieved: {c.get('not_retrieved', 'pending')}
- reports assessed full-text: {c.get('assessed', 'pending')}
- excluded full-text: {c.get('excluded_ft', 'pending')}
- included reports: {c.get('included', 'pending')}

## Current hard blockers
{blocker_lines}

## Next gate
- {next_gate}
"""
    state_path.parent.mkdir(parents=True, exist_ok=True)
    state_path.write_text(content, encoding="utf-8")


# =============================================================================
# Parser Multi-Format (RIS, CSV, TSV, BibTeX)
# =============================================================================

def parse_ris_file(filepath: Path) -> List[Dict[str, Any]]:
    records: List[Dict[str, Any]] = []
    cur: Dict[str, Any] = {}
    last_tag: Optional[str] = None
    with open(filepath, "r", encoding="utf-8-sig", errors="replace") as f:
        for raw_line in f:
            line = raw_line.rstrip("\r\n")
            if line.startswith("ER  -") or line.strip() == "ER  -":
                if cur:
                    records.append(cur)
                    cur = {}
                    last_tag = None
            elif len(line) >= 6 and line[2:6] == "  - ":
                tag = line[:2].strip()
                val = line[6:].strip()
                last_tag = tag
                if tag == "TY":
                    if cur:
                        records.append(cur)
                    cur = {"TY": val}
                elif tag in cur:
                    if isinstance(cur[tag], list):
                        cur[tag].append(val)
                    else:
                        cur[tag] = [cur[tag], val]
                else:
                    cur[tag] = val
            elif cur and last_tag and line.strip():
                if isinstance(cur[last_tag], list):
                    cur[last_tag][-1] = f"{cur[last_tag][-1]} {line.strip()}"
                else:
                    cur[last_tag] = f"{cur[last_tag]} {line.strip()}"
    if cur:
        records.append(cur)

    normalized = []
    for r in records:
        authors = r.get("AU") or r.get("A1") or r.get("A2") or ""
        title = clean_str(r.get("TI") or r.get("T1") or r.get("ST") or "")
        abstract = clean_str(r.get("AB") or r.get("N2") or "")
        year = extract_year(clean_str(r.get("PY") or r.get("Y1") or r.get("DA") or ""))
        journal = clean_str(r.get("JO") or r.get("JF") or r.get("T2") or r.get("JA") or "")
        doi = normalize_doi(clean_str(r.get("DO") or r.get("DI") or ""))
        kw = clean_str(r.get("KW") or "")
        url = clean_str(r.get("UR") or r.get("L1") or "")
        db = clean_str(r.get("DB") or filepath.stem)
        doc_type = clean_str(r.get("TY") or "")
        normalized.append({
            "title": title,
            "authors": clean_str(authors),
            "year": year,
            "journal": journal,
            "doi": doi,
            "abstract": abstract,
            "keywords": kw,
            "document_type": doc_type,
            "url": url,
            "source_database": db,
            "source_file": filepath.name,
        })
    return normalized


def _pick_col(row: Dict[str, str], candidates: List[str]) -> str:
    lower_map = {k.strip().lower(): v for k, v in row.items() if k}
    for cand in candidates:
        if cand in lower_map and clean_str(lower_map[cand]):
            return clean_str(lower_map[cand])
    return ""


def parse_tabular_file(filepath: Path, delimiter: str = ",") -> List[Dict[str, Any]]:
    records = []
    with open(filepath, "r", encoding="utf-8-sig", errors="replace", newline="") as f:
        reader = csv.DictReader(f, delimiter=delimiter)
        for row in reader:
            title = _pick_col(row, ["title", "article title", "document title", "ti", "primary title"])
            authors = _pick_col(row, ["authors", "author", "author full names", "au", "af"])
            year = extract_year(_pick_col(row, ["year", "publication year", "py", "pubyear", "date"]))
            journal = _pick_col(row, ["source title", "journal", "source", "publication name", "so", "t2"])
            doi = normalize_doi(_pick_col(row, ["doi", "do", "di", "digital object identifier"]))
            abstract = _pick_col(row, ["abstract", "ab", "summary"])
            keywords = _pick_col(row, ["author keywords", "index keywords", "keywords", "de", "kw"])
            doc_type = _pick_col(row, ["document type", "type", "dt", "ty", "publication type"])
            url = _pick_col(row, ["link", "url", "ur", "doi link"])
            db = _pick_col(row, ["source_database", "database", "db"]) or filepath.stem
            if not title and not doi:
                continue
            records.append({
                "title": title,
                "authors": authors,
                "year": year,
                "journal": journal,
                "doi": doi,
                "abstract": abstract,
                "keywords": keywords,
                "document_type": doc_type,
                "url": url,
                "source_database": db,
                "source_file": filepath.name,
            })
    return records


def parse_bib_file(filepath: Path) -> List[Dict[str, Any]]:
    text = filepath.read_text(encoding="utf-8-sig", errors="replace")
    entries = re.split(r"\n(?=@\w+\s*\{)", text)
    records = []
    for raw in entries:
        raw = raw.strip()
        if not raw.startswith("@"):
            continue
        m_type = re.match(r"@(\w+)\s*\{", raw)
        doc_type = m_type.group(1) if m_type else ""
        fields: Dict[str, str] = {}
        for fm in re.finditer(r"(\w+)\s*=\s*(?:\{((?:[^{}]|\{[^{}]*\})*)\}|\"([^\"]*)\"|(\d+))", raw, re.DOTALL):
            k = fm.group(1).lower()
            v = fm.group(2) if fm.group(2) is not None else (fm.group(3) if fm.group(3) is not None else fm.group(4))
            fields[k] = re.sub(r"\s+", " ", (v or "").strip())
        if not fields.get("title") and not fields.get("doi"):
            continue
        records.append({
            "title": fields.get("title", ""),
            "authors": fields.get("author", ""),
            "year": extract_year(fields.get("year", "")),
            "journal": fields.get("journal", fields.get("booktitle", "")),
            "doi": normalize_doi(fields.get("doi", "")),
            "abstract": fields.get("abstract", ""),
            "keywords": fields.get("keywords", ""),
            "document_type": doc_type,
            "url": fields.get("url", ""),
            "source_database": filepath.stem,
            "source_file": filepath.name,
        })
    return records


def parse_raw_export(filepath: Path) -> List[Dict[str, Any]]:
    ext = filepath.suffix.lower()
    if ext == ".ris":
        return parse_ris_file(filepath)
    if ext == ".csv":
        return parse_tabular_file(filepath, delimiter=",")
    if ext in (".tsv", ".txt"):
        # Deteksi cepat apakah berkas RIS berakhiran .txt
        head = filepath.read_text(encoding="utf-8-sig", errors="replace")[:300]
        if "TY  -" in head:
            return parse_ris_file(filepath)
        return parse_tabular_file(filepath, delimiter="\t")
    if ext == ".bib":
        return parse_bib_file(filepath)
    return []


# =============================================================================
# Tahap 1: INIT
# =============================================================================

def cmd_init(args: argparse.Namespace) -> int:
    project_dir = Path(args.project).expanduser().resolve()
    project_dir.mkdir(parents=True, exist_ok=True)
    for rel in STAGE_DIRS:
        (project_dir / rel).mkdir(parents=True, exist_ok=True)

    cfg = json.loads(json.dumps(DEFAULT_CONFIG))
    if args.title:
        cfg["project"]["title"] = args.title
    cfg["project"]["short_name"] = project_dir.name
    if args.prefix:
        cfg["project"]["id_prefix"] = args.prefix.upper()
    cfg["project"]["created_date"] = today_str()

    cfg_path = project_dir / "slr_config.yaml"
    if not cfg_path.exists() or args.force:
        cfg_path = save_config(project_dir, cfg)
        print(f"[OK] Konfigurasi ditulis: {cfg_path}")
    else:
        print(f"[SKIP] Konfigurasi sudah ada: {cfg_path}")

    # Control files
    files_to_create = {
        "00_protocol_and_management/PROTOCOL.md": f"""# Review Protocol: {cfg['project']['title']}
Date: {today_str()}
Status: DRAFT

## 1. Research Questions
""" + "\n".join(f"- {rq}" for rq in cfg["project"]["research_questions"]) + """

## 2. Eligibility Criteria
- Population/Context: (isi dari slr_config.yaml)
- Exposure/Intervention: (isi dari slr_config.yaml)
- Outcomes: (isi dari slr_config.yaml)

## 3. Databases and Search Strategy
Catat string pencarian asli di `01_search_strategy/` dan baris log di `01_search_strategy/SEARCH_LOG.csv`.

## 4. Screening, Retrieval, and Governance
- Keputusan resmi screening, full-text eligibility, dan ekstraksi dilakukan tim manusia.
- AI triage (bila dipakai) disimpan di `_private_internal/` dan tidak menggantikan keputusan manusia.
- Artikel yang tidak berhasil diperoleh dicatat sebagai `reports not retrieved`, bukan `full-text excluded`.
""",
        "00_protocol_and_management/DECISION_LOG.md": f"""# Decision Log

| Date | Stage | Decision | Rationale | Owner |
| --- | --- | --- | --- | --- |
| {today_str()} | SETUP | Inisialisasi scaffold proyek SLR | Struktur auditable standar 7 tahap | {cfg['project']['owner']} |
""",
        "00_protocol_and_management/TODO.md": """# TODO

- [ ] Lengkapi `slr_config.yaml` (judul, RQ, kriteria inklusi/eksklusi, kode alasan).
- [ ] Simpan hasil ekspor mentah (.ris/.csv/.bib) ke `02_raw_exports/` tanpa diubah.
- [ ] Catat rincian pencarian ke `01_search_strategy/SEARCH_LOG.csv`.
- [ ] Jalankan tahap `ingest`.
""",
        "04_title_abstract_screening/SCREENING_CODEBOOK.md": "# Screening Codebook\n\n## Inclusion\n"
        + "\n".join(f"- {x}" for x in cfg["criteria"]["inclusion"])
        + "\n\n## Exclusion Codes\n"
        + "\n".join(f"- {x}" for x in cfg["criteria"]["exclusion"])
        + "\n",
    }

    for rel, text in files_to_create.items():
        p = project_dir / rel
        if not p.exists() or args.force:
            p.write_text(text, encoding="utf-8")

    search_log = project_dir / "01_search_strategy" / "SEARCH_LOG.csv"
    if not search_log.exists() or args.force:
        write_csv_rows(
            search_log,
            ["search_date", "database", "query_version", "query_file", "filters", "displayed_count", "exported_count", "export_file", "notes"],
            [],
        )

    update_project_state(
        project_dir,
        stage_label="SETUP: Struktur folder dan konfigurasi siap; belum ada ekspor mentah yang di-ingest.",
        next_gate="Lengkapi slr_config.yaml, masukkan file ekspor mentah ke 02_raw_exports/, lalu jalankan 'ingest'.",
    )
    print(f"[OK] Scaffold proyek SLR siap di: {project_dir}")
    return 0


# =============================================================================
# Tahap 2: INGEST & DEDUPLICATE
# =============================================================================

def cmd_ingest(args: argparse.Namespace) -> int:
    project_dir = Path(args.project).expanduser().resolve()
    cfg = load_config(project_dir)
    raw_dir = project_dir / "02_raw_exports"
    raw_dir.mkdir(parents=True, exist_ok=True)

    # Salin input tambahan ke 02_raw_exports/ tanpa menimpa yang sudah ada
    for inp in (args.inputs or []):
        src = Path(inp).expanduser().resolve()
        if not src.exists():
            print(f"[ERROR] Berkas input tidak ditemukan: {src}")
            return 1
        dst = raw_dir / src.name
        if not dst.exists():
            shutil.copy2(src, dst)
            print(f"[COPY] {src.name} -> 02_raw_exports/{src.name}")
        else:
            print(f"[KEEP] 02_raw_exports/{src.name} sudah ada (immutable, tidak ditimpa)")

    raw_files = sorted(
        p for p in raw_dir.rglob("*")
        if p.is_file() and not p.name.startswith(".") and p.suffix.lower() in (".ris", ".csv", ".tsv", ".bib", ".txt")
    )
    if not raw_files:
        print(f"[ERROR] Tidak ada berkas ekspor mentah (.ris/.csv/.tsv/.bib) di {raw_dir}")
        return 1

    prefix = cfg.get("project", {}).get("id_prefix", "SLR")
    manifest_rows = []
    all_raw_records: List[Dict[str, Any]] = []

    for rf in raw_files:
        recs = parse_raw_export(rf)
        rel_name = str(rf.relative_to(raw_dir))
        for r in recs:
            r["source_file"] = rel_name
        all_raw_records.extend(recs)
        manifest_rows.append({
            "export_file": rel_name,
            "format": rf.suffix.lower().lstrip("."),
            "record_count": len(recs),
            "bytes": rf.stat().st_size,
            "sha256": sha256_file(rf),
            "ingested_at": now_iso(),
        })

    # Hierarchical deduplication: DOI first, then normalized title
    seen_doi: Dict[str, str] = {}
    seen_title: Dict[str, str] = {}
    canonical_rows: List[Dict[str, Any]] = []
    dup_rows: List[Dict[str, Any]] = []

    next_num = 1
    for raw_idx, rec in enumerate(all_raw_records, start=1):
        doi = normalize_doi(rec.get("doi", ""))
        ntitle = normalize_title(rec.get("title", ""))
        matched_id = ""
        match_rule = ""

        if doi and doi in seen_doi:
            matched_id = seen_doi[doi]
            match_rule = "EXACT_DOI"
        elif ntitle and ntitle in seen_title:
            matched_id = seen_title[ntitle]
            match_rule = "NORMALIZED_TITLE"

        if matched_id:
            dup_rows.append({
                "raw_row_index": raw_idx,
                "retained_canonical_id": matched_id,
                "match_rule": match_rule,
                "duplicate_doi": doi,
                "duplicate_title": rec.get("title", ""),
                "duplicate_year": rec.get("year", ""),
                "duplicate_source_database": rec.get("source_database", ""),
                "duplicate_source_file": rec.get("source_file", ""),
            })
            continue

        cid = f"{prefix}-{next_num:04d}"
        next_num += 1
        if doi:
            seen_doi[doi] = cid
        if ntitle:
            seen_title[ntitle] = cid

        canonical_rows.append({
            "canonical_id": cid,
            "title": rec.get("title", ""),
            "authors": rec.get("authors", ""),
            "year": rec.get("year", ""),
            "journal": rec.get("journal", ""),
            "doi": doi,
            "publisher_route": publisher_from_doi(doi),
            "abstract": rec.get("abstract", ""),
            "keywords": rec.get("keywords", ""),
            "document_type": rec.get("document_type", ""),
            "url": rec.get("url", ""),
            "source_database": rec.get("source_database", ""),
            "source_file": rec.get("source_file", ""),
        })

    # Gate 2 arithmetic check
    assert len(all_raw_records) - len(dup_rows) == len(canonical_rows), "Gate 2 arithmetic mismatch"

    manifest_path = project_dir / "01_search_strategy" / "RAW_EXPORT_MANIFEST.csv"
    write_csv_rows(
        manifest_path,
        ["export_file", "format", "record_count", "bytes", "sha256", "ingested_at"],
        manifest_rows,
    )

    master_fields = [
        "canonical_id", "title", "authors", "year", "journal", "doi",
        "publisher_route", "abstract", "keywords", "document_type", "url",
        "source_database", "source_file",
    ]
    master_csv = project_dir / "03_normalized_deduplicated" / "CANONICAL_RECORD_MASTER.csv"
    master_xlsx = project_dir / "03_normalized_deduplicated" / "CANONICAL_RECORD_MASTER.xlsx"
    dup_csv = project_dir / "03_normalized_deduplicated" / "DUPLICATE_RECONCILIATION_MAP.csv"

    write_csv_rows(master_csv, master_fields, canonical_rows)
    write_monochrome_xlsx(master_xlsx, [("Canonical_Master", master_fields, canonical_rows)])
    write_csv_rows(
        dup_csv,
        [
            "raw_row_index", "retained_canonical_id", "match_rule",
            "duplicate_doi", "duplicate_title", "duplicate_year",
            "duplicate_source_database", "duplicate_source_file",
        ],
        dup_rows,
    )

    counts = {
        "identified": len(all_raw_records),
        "duplicates": len(dup_rows),
        "screened": len(canonical_rows),
    }
    update_project_state(
        project_dir,
        stage_label=f"LOCKED (Gate 2): {len(all_raw_records)} rekaman mentah -> {len(dup_rows)} duplikat -> {len(canonical_rows)} rekaman kanonik unik.",
        next_gate="Jalankan 'triage' untuk membuat register screening resmi manusia (dan AI triage privat bila dibutuhkan).",
        counts=counts,
    )
    print(f"[OK] Gate 2 PASS | Mentah: {len(all_raw_records)} | Duplikat: {len(dup_rows)} | Unik: {len(canonical_rows)}")
    print(f"     Master : {master_csv}")
    print(f"     DupMap : {dup_csv}")
    return 0


# =============================================================================
# Tahap 3: TRIAGE (Human Screening Register + Optional Private AI Triage)
# =============================================================================

def build_ai_system_prompt(cfg: Dict[str, Any]) -> str:
    proj = cfg.get("project", {})
    crit = cfg.get("criteria", {})
    rqs = "\n".join(f"- {q}" for q in proj.get("research_questions", []))
    inc = "\n".join(f"- {x}" for x in crit.get("inclusion", []))
    exc = "\n".join(f"- {x}" for x in crit.get("exclusion", []))
    return (
        "You are an assistant performing private, non-final title/abstract triage for a systematic literature review.\n"
        f"TOPIC: {proj.get('title', '')}\n"
        f"RESEARCH QUESTIONS:\n{rqs}\n\n"
        f"POPULATION/CONTEXT: {crit.get('population_or_context', '')}\n"
        f"EXPOSURE/INTERVENTION: {crit.get('exposure_or_intervention', '')}\n"
        f"OUTCOMES: {crit.get('outcomes', '')}\n"
        f"YEARS: {crit.get('year_min', '')}-{crit.get('year_max', '')}\n\n"
        f"INCLUSION CRITERIA:\n{inc}\n\n"
        f"EXCLUSION CRITERIA:\n{exc}\n\n"
        "Respond strictly with valid JSON only (no markdown fences):\n"
        '{"decision": "include"|"maybe"|"exclude", "confidence": "high"|"medium"|"low", '
        '"exclusion_code": ""|"E1".."E7", "reason": "one concise sentence grounded in title/abstract"}'
    )


def parse_json_tolerant(raw_text: str) -> Dict[str, Any]:
    s = (raw_text or "").strip()
    s = re.sub(r"^```(?:json)?\s*", "", s)
    s = re.sub(r"\s*```$", "", s)
    try:
        return json.loads(s)
    except Exception:
        m = re.search(r"\{.*\}", s, re.DOTALL)
        if m:
            return json.loads(m.group(0))
        raise ValueError(f"Output model bukan JSON valid: {s[:120]}")


async def _screen_one_async(
    session: Any,
    sem: asyncio.Semaphore,
    record: Dict[str, str],
    system_prompt: str,
    base_url: str,
    model: str,
    api_key: str,
    timeout_s: int,
    max_retries: int,
    temperature: float,
) -> Tuple[str, Dict[str, Any]]:
    cid = record["canonical_id"]
    user_msg = (
        f"CANONICAL_ID: {cid}\n"
        f"TITLE: {record.get('title', '')}\n"
        f"YEAR: {record.get('year', '')}\n"
        f"JOURNAL: {record.get('journal', '')}\n"
        f"ABSTRACT: {record.get('abstract', '') or '(No abstract available)'}"
    )
    headers = {"Content-Type": "application/json"}
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"
    payload = {
        "model": model,
        "temperature": temperature,
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_msg},
        ],
    }
    url = base_url.rstrip("/") + "/chat/completions"

    async with sem:
        for attempt in range(1, max_retries + 1):
            try:
                async with session.post(url, headers=headers, json=payload, timeout=timeout_s) as resp:
                    if resp.status in (429, 500, 502, 503, 504):
                        wait_s = min(30, 2 ** attempt)
                        await asyncio.sleep(wait_s)
                        continue
                    data = await resp.json()
                    content = data["choices"][0]["message"]["content"]
                    if isinstance(content, list):
                        content = " ".join(str(p.get("text", "")) for p in content if isinstance(p, dict))
                    parsed = parse_json_tolerant(content)
                    dec = normalize_decision(parsed.get("decision", "")) or "maybe"
                    conf = clean_str(parsed.get("confidence", "low")).lower()
                    if conf not in ("high", "medium", "low"):
                        conf = "low"
                    return cid, {
                        "status": "success",
                        "decision": dec,
                        "confidence": conf,
                        "exclusion_code": clean_str(parsed.get("exclusion_code", "")),
                        "reason": clean_str(parsed.get("reason", "")),
                        "model": model,
                        "timestamp": now_iso(),
                    }
            except Exception as exc:
                if attempt == max_retries:
                    return cid, {
                        "status": "error",
                        "decision": "maybe",
                        "confidence": "low",
                        "exclusion_code": "",
                        "reason": f"API error: {str(exc)[:180]}",
                        "model": model,
                        "timestamp": now_iso(),
                    }
                await asyncio.sleep(min(20, 2 ** attempt))
    return cid, {"status": "error", "decision": "maybe", "confidence": "low", "exclusion_code": "", "reason": "Max retries exceeded", "model": model, "timestamp": now_iso()}


async def _run_ai_triage_batch(
    pending: List[Dict[str, str]],
    log: Dict[str, Any],
    log_path: Path,
    cfg: Dict[str, Any],
) -> Dict[str, Any]:
    ai_cfg = cfg.get("ai_triage", {})
    base_url = os.environ.get("SLR_API_BASE") or ai_cfg.get("base_url", "http://localhost:20128/v1")
    model = os.environ.get("SLR_MODEL") or ai_cfg.get("model", "kr/claude-haiku-4.5")
    key_env = ai_cfg.get("api_key_env", "SLR_API_KEY")
    api_key = os.environ.get(key_env) or os.environ.get("OPENAI_API_KEY") or ""
    conc = int(ai_cfg.get("concurrency", 3))
    delay = float(ai_cfg.get("batch_delay_seconds", 1.5))
    timeout_s = int(ai_cfg.get("timeout_seconds", 60))
    max_retries = int(ai_cfg.get("max_retries", 3))
    temperature = float(ai_cfg.get("temperature", 0.0))

    system_prompt = build_ai_system_prompt(cfg)
    sem = asyncio.Semaphore(conc)
    batch_size = max(1, conc)

    async with aiohttp.ClientSession() as session:
        for i in range(0, len(pending), batch_size):
            chunk = pending[i:i + batch_size]
            tasks = [
                _screen_one_async(session, sem, rec, system_prompt, base_url, model, api_key, timeout_s, max_retries, temperature)
                for rec in chunk
            ]
            results = await asyncio.gather(*tasks)
            for cid, res in results:
                log[cid] = res
            log_path.parent.mkdir(parents=True, exist_ok=True)
            log_path.write_text(json.dumps(log, indent=2, ensure_ascii=False), encoding="utf-8")
            done_n = min(len(pending), i + len(chunk))
            print(f"[AI TRIAGE] {done_n}/{len(pending)} selesai (tersimpan ke log privat)")
            if i + batch_size < len(pending) and delay > 0:
                await asyncio.sleep(delay)
    return log


def export_ris_subset(records: List[Dict[str, str]], out_path: Path, notes_by_id: Optional[Dict[str, str]] = None) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    lines = []
    for r in records:
        lines.append("TY  - JOUR")
        lines.append(f"ID  - {r.get('canonical_id', '')}")
        if r.get("title"):
            lines.append(f"TI  - {r['title']}")
        for au in [a.strip() for a in r.get("authors", "").split(";") if a.strip()]:
            lines.append(f"AU  - {au}")
        if r.get("year"):
            lines.append(f"PY  - {r['year']}")
        if r.get("journal"):
            lines.append(f"JO  - {r['journal']}")
        if r.get("doi"):
            lines.append(f"DO  - {r['doi']}")
        if r.get("abstract"):
            lines.append(f"AB  - {r['abstract']}")
        if notes_by_id and r.get("canonical_id") in notes_by_id:
            lines.append(f"N1  - {notes_by_id[r['canonical_id']]}")
        lines.append("ER  -")
        lines.append("")
    out_path.write_text("\n".join(lines), encoding="utf-8")


def cmd_triage(args: argparse.Namespace) -> int:
    project_dir = Path(args.project).expanduser().resolve()
    cfg = load_config(project_dir)
    master_csv = project_dir / "03_normalized_deduplicated" / "CANONICAL_RECORD_MASTER.csv"
    records = read_csv_rows(master_csv)
    if not records:
        print(f"[ERROR] Master kanonik kosong atau tidak ditemukan: {master_csv}. Jalankan 'ingest' dulu.")
        return 1

    # 1. Buat / pertahankan OFFICIAL_SCREENING_REGISTER untuk manusia (tidak pernah diisi AI)
    reg_csv = project_dir / "04_title_abstract_screening" / "OFFICIAL_SCREENING_REGISTER.csv"
    reg_xlsx = project_dir / "04_title_abstract_screening" / "OFFICIAL_SCREENING_REGISTER.xlsx"
    existing_map = {r["canonical_id"]: r for r in read_table_auto(reg_csv, reg_xlsx)[0] if r.get("canonical_id")}

    reg_fields = [
        "canonical_id", "year", "title", "authors", "journal", "doi", "abstract",
        "reviewer_1_decision", "reviewer_1_reason_code", "reviewer_1_notes",
        "reviewer_2_decision", "reviewer_2_reason_code", "reviewer_2_notes",
        "consensus_decision", "consensus_reason_code", "adjudication_notes",
    ]
    reg_rows = []
    for r in records:
        cid = r["canonical_id"]
        old = existing_map.get(cid, {})
        reg_rows.append({
            "canonical_id": cid,
            "year": r.get("year", ""),
            "title": r.get("title", ""),
            "authors": r.get("authors", ""),
            "journal": r.get("journal", ""),
            "doi": r.get("doi", ""),
            "abstract": r.get("abstract", ""),
            "reviewer_1_decision": old.get("reviewer_1_decision", ""),
            "reviewer_1_reason_code": old.get("reviewer_1_reason_code", ""),
            "reviewer_1_notes": old.get("reviewer_1_notes", ""),
            "reviewer_2_decision": old.get("reviewer_2_decision", ""),
            "reviewer_2_reason_code": old.get("reviewer_2_reason_code", ""),
            "reviewer_2_notes": old.get("reviewer_2_notes", ""),
            "consensus_decision": old.get("consensus_decision", ""),
            "consensus_reason_code": old.get("consensus_reason_code", ""),
            "adjudication_notes": old.get("adjudication_notes", ""),
        })

    write_csv_rows(reg_csv, reg_fields, reg_rows)
    write_monochrome_xlsx(reg_xlsx, [("Official_Screening", reg_fields, reg_rows)])
    print(f"[OK] Register screening resmi manusia disiapkan ({len(reg_rows)} rekaman): {reg_xlsx}")

    # 2. Opsional: AI triage privat
    if args.dry_run:
        no_abs = sum(1 for r in records if not r.get("abstract"))
        prompt = build_ai_system_prompt(cfg)
        print(f"[DRY-RUN] Total rekaman kanonik: {len(records)} | Tanpa abstrak: {no_abs}")
        print(f"[DRY-RUN] Panjang system prompt: {len(prompt)} karakter | Endpoint: {cfg.get('ai_triage', {}).get('base_url')}")
        print("[DRY-RUN] Tidak ada panggilan API yang dijalankan.")
        return 0

    if args.run_ai:
        if aiohttp is None:
            print("[ERROR] aiohttp tidak tersedia. Jalankan dengan /usr/local/bin/python3.")
            return 1
        priv_dir = project_dir / "_private_internal" / "ai_triage"
        priv_dir.mkdir(parents=True, exist_ok=True)
        log_path = priv_dir / "ai_triage_log.json"
        log: Dict[str, Any] = json.loads(log_path.read_text(encoding="utf-8")) if log_path.exists() else {}

        pending = [r for r in records if r["canonical_id"] not in log or log[r["canonical_id"]].get("status") != "success"]
        if args.limit and args.limit > 0:
            pending = pending[:args.limit]

        if pending:
            print(f"[INFO] Menjalankan AI triage privat untuk {len(pending)} rekaman (resumable)...")
            log = asyncio.run(_run_ai_triage_batch(pending, log, log_path, cfg))
        else:
            print("[INFO] Semua rekaman sudah memiliki hasil AI triage sukses di log privat.")

        # Ekspor laporan privat terpisah
        ai_fields = [
            "canonical_id", "year", "title", "doi",
            "ai_decision", "ai_confidence", "ai_exclusion_code", "ai_reason", "ai_model", "ai_status",
        ]
        ai_rows = []
        inc_recs = []
        notes_map = {}
        for r in records:
            cid = r["canonical_id"]
            res = log.get(cid, {})
            ai_rows.append({
                "canonical_id": cid,
                "year": r.get("year", ""),
                "title": r.get("title", ""),
                "doi": r.get("doi", ""),
                "ai_decision": res.get("decision", ""),
                "ai_confidence": res.get("confidence", ""),
                "ai_exclusion_code": res.get("exclusion_code", ""),
                "ai_reason": res.get("reason", ""),
                "ai_model": res.get("model", ""),
                "ai_status": res.get("status", "pending"),
            })
            if res.get("decision") in ("include", "maybe"):
                inc_recs.append(r)
                notes_map[cid] = f"PRIVATE_AI_TRIAGE: {res.get('decision','').upper()} | {res.get('confidence','')} | {res.get('reason','')}"

        write_csv_rows(priv_dir / "AI_TRIAGE_REPORT.csv", ai_fields, ai_rows)
        write_monochrome_xlsx(priv_dir / "AI_TRIAGE_REPORT.xlsx", [("Private_AI_Triage", ai_fields, ai_rows)])
        export_ris_subset(inc_recs, priv_dir / "ai_priority_candidates.ris", notes_map)
        c_dec = Counter(r["ai_decision"] for r in ai_rows if r["ai_decision"])
        print(f"[OK] AI triage privat tersimpan di {priv_dir} | Distribusi: {dict(c_dec)}")
        print("[NOTE] Output AI triage bersifat privat; keputusan resmi tetap diisi di OFFICIAL_SCREENING_REGISTER.xlsx.")

    update_project_state(
        project_dir,
        stage_label="IN PROGRESS (Gate 3): Register screening resmi manusia tersedia.",
        next_gate="Isi keputusan screening manusia di OFFICIAL_SCREENING_REGISTER.xlsx/.csv, lalu jalankan 'retrieve' atau 'qc'.",
    )
    return 0


# =============================================================================
# Tahap 4: RETRIEVE (OA Legal Fetch + PDF Validation + Manual HTML Checklist)
# =============================================================================

def _validate_pdf_file(pdf_path: Path, expected_title: str, min_overlap: float) -> Tuple[bool, str, int, float]:
    if not pdf_path.exists():
        return False, "FILE_MISSING", 0, 0.0
    raw_head = pdf_path.read_bytes()[:16]
    if not raw_head.startswith(b"%PDF-"):
        return False, "INVALID_MAGIC_BYTES", 0, 0.0
    if pdf_path.stat().st_size < 1024:
        return False, "FILE_TOO_SMALL", 0, 0.0
    if fitz is None:
        return True, "VALID_MAGIC_NO_FITZ", 0, 0.0
    try:
        doc = fitz.open(pdf_path)
        n_pages = len(doc)
        first_text = doc[0].get_text("text")[:3000] if n_pages > 0 else ""
        doc.close()
    except Exception as exc:
        return False, f"CORRUPT_PDF:{str(exc)[:80]}", 0, 0.0
    if n_pages == 0:
        return False, "ZERO_PAGES", 0, 0.0
    overlap = title_overlap(expected_title, first_text) if expected_title else 1.0
    if expected_title and first_text.strip() and overlap < min_overlap:
        return False, f"TITLE_MISMATCH({overlap:.2f})", n_pages, overlap
    return True, "VALID_PDF", n_pages, overlap


def _find_oa_pdf_url(doi: str, email: str, timeout_s: int) -> Tuple[str, str]:
    if requests is None or not doi:
        return "", ""
    headers = {"User-Agent": f"slr-toolkit/{VERSION} (mailto:{email or 'researcher@example.org'})"}
    # 1. Unpaywall
    if email:
        try:
            u_url = f"https://api.unpaywall.org/v2/{urllib.parse.quote(doi)}?email={urllib.parse.quote(email)}"
            r = requests.get(u_url, headers=headers, timeout=timeout_s)
            if r.status_code == 200:
                data = r.json()
                best = data.get("best_oa_location") or {}
                if best.get("url_for_pdf"):
                    return best["url_for_pdf"], "Unpaywall"
                for loc in data.get("oa_locations") or []:
                    if loc.get("url_for_pdf"):
                        return loc["url_for_pdf"], "Unpaywall"
        except Exception:
            pass
    # 2. Crossref links
    try:
        c_url = f"https://api.crossref.org/works/{urllib.parse.quote(doi)}"
        r = requests.get(c_url, headers=headers, timeout=timeout_s)
        if r.status_code == 200:
            links = (r.json().get("message") or {}).get("link") or []
            for lk in links:
                if "pdf" in (lk.get("content-type") or "").lower() and lk.get("URL"):
                    return lk["URL"], "Crossref"
    except Exception:
        pass
    return "", ""


def build_retrieval_html_checklist(rows: List[Dict[str, Any]], out_path: Path, proxy_prefix: str, pdf_dir: Path) -> None:
    grouped: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for r in rows:
        if r.get("retrieval_status") in ("DOWNLOADED_VALID_PDF", "ALREADY_PRESENT"):
            continue
        grouped[r.get("publisher_route", "Other")].append(r)

    sections_html = []
    for pub in sorted(grouped):
        items = grouped[pub]
        cards = []
        for it in items:
            cid = html.escape(it["canonical_id"])
            doi = it.get("doi", "")
            doi_url = f"https://doi.org/{doi}" if doi else it.get("url", "")
            proxy_url = f"{proxy_prefix}{doi_url}" if (proxy_prefix and doi_url) else ""
            oa_url = it.get("oa_pdf_url", "")
            links = []
            if doi_url:
                links.append(f'<a class="btn doi-link" data-pub="{html.escape(pub)}" href="{html.escape(doi_url)}" target="_blank">DOI</a>')
            if proxy_url:
                links.append(f'<a class="btn" href="{html.escape(proxy_url)}" target="_blank">Proxy Kampus</a>')
            if oa_url:
                links.append(f'<a class="btn" href="{html.escape(oa_url)}" target="_blank">OA Link</a>')
            cards.append(
                f'<div class="card" data-search="{html.escape((cid + " " + it.get("title","") + " " + doi).lower())}">'
                f'<label><input type="checkbox" class="chk" data-id="{cid}"> <strong>{cid}</strong> ({html.escape(it.get("year",""))})</label>'
                f'<div class="title">{html.escape(it.get("title",""))}</div>'
                f'<div class="meta">{html.escape(it.get("authors",""))} | {html.escape(it.get("journal",""))} | Status: <code>{html.escape(it.get("retrieval_status",""))}</code></div>'
                f'<div class="links">{" ".join(links)}</div>'
                f'</div>'
            )
        sections_html.append(
            f'<section class="pub-group"><h2>{html.escape(pub)} ({len(items)}) '
            f'<button class="open-batch" data-pub="{html.escape(pub)}">Buka 5 DOI Berikutnya</button></h2>'
            + "\n".join(cards)
            + "</section>"
        )

    doc_html = f"""<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="utf-8">
<title>SLR Human Full-Text Retrieval Checklist</title>
<style>
body {{ font-family: Arial, sans-serif; margin: 24px; color: #111; background: #fff; line-height: 1.45; }}
.warn {{ border: 2px solid #000; padding: 12px; margin-bottom: 18px; background: #f2f2f2; }}
input[type="search"] {{ width: 100%; max-width: 480px; padding: 8px; margin-bottom: 16px; border: 1px solid #333; }}
.pub-group {{ margin-bottom: 24px; }}
.card {{ border: 1px solid #bbb; padding: 10px 12px; margin: 8px 0; }}
.title {{ font-weight: bold; margin: 4px 0; }}
.meta {{ font-size: 12px; color: #444; margin-bottom: 6px; }}
.btn {{ display: inline-block; padding: 3px 8px; border: 1px solid #000; color: #000; text-decoration: none; font-size: 12px; margin-right: 6px; }}
.open-batch {{ font-size: 12px; padding: 3px 8px; margin-left: 10px; cursor: pointer; }}
</style>
</head>
<body>
<h1>Manual Full-Text Retrieval Checklist</h1>
<div class="warn">
<strong>Peringatan Audit:</strong> Centang browser (localStorage) hanya alat bantu kerja sementara dan <strong>tidak mengubah RETRIEVAL_LEDGER</strong>.
Simpan PDF yang diperoleh secara legal ke folder <code>{html.escape(str(pdf_dir))}</code> dengan awalan nama berkas <code>SLR-XXXX_...pdf</code>, lalu jalankan <code>slr_pipeline.py retrieve --verify-pdfs</code>.
</div>
<input type="search" id="q" placeholder="Filter ID, judul, atau DOI...">
<div id="list">{"".join(sections_html) or "<p>Semua kandidat sudah berstatus retrieved.</p>"}</div>
<script>
const storeKey = "slr_retrieval_checks_v1";
const saved = JSON.parse(localStorage.getItem(storeKey) || "{{}}");
document.querySelectorAll(".chk").forEach(cb => {{
  if (saved[cb.dataset.id]) cb.checked = true;
  cb.addEventListener("change", () => {{
    saved[cb.dataset.id] = cb.checked;
    localStorage.setItem(storeKey, JSON.stringify(saved));
  }});
}});
document.getElementById("q").addEventListener("input", e => {{
  const v = e.target.value.toLowerCase();
  document.querySelectorAll(".card").forEach(c => {{
    c.style.display = c.dataset.search.includes(v) ? "" : "none";
  }});
}});
document.querySelectorAll(".open-batch").forEach(btn => {{
  btn.addEventListener("click", () => {{
    const pub = btn.dataset.pub;
    const links = Array.from(document.querySelectorAll(`.doi-link[data-pub="${{pub}}"]`));
    let opened = 0;
    for (const a of links) {{
      const card = a.closest(".card");
      const cb = card.querySelector(".chk");
      if (!cb.checked && card.style.display !== "none") {{
        window.open(a.href, "_blank");
        opened++;
        if (opened >= 5) break;
      }}
    }}
  }});
}});
</script>
</body>
</html>
"""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(doc_html, encoding="utf-8")


def cmd_retrieve(args: argparse.Namespace) -> int:
    project_dir = Path(args.project).expanduser().resolve()
    cfg = load_config(project_dir)
    ret_cfg = cfg.get("retrieval", {})
    email = ret_cfg.get("polite_email", "")
    proxy_prefix = ret_cfg.get("proxy_prefix", "")
    timeout_s = int(ret_cfg.get("timeout_seconds", 30))
    min_overlap = float(ret_cfg.get("min_title_overlap", 0.45))

    reg_csv = project_dir / "04_title_abstract_screening" / "OFFICIAL_SCREENING_REGISTER.csv"
    reg_xlsx = project_dir / "04_title_abstract_screening" / "OFFICIAL_SCREENING_REGISTER.xlsx"
    screen_rows, src_path = read_table_auto(reg_csv, reg_xlsx)
    if not screen_rows:
        print("[ERROR] Register screening resmi kosong. Jalankan 'triage' dan isi keputusan manusia dulu.")
        return 1

    # Ambil kandidat sought (consensus include/maybe, atau reviewer_1 jika single-reviewer)
    sought_rows = []
    for r in screen_rows:
        dec = normalize_decision(r.get("consensus_decision", "")) or normalize_decision(r.get("reviewer_1_decision", ""))
        if dec in ("include", "maybe"):
            sought_rows.append(r)

    if not sought_rows:
        print(f"[INFO] Belum ada kandidat berstatus include/maybe di {src_path.name}.")
        return 0

    pdf_dir = project_dir / "05_full_text_retrieval" / "pdfs"
    pdf_dir.mkdir(parents=True, exist_ok=True)
    ledger_csv = project_dir / "05_full_text_retrieval" / "RETRIEVAL_LEDGER.csv"
    ledger_xlsx = project_dir / "05_full_text_retrieval" / "RETRIEVAL_LEDGER.xlsx"
    existing_ledger = {r["canonical_id"]: r for r in read_table_auto(ledger_csv, ledger_xlsx)[0] if r.get("canonical_id")}

    # Petakan PDF yang sudah ada berdasarkan prefix canonical_id
    pdf_by_id: Dict[str, Path] = {}
    all_pdfs = sorted(p for p in pdf_dir.glob("*.pdf") if not p.name.startswith("."))
    known_ids = {r["canonical_id"] for r in sought_rows}
    unmatched_pdfs = []
    for p in all_pdfs:
        matched_cid = ""
        for cid in known_ids:
            if p.name.upper().startswith(cid.upper()):
                matched_cid = cid
                break
        if matched_cid:
            pdf_by_id[matched_cid] = p
        else:
            unmatched_pdfs.append(p.name)

    ledger_fields = [
        "canonical_id", "year", "title", "authors", "journal", "doi", "publisher_route",
        "retrieval_status", "retrieval_source", "oa_pdf_url", "local_pdf_path",
        "file_bytes", "page_count", "title_overlap", "sha256", "validation_note", "updated_at",
    ]
    out_rows = []
    oa_count = 0
    max_oa = int(args.limit or ret_cfg.get("max_oa_downloads") or 0)
    seen_hashes: Dict[str, str] = {}

    for r in sought_rows:
        cid = r["canonical_id"]
        doi = normalize_doi(r.get("doi", ""))
        old = existing_ledger.get(cid, {})
        row = {
            "canonical_id": cid,
            "year": r.get("year", ""),
            "title": r.get("title", ""),
            "authors": r.get("authors", ""),
            "journal": r.get("journal", ""),
            "doi": doi,
            "publisher_route": publisher_from_doi(doi),
            "retrieval_status": old.get("retrieval_status", "PENDING"),
            "retrieval_source": old.get("retrieval_source", ""),
            "oa_pdf_url": old.get("oa_pdf_url", ""),
            "local_pdf_path": old.get("local_pdf_path", ""),
            "file_bytes": old.get("file_bytes", ""),
            "page_count": old.get("page_count", ""),
            "title_overlap": old.get("title_overlap", ""),
            "sha256": old.get("sha256", ""),
            "validation_note": old.get("validation_note", ""),
            "updated_at": old.get("updated_at", now_iso()),
        }

        local_pdf = pdf_by_id.get(cid)
        if local_pdf and (args.verify_pdfs or row["retrieval_status"] in ("PENDING", "")):
            ok, note, n_pages, ov = _validate_pdf_file(local_pdf, row["title"], min_overlap)
            fhash = sha256_file(local_pdf)
            if ok and fhash in seen_hashes and seen_hashes[fhash] != cid:
                ok = False
                note = f"DUPLICATE_FILE_HASH_WITH_{seen_hashes[fhash]}"
            elif ok:
                seen_hashes[fhash] = cid
            row["local_pdf_path"] = str(local_pdf.relative_to(project_dir))
            row["file_bytes"] = str(local_pdf.stat().st_size)
            row["page_count"] = str(n_pages)
            row["title_overlap"] = f"{ov:.2f}"
            row["sha256"] = fhash
            row["validation_note"] = note
            row["retrieval_status"] = "ALREADY_PRESENT" if ok else "REJECTED_FALSE_MATCH"
            row["updated_at"] = now_iso()

        elif args.fetch_oa and row["retrieval_status"] in ("PENDING", "") and doi:
            if max_oa == 0 or oa_count < max_oa:
                oa_url, oa_src = _find_oa_pdf_url(doi, email, timeout_s)
                row["oa_pdf_url"] = oa_url
                if oa_url and requests is not None:
                    oa_count += 1
                    try:
                        headers = {"User-Agent": f"slr-toolkit/{VERSION}"}
                        resp = requests.get(oa_url, headers=headers, timeout=timeout_s, allow_redirects=True)
                        content = resp.content
                        if resp.status_code == 200 and content.startswith(b"%PDF-"):
                            safe_slug = re.sub(r"[^a-zA-Z0-9]+", "_", row["title"])[:50].strip("_") or "article"
                            dst = pdf_dir / f"{cid}_{safe_slug}.pdf"
                            dst.write_bytes(content)
                            ok, note, n_pages, ov = _validate_pdf_file(dst, row["title"], min_overlap)
                            if ok:
                                row["local_pdf_path"] = str(dst.relative_to(project_dir))
                                row["file_bytes"] = str(dst.stat().st_size)
                                row["page_count"] = str(n_pages)
                                row["title_overlap"] = f"{ov:.2f}"
                                row["sha256"] = sha256_file(dst)
                                row["retrieval_status"] = "DOWNLOADED_VALID_PDF"
                                row["retrieval_source"] = oa_src
                                row["validation_note"] = note
                            else:
                                dst.unlink(missing_ok=True)
                                row["retrieval_status"] = "REJECTED_FALSE_MATCH"
                                row["validation_note"] = note
                        else:
                            row["retrieval_status"] = "ACCESS_BLOCKED"
                            row["validation_note"] = f"HTTP_{resp.status_code}_NOT_PDF"
                    except Exception as exc:
                        row["retrieval_status"] = "ACCESS_BLOCKED"
                        row["validation_note"] = f"FETCH_ERR:{str(exc)[:100]}"
                    row["updated_at"] = now_iso()
                else:
                    row["validation_note"] = "NO_OA_PDF_FOUND"

        out_rows.append(row)

    write_csv_rows(ledger_csv, ledger_fields, out_rows)
    write_monochrome_xlsx(ledger_xlsx, [("Retrieval_Ledger", ledger_fields, out_rows)])

    checklist_html = project_dir / "05_full_text_retrieval" / "HUMAN_RETRIEVAL_CHECKLIST.html"
    build_retrieval_html_checklist(out_rows, checklist_html, proxy_prefix, pdf_dir)

    # Siapkan FINAL_ELIGIBILITY_REGISTER hanya untuk laporan yang valid retrieved
    ft_csv = project_dir / "06_full_text_eligibility" / "FINAL_ELIGIBILITY_REGISTER.csv"
    ft_xlsx = project_dir / "06_full_text_eligibility" / "FINAL_ELIGIBILITY_REGISTER.xlsx"
    existing_ft = {r["canonical_id"]: r for r in read_table_auto(ft_csv, ft_xlsx)[0] if r.get("canonical_id")}
    ft_fields = [
        "canonical_id", "year", "title", "authors", "journal", "doi", "local_pdf_path",
        "reviewer_1_decision", "reviewer_1_reason_code", "reviewer_1_page_evidence",
        "reviewer_2_decision", "reviewer_2_reason_code", "reviewer_2_page_evidence",
        "final_decision", "final_exclusion_reason", "adjudication_notes",
    ]
    ft_rows = []
    for r in out_rows:
        if r["retrieval_status"] not in ("DOWNLOADED_VALID_PDF", "ALREADY_PRESENT"):
            continue
        cid = r["canonical_id"]
        old = existing_ft.get(cid, {})
        ft_rows.append({
            "canonical_id": cid,
            "year": r["year"],
            "title": r["title"],
            "authors": r["authors"],
            "journal": r["journal"],
            "doi": r["doi"],
            "local_pdf_path": r["local_pdf_path"],
            "reviewer_1_decision": old.get("reviewer_1_decision", ""),
            "reviewer_1_reason_code": old.get("reviewer_1_reason_code", ""),
            "reviewer_1_page_evidence": old.get("reviewer_1_page_evidence", ""),
            "reviewer_2_decision": old.get("reviewer_2_decision", ""),
            "reviewer_2_reason_code": old.get("reviewer_2_reason_code", ""),
            "reviewer_2_page_evidence": old.get("reviewer_2_page_evidence", ""),
            "final_decision": old.get("final_decision", ""),
            "final_exclusion_reason": old.get("final_exclusion_reason", ""),
            "adjudication_notes": old.get("adjudication_notes", ""),
        })
    write_csv_rows(ft_csv, ft_fields, ft_rows)
    write_monochrome_xlsx(ft_xlsx, [("FullText_Eligibility", ft_fields, ft_rows)])

    st_counts = Counter(r["retrieval_status"] for r in out_rows)
    print(f"[OK] Retrieval ledger diperbarui ({len(out_rows)} sought) | Status: {dict(st_counts)}")
    print(f"     Checklist manual : {checklist_html}")
    print(f"     Full-text queue  : {ft_xlsx} ({len(ft_rows)} siap dinilai)")
    if unmatched_pdfs:
        print(f"[WARN] {len(unmatched_pdfs)} PDF tidak cocok canonical ID (biarkan terpisah): {unmatched_pdfs[:5]}")

    update_project_state(
        project_dir,
        stage_label=f"IN PROGRESS (Gate 4): {len(out_rows)} sought, {len(ft_rows)} valid PDF retrieved.",
        next_gate="Lengkapi retrieval manual bila perlu, isi FINAL_ELIGIBILITY_REGISTER.xlsx, lalu jalankan 'qc'.",
    )
    return 0


# =============================================================================
# Tahap 5: QC, ADJUDICATION & CROSSREF METADATA VERIFICATION
# =============================================================================

def compute_cohens_kappa(pairs: List[Tuple[str, str]]) -> Tuple[float, float, int]:
    """Menghitung persentase kesepakatan dan Cohen's kappa tanpa dependensi luar."""
    valid = [(a, b) for a, b in pairs if a and b]
    n = len(valid)
    if n == 0:
        return 0.0, 0.0, 0
    agree = sum(1 for a, b in valid if a == b)
    po = agree / n
    labels = sorted(set([a for a, _ in valid] + [b for _, b in valid]))
    pe = 0.0
    for lbl in labels:
        pa = sum(1 for a, _ in valid if a == lbl) / n
        pb = sum(1 for _, b in valid if b == lbl) / n
        pe += pa * pb
    kappa = 1.0 if abs(1.0 - pe) < 1e-12 else (po - pe) / (1.0 - pe)
    return po, kappa, n


def cmd_qc(args: argparse.Namespace) -> int:
    project_dir = Path(args.project).expanduser().resolve()
    cfg = load_config(project_dir)

    stage = args.stage or "fulltext"
    if stage == "screening":
        reg_csv = project_dir / "04_title_abstract_screening" / "OFFICIAL_SCREENING_REGISTER.csv"
        reg_xlsx = project_dir / "04_title_abstract_screening" / "OFFICIAL_SCREENING_REGISTER.xlsx"
        final_col = "consensus_decision"
    else:
        reg_csv = project_dir / "06_full_text_eligibility" / "FINAL_ELIGIBILITY_REGISTER.csv"
        reg_xlsx = project_dir / "06_full_text_eligibility" / "FINAL_ELIGIBILITY_REGISTER.xlsx"
        final_col = "final_decision"

    rows, src_path = read_table_auto(reg_csv, reg_xlsx)
    if not rows:
        print(f"[ERROR] Register tidak ditemukan atau kosong: {reg_csv}")
        return 1

    pairs = []
    disagreements = []
    for r in rows:
        d1 = normalize_decision(r.get("reviewer_1_decision", ""))
        d2 = normalize_decision(r.get("reviewer_2_decision", ""))
        df = normalize_decision(r.get(final_col, ""))
        if d1 and d2:
            pairs.append((d1, d2))
            if d1 != d2:
                disagreements.append({
                    "canonical_id": r["canonical_id"],
                    "title": r.get("title", ""),
                    "reviewer_1_decision": d1,
                    "reviewer_2_decision": d2,
                    "current_consensus": df or "PENDING",
                    "status": "agreed" if df else "pending",
                    "notes": r.get("adjudication_notes", ""),
                })
        elif d1 and not d2 and not df:
            disagreements.append({
                "canonical_id": r["canonical_id"],
                "title": r.get("title", ""),
                "reviewer_1_decision": d1,
                "reviewer_2_decision": "",
                "current_consensus": "PENDING_R2_OR_CONSENSUS",
                "status": "pending",
                "notes": "",
            })

    po, kappa, n_paired = compute_cohens_kappa(pairs)
    dis_csv = project_dir / "06_full_text_eligibility" / f"QC_DISAGREEMENT_LOG_{stage}.csv"
    dis_xlsx = project_dir / "06_full_text_eligibility" / f"QC_DISAGREEMENT_LOG_{stage}.xlsx"
    dis_fields = ["canonical_id", "title", "reviewer_1_decision", "reviewer_2_decision", "current_consensus", "status", "notes"]
    write_csv_rows(dis_csv, dis_fields, disagreements)
    write_monochrome_xlsx(dis_xlsx, [("QC_Disagreements", dis_fields, disagreements)])

    print(f"[OK] QC ({stage}) dari {src_path.name} | Total baris: {len(rows)} | Berpasangan: {n_paired}")
    if n_paired > 0:
        print(f"     Kesepakatan teramati: {po * 100:.1f}% | Cohen's kappa: {kappa:.3f}")
    print(f"     Disagreement / pending: {len(disagreements)} -> {dis_xlsx}")

    included = [
        r for r in rows
        if (normalize_decision(r.get(final_col, "")) or normalize_decision(r.get("reviewer_1_decision", ""))) == "include"
    ]

    if args.verify_crossref and included:
        if requests is None:
            print("[WARN] requests tidak tersedia; melewati verifikasi Crossref.")
        else:
            email = cfg.get("retrieval", {}).get("polite_email", "")
            headers = {"User-Agent": f"slr-toolkit/{VERSION} (mailto:{email or 'researcher@example.org'})"}
            audit_rows = []
            for r in included:
                doi = normalize_doi(r.get("doi", ""))
                if not doi:
                    audit_rows.append({"canonical_id": r["canonical_id"], "doi": "", "crossref_status": "NO_DOI", "title_similarity": "", "crossref_title": "", "crossref_year": ""})
                    continue
                try:
                    resp = requests.get(f"https://api.crossref.org/works/{urllib.parse.quote(doi)}", headers=headers, timeout=20)
                    if resp.status_code == 200:
                        msg = resp.json().get("message") or {}
                        cr_title = (msg.get("title") or [""])[0]
                        cr_parts = ((msg.get("published") or {}).get("date-parts") or [[""]])[0]
                        cr_year = str(cr_parts[0]) if cr_parts else ""
                        sim = title_overlap(r.get("title", ""), cr_title)
                        status = "MATCH" if sim >= 0.7 else "CHECK_TITLE"
                        audit_rows.append({
                            "canonical_id": r["canonical_id"],
                            "doi": doi,
                            "crossref_status": status,
                            "title_similarity": f"{sim:.2f}",
                            "crossref_title": cr_title,
                            "crossref_year": cr_year,
                        })
                    else:
                        audit_rows.append({"canonical_id": r["canonical_id"], "doi": doi, "crossref_status": f"HTTP_{resp.status_code}", "title_similarity": "", "crossref_title": "", "crossref_year": ""})
                except Exception as exc:
                    audit_rows.append({"canonical_id": r["canonical_id"], "doi": doi, "crossref_status": f"ERR:{str(exc)[:60]}", "title_similarity": "", "crossref_title": "", "crossref_year": ""})
                time.sleep(0.15)
            audit_csv = project_dir / "08_data_extraction" / "CROSSREF_METADATA_AUDIT.csv"
            write_csv_rows(audit_csv, ["canonical_id", "doi", "crossref_status", "title_similarity", "crossref_title", "crossref_year"], audit_rows)
            print(f"[OK] Audit Crossref tersimpan: {audit_csv}")

    if args.lock_corpus:
        unresolved = [d for d in disagreements if d["status"] != "agreed"]
        if unresolved and not args.allow_single_reviewer:
            print(f"[BLOCKED] Masih ada {len(unresolved)} disagreement/pending belum diputuskan. Selesaikan dulu atau pakai --allow-single-reviewer.")
            return 2

        locked_csv = project_dir / "07_final_included_pdfs" / "LOCKED_CORPUS.csv"
        locked_xlsx = project_dir / "07_final_included_pdfs" / "LOCKED_CORPUS.xlsx"
        lock_fields = ["canonical_id", "year", "title", "authors", "journal", "doi", "local_pdf_path"]
        write_csv_rows(locked_csv, lock_fields, included)
        write_monochrome_xlsx(locked_xlsx, [("Locked_Corpus", lock_fields, included)])

        ext_fields = ["canonical_id", "year", "title", "authors", "journal", "doi"] + list(cfg.get("extraction_fields", [])) + [
            "verification_status", "verified_by", "verified_date", "notes",
        ]
        ext_rows = []
        for r in included:
            er = {k: r.get(k, "") for k in ["canonical_id", "year", "title", "authors", "journal", "doi"]}
            er["verification_status"] = "PENDING_HUMAN_CHECK"
            ext_rows.append(er)
        ext_xlsx = project_dir / "08_data_extraction" / "EXTRACTION_WORKBOOK_SOURCE_OF_TRUTH.xlsx"
        ext_csv = project_dir / "08_data_extraction" / "EXTRACTION_WORKBOOK_SOURCE_OF_TRUTH.csv"
        write_csv_rows(ext_csv, ext_fields, ext_rows)
        write_monochrome_xlsx(ext_xlsx, [("Extraction_Truth", ext_fields, ext_rows)])
        print(f"[OK] Korpus final dikunci ({len(included)} studi): {locked_csv}")
        print(f"     Workbook ekstraksi: {ext_xlsx}")

        update_project_state(
            project_dir,
            stage_label=f"LOCKED (Gate 5): {len(included)} laporan final dikunci; workbook ekstraksi siap.",
            next_gate="Isi EXTRACTION_WORKBOOK_SOURCE_OF_TRUTH.xlsx dan jalankan 'prisma' untuk membangkitkan diagram & laporan.",
        )
    return 0


# =============================================================================
# Tahap 6: PRISMA 2020 + DIAGRAM PNG + DOCX CHECKLIST + EXCEL + HTML DASHBOARD
# =============================================================================

def compute_prisma_metrics(project_dir: Path) -> Dict[str, Any]:
    manifest = read_csv_rows(project_dir / "01_search_strategy" / "RAW_EXPORT_MANIFEST.csv")
    master = read_csv_rows(project_dir / "03_normalized_deduplicated" / "CANONICAL_RECORD_MASTER.csv")
    dups = read_csv_rows(project_dir / "03_normalized_deduplicated" / "DUPLICATE_RECONCILIATION_MAP.csv")

    screen_rows, _ = read_table_auto(
        project_dir / "04_title_abstract_screening" / "OFFICIAL_SCREENING_REGISTER.csv",
        project_dir / "04_title_abstract_screening" / "OFFICIAL_SCREENING_REGISTER.xlsx",
    )
    ret_rows, _ = read_table_auto(
        project_dir / "05_full_text_retrieval" / "RETRIEVAL_LEDGER.csv",
        project_dir / "05_full_text_retrieval" / "RETRIEVAL_LEDGER.xlsx",
    )
    ft_rows, _ = read_table_auto(
        project_dir / "06_full_text_eligibility" / "FINAL_ELIGIBILITY_REGISTER.csv",
        project_dir / "06_full_text_eligibility" / "FINAL_ELIGIBILITY_REGISTER.xlsx",
    )

    identified = sum(int(r.get("record_count", 0) or 0) for r in manifest) if manifest else (len(master) + len(dups))
    duplicates = len(dups)
    screened = len(master)

    ta_inc = ta_exc = ta_pending = 0
    ta_reasons = Counter()
    for r in screen_rows:
        dec = normalize_decision(r.get("consensus_decision", "")) or normalize_decision(r.get("reviewer_1_decision", ""))
        if dec in ("include", "maybe"):
            ta_inc += 1
        elif dec == "exclude":
            ta_exc += 1
            code = clean_str(r.get("consensus_reason_code") or r.get("reviewer_1_reason_code") or "Unspecified")
            ta_reasons[code] += 1
        else:
            ta_pending += 1

    sought = len(ret_rows) if ret_rows else ta_inc
    retrieved = sum(1 for r in ret_rows if r.get("retrieval_status") in ("DOWNLOADED_VALID_PDF", "ALREADY_PRESENT"))
    not_retrieved = sum(1 for r in ret_rows if r.get("retrieval_status") in ("NOT_RETRIEVED", "ACCESS_BLOCKED", "REJECTED_FALSE_MATCH"))
    ret_pending = max(0, sought - retrieved - not_retrieved)

    ft_inc = ft_exc = ft_pending = 0
    ft_reasons = Counter()
    for r in ft_rows:
        dec = normalize_decision(r.get("final_decision", "")) or normalize_decision(r.get("reviewer_1_decision", ""))
        if dec == "include":
            ft_inc += 1
        elif dec == "exclude":
            ft_exc += 1
            reason = clean_str(r.get("final_exclusion_reason") or r.get("reviewer_1_reason_code") or "Unspecified")
            ft_reasons[reason] += 1
        else:
            ft_pending += 1

    assessed = len(ft_rows) if ft_rows else retrieved
    by_db = Counter(r.get("source_database", "Unknown") for r in master)
    by_year = Counter(r.get("year", "Unknown") for r in master if r.get("year"))
    by_journal = Counter(r.get("journal", "Unknown") for r in master if r.get("journal"))

    return {
        "identified": identified,
        "duplicates": duplicates,
        "other_removed": 0,
        "screened": screened,
        "excluded_ta": ta_exc,
        "pending_ta": ta_pending,
        "sought": sought,
        "retrieved": retrieved,
        "not_retrieved": not_retrieved,
        "pending_retrieval": ret_pending,
        "assessed": assessed,
        "excluded_ft": ft_exc,
        "pending_ft": ft_pending,
        "included": ft_inc,
        "ta_reasons": dict(ta_reasons),
        "ft_reasons": dict(ft_reasons),
        "by_db": dict(by_db),
        "by_year": dict(sorted(by_year.items())),
        "top_journals": by_journal.most_common(15),
        "master_rows": master,
        "ft_rows": ft_rows,
    }


def render_prisma_png(m: Dict[str, Any], out_png: Path, title: str) -> Optional[Path]:
    if plt is None:
        print("[WARN] matplotlib tidak tersedia; melewati render diagram PRISMA PNG.")
        return None
    out_png.parent.mkdir(parents=True, exist_ok=True)

    fig, ax = plt.subplots(figsize=(10.5, 11.5))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 12.2)
    ax.axis("off")

    def draw_box(x: float, y: float, w: float, h: float, text: str, fill: str = "#FFFFFF", bold: bool = False) -> None:
        patch = FancyBboxPatch(
            (x, y), w, h,
            boxstyle="round,pad=0.04,rounding_size=0.08",
            linewidth=1.2, edgecolor="#111111", facecolor=fill,
        )
        ax.add_patch(patch)
        ax.text(
            x + w / 2, y + h / 2, text,
            ha="center", va="center", fontsize=9.2,
            fontweight="bold" if bold else "normal",
            color="#111111", family="Arial",
        )

    def draw_lane(y: float, h: float, label: str) -> None:
        patch = FancyBboxPatch(
            (0.2, y), 0.7, h,
            boxstyle="round,pad=0.02,rounding_size=0.05",
            linewidth=1.0, edgecolor="#111111", facecolor="#E6E6E6",
        )
        ax.add_patch(patch)
        ax.text(0.55, y + h / 2, label, ha="center", va="center", rotation=90, fontsize=9.5, fontweight="bold", color="#111111", family="Arial")

    def arrow(x1: float, y1: float, x2: float, y2: float) -> None:
        ax.add_patch(FancyArrowPatch((x1, y1), (x2, y2), arrowstyle="-|>", mutation_scale=13, linewidth=1.2, color="#111111"))

    ax.text(5.2, 11.85, "PRISMA 2020 Flow Diagram", ha="center", va="center", fontsize=13, fontweight="bold", family="Arial")
    ax.text(5.2, 11.45, title[:95], ha="center", va="center", fontsize=9, color="#333333", family="Arial")

    # Identification
    draw_lane(9.6, 1.5, "Identification")
    draw_box(1.2, 9.75, 4.1, 1.25, f"Records identified from databases\n(n = {m['identified']:,})", fill="#F5F5F5")
    draw_box(5.9, 9.75, 3.8, 1.25, f"Records removed before screening:\nDuplicate records removed (n = {m['duplicates']:,})\nOther reasons (n = {m['other_removed']:,})", fill="#FFFFFF")
    arrow(5.3, 10.37, 5.9, 10.37)

    # Screening
    draw_lane(2.6, 6.7, "Screening")
    draw_box(1.2, 7.9, 4.1, 1.2, f"Records screened\n(n = {m['screened']:,})", fill="#F5F5F5")
    ta_pending_txt = f"\nPending: {m['pending_ta']:,}" if m["pending_ta"] else ""
    draw_box(5.9, 7.9, 3.8, 1.2, f"Records excluded (title/abstract)\n(n = {m['excluded_ta']:,}){ta_pending_txt}", fill="#FFFFFF")
    arrow(3.25, 9.75, 3.25, 9.1)
    arrow(5.3, 8.5, 5.9, 8.5)

    draw_box(1.2, 5.85, 4.1, 1.2, f"Reports sought for retrieval\n(n = {m['sought']:,})", fill="#F5F5F5")
    ret_pending_txt = f"\nPending: {m['pending_retrieval']:,}" if m["pending_retrieval"] else ""
    draw_box(5.9, 5.85, 3.8, 1.2, f"Reports not retrieved\n(n = {m['not_retrieved']:,}){ret_pending_txt}", fill="#FFFFFF")
    arrow(3.25, 7.9, 3.25, 7.05)
    arrow(5.3, 6.45, 5.9, 6.45)

    ft_reason_lines = [f"  - {k}: {v}" for k, v in list(m["ft_reasons"].items())[:6]]
    ft_exc_txt = f"Reports excluded after full-text\n(n = {m['excluded_ft']:,})"
    if ft_reason_lines:
        ft_exc_txt += "\n" + "\n".join(ft_reason_lines)
    if m["pending_ft"]:
        ft_exc_txt += f"\n(Pending full-text: {m['pending_ft']:,})"

    draw_box(1.2, 3.0, 4.1, 1.9, f"Reports assessed for eligibility\n(n = {m['assessed']:,})", fill="#F5F5F5")
    draw_box(5.9, 3.0, 3.8, 1.9, ft_exc_txt, fill="#FFFFFF")
    arrow(3.25, 5.85, 3.25, 4.9)
    arrow(5.3, 3.95, 5.9, 3.95)

    # Included
    draw_lane(0.6, 1.6, "Included")
    draw_box(1.2, 0.75, 4.1, 1.3, f"Studies/reports included in review\n(n = {m['included']:,})", fill="#E6E6E6", bold=True)
    arrow(3.25, 3.0, 3.25, 2.05)

    fig.savefig(out_png, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_png


def build_prisma_docx(m: Dict[str, Any], png_path: Optional[Path], out_docx: Path, title: str) -> Optional[Path]:
    if docx is None:
        print("[WARN] python-docx tidak tersedia; melewati pembuatan PRISMA DOCX.")
        return None
    out_docx.parent.mkdir(parents=True, exist_ok=True)
    d = docx.Document()
    style = d.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(10)

    h = d.add_heading("PRISMA 2020 Flow Diagram and Reporting Checklist", level=1)
    for run in h.runs:
        run.font.name = "Arial"
        run.font.color.rgb = RGBColor(0, 0, 0)

    p = d.add_paragraph(f"Project: {title}\nGenerated: {today_str()}")
    for run in p.runs:
        run.font.name = "Arial"

    if png_path and png_path.exists():
        d.add_picture(str(png_path), width=Inches(6.2))
        cap = d.add_paragraph("Figure 1. PRISMA 2020 flow diagram generated from official stage ledgers.")
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER

    d.add_heading("PRISMA 2020 Summary Counts", level=2)
    t_counts = d.add_table(rows=1, cols=2)
    t_counts.style = "Table Grid"
    t_counts.rows[0].cells[0].text = "PRISMA Stage"
    t_counts.rows[0].cells[1].text = "Count"
    for label, val in [
        ("Records identified from databases", m["identified"]),
        ("Duplicate records removed before screening", m["duplicates"]),
        ("Records screened (title/abstract)", m["screened"]),
        ("Records excluded (title/abstract)", m["excluded_ta"]),
        ("Reports sought for retrieval", m["sought"]),
        ("Reports not retrieved", m["not_retrieved"]),
        ("Reports assessed for eligibility (full-text)", m["assessed"]),
        ("Reports excluded after full-text assessment", m["excluded_ft"]),
        ("Reports included in final synthesis", m["included"]),
    ]:
        row = t_counts.add_row().cells
        row[0].text = label
        row[1].text = str(val)

    d.add_heading("PRISMA 2020 Checklist (27 Items)", level=2)
    tbl = d.add_table(rows=1, cols=5)
    tbl.style = "Table Grid"
    for idx, hdr in enumerate(["Section", "Item #", "Topic", "Checklist Item", "Location Reported"]):
        tbl.rows[0].cells[idx].text = hdr
    for sec, num, topic, desc in PRISMA_27_ITEMS:
        cells = tbl.add_row().cells
        cells[0].text = sec
        cells[1].text = num
        cells[2].text = topic
        cells[3].text = desc
        cells[4].text = ""

    d.save(out_docx)
    return out_docx


def build_summary_html(m: Dict[str, Any], out_html: Path, title: str) -> None:
    year_b64 = ""
    if plt is not None and m["by_year"]:
        fig, ax = plt.subplots(figsize=(6.5, 3.2))
        yrs = list(m["by_year"].keys())
        vals = [m["by_year"][y] for y in yrs]
        ax.bar(yrs, vals, color="#333333", edgecolor="#000000")
        ax.set_title("Canonical Records by Publication Year", fontsize=11, family="Arial")
        ax.set_ylabel("Count", family="Arial")
        ax.tick_params(axis="x", rotation=45)
        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=140, bbox_inches="tight", facecolor="white")
        plt.close(fig)
        year_b64 = base64.b64encode(buf.getvalue()).decode("ascii")

    rows_html = []
    for r in m["master_rows"][:500]:
        doi = r.get("doi", "")
        doi_cell = f'<a href="https://doi.org/{html.escape(doi)}" target="_blank">{html.escape(doi)}</a>' if doi else "-"
        rows_html.append(
            f"<tr><td>{html.escape(r.get('canonical_id',''))}</td>"
            f"<td>{html.escape(r.get('year',''))}</td>"
            f"<td>{html.escape(r.get('title',''))}</td>"
            f"<td>{html.escape(r.get('journal',''))}</td>"
            f"<td>{doi_cell}</td></tr>"
        )

    chart_img = f'<img src="data:image/png;base64,{year_b64}" alt="Year distribution" style="max-width:640px;">' if year_b64 else ""
    page = f"""<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="utf-8">
<title>SLR Dashboard - {html.escape(title)}</title>
<style>
body {{ font-family: Arial, sans-serif; margin: 24px; color: #111; background: #fff; }}
.grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 10px; margin: 16px 0; }}
.kpi {{ border: 1px solid #000; padding: 10px; background: #f8f8f8; }}
.kpi .v {{ font-size: 22px; font-weight: bold; }}
.kpi .l {{ font-size: 12px; color: #333; }}
input[type="search"] {{ width: 100%; max-width: 420px; padding: 7px; margin: 12px 0; border: 1px solid #333; }}
table {{ border-collapse: collapse; width: 100%; font-size: 13px; }}
th, td {{ border: 1px solid #bbb; padding: 6px 8px; text-align: left; vertical-align: top; }}
th {{ background: #e6e6e6; }}
</style>
</head>
<body>
<h1>SLR Overview Dashboard</h1>
<p><strong>{html.escape(title)}</strong> | Generated: {now_iso()}</p>
<div class="grid">
  <div class="kpi"><div class="v">{m['identified']:,}</div><div class="l">Identified</div></div>
  <div class="kpi"><div class="v">{m['duplicates']:,}</div><div class="l">Duplicates Removed</div></div>
  <div class="kpi"><div class="v">{m['screened']:,}</div><div class="l">Unique Screened</div></div>
  <div class="kpi"><div class="v">{m['sought']:,}</div><div class="l">Reports Sought</div></div>
  <div class="kpi"><div class="v">{m['not_retrieved']:,}</div><div class="l">Not Retrieved</div></div>
  <div class="kpi"><div class="v">{m['assessed']:,}</div><div class="l">Assessed Full-Text</div></div>
  <div class="kpi"><div class="v">{m['included']:,}</div><div class="l">Included Final</div></div>
</div>
{chart_img}
<h2>Canonical Master Records (maks. 500 baris pertama)</h2>
<input type="search" id="search" placeholder="Cari ID, judul, jurnal, atau DOI...">
<table id="tbl">
<thead><tr><th>ID</th><th>Year</th><th>Title</th><th>Journal</th><th>DOI</th></tr></thead>
<tbody>{"".join(rows_html)}</tbody>
</table>
<script>
document.getElementById("search").addEventListener("input", e => {{
  const q = e.target.value.toLowerCase();
  document.querySelectorAll("#tbl tbody tr").forEach(tr => {{
    tr.style.display = tr.textContent.toLowerCase().includes(q) ? "" : "none";
  }});
}});
</script>
</body>
</html>
"""
    out_html.parent.mkdir(parents=True, exist_ok=True)
    out_html.write_text(page, encoding="utf-8")


def cmd_prisma(args: argparse.Namespace) -> int:
    project_dir = Path(args.project).expanduser().resolve()
    cfg = load_config(project_dir)
    title = cfg.get("project", {}).get("title", "SLR Project")
    m = compute_prisma_metrics(project_dir)

    ledger_md = project_dir / "00_protocol_and_management" / "PRISMA_LEDGER.md"
    ft_reason_md = "\n".join(f"  - {k}: {v}" for k, v in m["ft_reasons"].items()) or "  - (belum ada)"
    ledger_md.write_text(
        f"""# PRISMA 2020 Canonical Ledger
Updated: {today_str()} ({now_iso()})
Project: {title}

## Counts (derived strictly from official registers)
- Identified records: {m['identified']}
- Removed before screening (duplicates): {m['duplicates']}
- Removed before screening (other): {m['other_removed']}
- Records screened (title/abstract): {m['screened']}
- Excluded at title/abstract: {m['excluded_ta']} (pending: {m['pending_ta']})
- Reports sought for retrieval: {m['sought']}
- Reports not retrieved: {m['not_retrieved']} (pending retrieval: {m['pending_retrieval']})
- Reports assessed for full-text eligibility: {m['assessed']}
- Reports excluded after full-text assessment: {m['excluded_ft']} (pending full-text: {m['pending_ft']})
{ft_reason_md}
- Reports included in review: {m['included']}

## Arithmetic checks
- Identification check (`identified - duplicates - other == screened`): {m['identified'] - m['duplicates'] - m['other_removed'] == m['screened']}
- Title/abstract check (`excluded_ta + sought + pending_ta == screened`): {m['excluded_ta'] + m['sought'] + m['pending_ta'] == m['screened']}
- Retrieval check (`not_retrieved + assessed + pending_retrieval == sought`): {m['not_retrieved'] + m['assessed'] + m['pending_retrieval'] == m['sought']}
- Full-text check (`excluded_ft + included + pending_ft == assessed`): {m['excluded_ft'] + m['included'] + m['pending_ft'] == m['assessed']}
""",
        encoding="utf-8",
    )

    png_path = render_prisma_png(m, project_dir / "10_manuscript" / "figures" / "PRISMA_2020_flow.png", title)
    docx_path = build_prisma_docx(m, png_path, project_dir / "10_manuscript" / "PRISMA_2020_Report.docx", title)

    summary_xlsx = project_dir / "09_synthesis" / "SLR_SUMMARY_REPORT.xlsx"
    write_monochrome_xlsx(
        summary_xlsx,
        [
            ("PRISMA_Counts", ["stage", "count"], [
                {"stage": "identified", "count": m["identified"]},
                {"stage": "duplicates_removed", "count": m["duplicates"]},
                {"stage": "screened", "count": m["screened"]},
                {"stage": "excluded_title_abstract", "count": m["excluded_ta"]},
                {"stage": "pending_title_abstract", "count": m["pending_ta"]},
                {"stage": "reports_sought", "count": m["sought"]},
                {"stage": "reports_not_retrieved", "count": m["not_retrieved"]},
                {"stage": "reports_assessed_fulltext", "count": m["assessed"]},
                {"stage": "excluded_fulltext", "count": m["excluded_ft"]},
                {"stage": "included_final", "count": m["included"]},
            ]),
            ("By_Year", ["year", "count"], [{"year": k, "count": v} for k, v in m["by_year"].items()]),
            ("By_Database", ["database", "count"], [{"database": k, "count": v} for k, v in m["by_db"].items()]),
            ("Top_Journals", ["journal", "count"], [{"journal": k, "count": v} for k, v in m["top_journals"]]),
        ],
    )

    html_path = project_dir / "09_synthesis" / "SLR_DASHBOARD.html"
    build_summary_html(m, html_path, title)

    blockers = []
    if m["pending_ta"] > 0:
        blockers.append(f"{m['pending_ta']} rekaman masih pending di title/abstract screening.")
    if m["pending_retrieval"] > 0:
        blockers.append(f"{m['pending_retrieval']} laporan masih pending di full-text retrieval.")
    if m["pending_ft"] > 0:
        blockers.append(f"{m['pending_ft']} laporan masih pending di full-text eligibility.")

    update_project_state(
        project_dir,
        stage_label="DRAFT / SYNTHESIS (Gate 7): PRISMA ledger, diagram PNG, DOCX checklist, Excel, dan dashboard diperbarui.",
        next_gate="Selesaikan pending/ekstraksi bila masih ada, lalu jalankan 'package' untuk membuat paket publik & QC submit.",
        counts=m,
        blockers=blockers,
    )
    print(f"[OK] PRISMA 2020 selesai:")
    print(f"     Ledger    : {ledger_md}")
    if png_path:
        print(f"     Diagram   : {png_path}")
    if docx_path:
        print(f"     DOCX      : {docx_path}")
    print(f"     Excel     : {summary_xlsx}")
    print(f"     Dashboard : {html_path}")
    return 0


# =============================================================================
# Tahap 7: PACKAGE (Clean Public Reproducibility Package + Leak Scanner + Manifest)
# =============================================================================

def _copy_sanitized_csv(src: Path, dst: Path, forbidden_prefixes: List[str]) -> List[str]:
    rows = read_csv_rows(src)
    if not rows:
        shutil.copy2(src, dst)
        return []
    orig_cols = list(rows[0].keys())
    dropped = [c for c in orig_cols if any(c.lower().startswith(p.lower()) for p in forbidden_prefixes)]
    kept = [c for c in orig_cols if c not in dropped]
    write_csv_rows(dst, kept, rows)
    return dropped


def cmd_package(args: argparse.Namespace) -> int:
    project_dir = Path(args.project).expanduser().resolve()
    cfg = load_config(project_dir)
    pub_cfg = cfg.get("public_package", {})
    forbidden_prefixes = pub_cfg.get("forbidden_column_prefixes", [])
    forbidden_patterns = pub_cfg.get("forbidden_text_patterns", [])

    pub_dir = project_dir / "11_extended_data_public" / "PUBLIC_PACKAGE"
    if pub_dir.exists():
        shutil.rmtree(pub_dir)
    pub_dir.mkdir(parents=True, exist_ok=True)

    candidates = [
        ("00_protocol_and_management/PRISMA_LEDGER.md", "PRISMA_LEDGER.md"),
        ("01_search_strategy/SEARCH_LOG.csv", "SEARCH_LOG.csv"),
        ("01_search_strategy/RAW_EXPORT_MANIFEST.csv", "RAW_EXPORT_MANIFEST.csv"),
        ("03_normalized_deduplicated/DUPLICATE_RECONCILIATION_MAP.csv", "DUPLICATE_RECONCILIATION_MAP.csv"),
        ("04_title_abstract_screening/SCREENING_CODEBOOK.md", "SCREENING_CODEBOOK.md"),
        ("07_final_included_pdfs/LOCKED_CORPUS.csv", "INCLUDED_STUDIES.csv"),
        ("08_data_extraction/EXTRACTION_WORKBOOK_SOURCE_OF_TRUTH.csv", "EXTRACTION_TABLE.csv"),
        ("09_synthesis/SLR_SUMMARY_REPORT.xlsx", "SLR_SUMMARY_REPORT.xlsx"),
        ("10_manuscript/figures/PRISMA_2020_flow.png", "PRISMA_2020_flow.png"),
        ("10_manuscript/PRISMA_2020_Report.docx", "PRISMA_2020_Checklist.docx"),
    ]

    copied = []
    stripped_report = []
    for rel_src, rel_dst in candidates:
        src = project_dir / rel_src
        if not src.exists():
            continue
        dst = pub_dir / rel_dst
        if src.suffix.lower() == ".csv":
            dropped = _copy_sanitized_csv(src, dst, forbidden_prefixes)
            if dropped:
                stripped_report.append(f"{rel_dst}: stripped columns {dropped}")
        else:
            shutil.copy2(src, dst)
        copied.append(rel_dst)

    readme_pub = pub_dir / "README_PUBLIC.md"
    readme_pub.write_text(
        f"""# Public Reproducibility Package: {cfg.get('project', {}).get('title', 'SLR Project')}

- Generated: {today_str()}
- License: {pub_cfg.get('license', 'CC BY 4.0')}
- Note: Copyrighted full-text PDFs and private internal operational files are intentionally excluded.

## Included Files
""" + "\n".join(f"- `{f}`" for f in copied) + "\n",
        encoding="utf-8",
    )

    # Leak & hygiene scan pada PUBLIC_PACKAGE
    findings: List[str] = []
    manifest_rows = []
    for p in sorted(pub_dir.rglob("*")):
        if not p.is_file():
            continue
        rel = str(p.relative_to(pub_dir))
        manifest_rows.append({
            "file": rel,
            "bytes": p.stat().st_size,
            "sha256": sha256_file(p),
        })
        if p.suffix.lower() == ".pdf":
            findings.append(f"FORBIDDEN_PDF_IN_PUBLIC: {rel}")
        if p.suffix.lower() in (".csv", ".md", ".txt", ".json", ".yaml", ".yml"):
            txt = p.read_text(encoding="utf-8", errors="replace")
            for pat in forbidden_patterns:
                if pat and pat in txt:
                    findings.append(f"LEAK_PATTERN '{pat}' in {rel}")
        if p.suffix.lower() == ".xlsx" and openpyxl is not None:
            wb = openpyxl.load_workbook(p, data_only=False)
            for ws in wb.worksheets:
                if ws.sheet_state != "visible":
                    findings.append(f"HIDDEN_SHEET '{ws.title}' in {rel}")
                for row in ws.iter_rows():
                    for cell in row:
                        if cell.comment is not None:
                            findings.append(f"CELL_COMMENT in {rel}:{ws.title}!{cell.coordinate}")
                        val = str(cell.value or "")
                        for pat in forbidden_patterns:
                            if pat and pat in val:
                                findings.append(f"LEAK_PATTERN '{pat}' in {rel}:{ws.title}!{cell.coordinate}")

    manifest_csv = project_dir / "12_submission_ready" / "MANIFEST_SHA256.csv"
    write_csv_rows(manifest_csv, ["file", "bytes", "sha256"], manifest_rows)

    m = compute_prisma_metrics(project_dir)
    hard_blockers = list(findings)
    if m["pending_ta"] > 0:
        hard_blockers.append(f"PRISMA_PENDING_TA: {m['pending_ta']}")
    if m["pending_retrieval"] > 0:
        hard_blockers.append(f"PRISMA_PENDING_RETRIEVAL: {m['pending_retrieval']}")
    if m["pending_ft"] > 0:
        hard_blockers.append(f"PRISMA_PENDING_FT: {m['pending_ft']}")

    gate_status = "PASS (READY_FOR_FINAL_VISUAL_QC)" if not hard_blockers else "BLOCKED (PRE-FINAL)"
    qc_report = project_dir / "12_submission_ready" / "FINAL_QC_REPORT.md"
    qc_report.write_text(
        f"""# Final Package QC Report
Generated: {now_iso()}
Gate Status: {gate_status}

## Public Package Inventory ({len(manifest_rows)} files)
""" + "\n".join(f"- `{r['file']}` ({r['bytes']} bytes, sha256 `{r['sha256'][:12]}...`)" for r in manifest_rows) + """

## Sanitized Columns Removed
""" + ("\n".join(f"- {s}" for s in stripped_report) or "- none") + """

## Hard Blockers & Leak Scan Findings
""" + ("\n".join(f"- {b}" for b in hard_blockers) or "- none (0 blockers)") + "\n",
        encoding="utf-8",
    )

    update_project_state(
        project_dir,
        stage_label=f"{gate_status}: Paket publik dirakit ({len(manifest_rows)} berkas).",
        next_gate="Periksa FINAL_QC_REPORT.md dan lakukan visual QC pada PDF/DOCX naskah sebelum submit.",
        counts=m,
        blockers=hard_blockers,
    )
    print(f"[OK] Paket publik dirakit: {pub_dir} ({len(manifest_rows)} berkas)")
    print(f"     Manifest SHA-256 : {manifest_csv}")
    print(f"     QC Report        : {qc_report} -> {gate_status}")
    return 0


# =============================================================================
# Tahap 8: STATUS (ASCII PRISMA Funnel + Gate Check)
# =============================================================================

def cmd_status(args: argparse.Namespace) -> int:
    project_dir = Path(args.project).expanduser().resolve()
    cfg = load_config(project_dir)
    m = compute_prisma_metrics(project_dir)
    title = cfg.get("project", {}).get("title", project_dir.name)
    print(f"Project : {title}")
    print(f"Path    : {project_dir}")
    print("-" * 64)
    print("PRISMA Funnel Snapshot (Official Registers):")
    print(f"  Identified         : {m['identified']:>6}")
    print(f"  - Duplicates       : {m['duplicates']:>6}")
    print(f"  = Screened (T/A)   : {m['screened']:>6}  (excluded: {m['excluded_ta']}, pending: {m['pending_ta']})")
    print(f"  = Reports Sought   : {m['sought']:>6}  (not retrieved: {m['not_retrieved']}, pending: {m['pending_retrieval']})")
    print(f"  = Assessed (FT)    : {m['assessed']:>6}  (excluded: {m['excluded_ft']}, pending: {m['pending_ft']})")
    print(f"  = Included Final   : {m['included']:>6}")
    print("-" * 64)
    state_md = project_dir / "00_protocol_and_management" / "PROJECT_STATE.md"
    if state_md.exists():
        for line in state_md.read_text(encoding="utf-8").splitlines():
            if line.startswith(("Updated:", "## Current stage", "## Next gate")) or line.startswith("- "):
                if any(k in line for k in ("Updated:", "Gate", "Jalankan", "Lengkapi", "Isi", "Periksa", "Selesaikan")):
                    print(line)
    return 0


# =============================================================================
# CLI Entrypoint
# =============================================================================

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="slr_pipeline.py",
        description="Unified Auditable SLR Pipeline (PRISMA 2020, 7 Stages).",
    )
    sub = p.add_subparsers(dest="command", required=True)

    p_init = sub.add_parser("init", help="Tahap 1: Buat struktur folder SLR dan slr_config.yaml")
    p_init.add_argument("-p", "--project", required=True, help="Folder proyek SLR target")
    p_init.add_argument("--title", default="", help="Judul proyek SLR")
    p_init.add_argument("--prefix", default="SLR", help="Prefix canonical ID (default: SLR)")
    p_init.add_argument("--force", action="store_true", help="Timpa berkas templat bila sudah ada")
    p_init.set_defaults(func=cmd_init)

    p_ing = sub.add_parser("ingest", help="Tahap 2: Baca ekspor mentah (.ris/.csv/.tsv/.bib), normalisasi & dedup")
    p_ing.add_argument("-p", "--project", required=True, help="Folder proyek SLR")
    p_ing.add_argument("-i", "--inputs", nargs="*", help="Berkas mentah tambahan untuk disalin ke 02_raw_exports/")
    p_ing.set_defaults(func=cmd_ingest)

    p_tri = sub.add_parser("triage", help="Tahap 3: Buat register screening manusia + opsi AI triage privat")
    p_tri.add_argument("-p", "--project", required=True, help="Folder proyek SLR")
    p_tri.add_argument("--run-ai", action="store_true", help="Jalankan AI prescreening privat ke _private_internal/")
    p_tri.add_argument("--dry-run", action="store_true", help="Validasi prompt & data tanpa panggil API")
    p_tri.add_argument("--limit", type=int, default=0, help="Batasi jumlah rekaman AI triage (untuk uji cepat)")
    p_tri.set_defaults(func=cmd_triage)

    p_ret = sub.add_parser("retrieve", help="Tahap 4: Ledger retrieval, unduh OA legal, validasi PDF & HTML checklist")
    p_ret.add_argument("-p", "--project", required=True, help="Folder proyek SLR")
    p_ret.add_argument("--fetch-oa", action="store_true", help="Cari & unduh OA PDF legal via Unpaywall/Crossref")
    p_ret.add_argument("--verify-pdfs", action="store_true", help="Audit seluruh PDF di 05_full_text_retrieval/pdfs/")
    p_ret.add_argument("--limit", type=int, default=0, help="Batas maksimum unduhan OA dalam satu run")
    p_ret.set_defaults(func=cmd_retrieve)

    p_qc = sub.add_parser("qc", help="Tahap 5: Hitung kappa, log disagreement, cek Crossref, kunci korpus")
    p_qc.add_argument("-p", "--project", required=True, help="Folder proyek SLR")
    p_qc.add_argument("--stage", choices=["screening", "fulltext"], default="fulltext", help="Register yang diaudit")
    p_qc.add_argument("--verify-crossref", action="store_true", help="Verifikasi DOI/judul studi included via Crossref")
    p_qc.add_argument("--lock-corpus", action="store_true", help="Kunci korpus final dan buat workbook ekstraksi")
    p_qc.add_argument("--allow-single-reviewer", action="store_true", help="Izinkan kunci korpus pada alur single-reviewer")
    p_qc.set_defaults(func=cmd_qc)

    p_pr = sub.add_parser("prisma", help="Tahap 6: Hitung PRISMA 2020, diagram PNG, DOCX checklist, Excel & HTML")
    p_pr.add_argument("-p", "--project", required=True, help="Folder proyek SLR")
    p_pr.set_defaults(func=cmd_prisma)

    p_pkg = sub.add_parser("package", help="Tahap 7: Rakit paket publik bersih, scan kebocoran AI/path, SHA-256")
    p_pkg.add_argument("-p", "--project", required=True, help="Folder proyek SLR")
    p_pkg.set_defaults(func=cmd_package)

    p_st = sub.add_parser("status", help="Ringkasan status proyek dan funnel PRISMA ASCII")
    p_st.add_argument("-p", "--project", required=True, help="Folder proyek SLR")
    p_st.set_defaults(func=cmd_status)

    return p


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
