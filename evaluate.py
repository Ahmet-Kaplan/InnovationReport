#!/usr/bin/env python3
"""AI-assisted evaluation of TUBITAK 2209 course project submissions.

Two input modes:

1. Text mode: Excel/CSV where each row is a submission and columns are answers.
2. PDF mode (--pdf-dir): Excel export from the course form (e.g. Moodle) that
   contains group metadata and links to uploaded PDFs. You download the PDFs
   into a folder; this script matches them to rows, groups duplicate student
   submissions by group name, extracts the PDF text, and evaluates each group.

Every submission is scored against rubric.json and written to results/ as a
per-group report plus a summary spreadsheet.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import os
import re
import sys
import time
import urllib.parse
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

try:
    import requests
except ImportError:  # pragma: no cover - handled at runtime with a clear message
    requests = None

try:
    import pandas as pd
except ImportError:  # pragma: no cover - handled at runtime with a clear message
    pd = None

BASE_DIR = Path(__file__).resolve().parent

LIMITATION_CUES = re.compile(
    r"\b(however|although|though|but|could be|lacks?|limited|somewhat|vague|"
    r"unclear|not clearly|generic|missing|weak|needs?|should be|partially|"
    r"insufficient|fewer|few|some detail|some sections)\b",
    re.I,
)

# Some submitted PDFs embed fonts whose text layer uses Cyrillic/Greek
# lookalikes for Latin letters (e.g. "Impоrtаncе"). Normalise before matching
# the official section headings.
HOMOGLYPHS = str.maketrans({
    "а": "a", "е": "e", "о": "o", "р": "p", "с": "c", "х": "x", "у": "y",
    "і": "i", "ѕ": "s", "ԁ": "d", "һ": "h", "қ": "k", "м": "m", "н": "h",
    "т": "t", "в": "b", "г": "r", "к": "k", "ќ": "k", "о": "o",
    "ο": "o", "ε": "e", "ρ": "p", "ι": "i", "κ": "k", "ν": "v", "τ": "t",
    "χ": "x", "α": "a", "β": "b",
    "А": "A", "Е": "E", "О": "O", "Р": "P", "С": "C", "Х": "X", "У": "Y",
    "І": "I", "Ѕ": "S", "М": "M", "Н": "H", "Т": "T", "В": "B", "К": "K",
    "Г": "R", "Ο": "O", "Ε": "E", "Ρ": "P", "Ι": "I", "Κ": "K", "Τ": "T",
    "Χ": "X", "Α": "A", "Β": "B",
})


def _alnum(value: str) -> str:
    return re.sub(r"[^a-z0-9]", "", value.translate(HOMOGLYPHS).lower())


def _alias_hit(line_translated: str, line_alnum: str, alias: str, mode: str = "") -> bool:
    if mode == "word":
        return bool(re.search(r"\b" + re.escape(alias) + r"\b", line_translated, re.I))
    normal = _alnum(alias)
    return bool(normal and normal in line_alnum)


def load_format_spec(path: Optional[Path]) -> Optional[Dict[str, Any]]:
    if not path or not path.exists():
        return None
    with open(path, encoding="utf-8") as handle:
        return json.load(handle)


def format_brief(spec: Optional[Dict[str, Any]]) -> str:
    """Compact official-format summary injected into the AI prompt."""
    if not spec:
        return ""
    rules = spec.get("numeric_rules", {})
    abstract = spec.get("abstract", {})
    lines = [
        "OFFICIAL TUBITAK 2209-A 2026 PROPOSAL STRUCTURE "
        "(use this for the 2209 compliance score and criteria C13/C14):",
        f"- SUMMARY/OZET: {abstract.get('min_words', 25)}-{abstract.get('max_words', 450)} words; "
        "must cover scientific quality, method, project management and widespread impact.",
    ]
    for section in spec.get("sections", []):
        minimum = section.get("min_chars", 0)
        suffix = f" (at least {minimum} characters)" if minimum else ""
        lines.append(f"- {section['id']}: {section['english']}{suffix}.")
        for requirement in section.get("requirements", [])[:3]:
            lines.append(f"    * {requirement}.")
    lines.append(
        f"- Numeric rules: project at most {rules.get('max_project_months', 12)} months, "
        f"at least {rules.get('min_work_packages', 1)} work package, "
        f"success criteria sum to {rules.get('success_criteria_total', 100)}."
    )
    lines.append(
        "Score the 2209 compliance score against this official structure; "
        "score C13/C14 against it as well, and score C04/C09/C10/C11 "
        "against the course-specific Business Model Canvas, web app/domain/hosting "
        "and budget additions."
    )
    return "\n".join(lines)


def check_format_compliance(text: str, spec: Optional[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    """Check the submitted document against the official 2209-A structure."""
    if not spec:
        return None
    lines = [line.translate(HOMOGLYPHS) for line in text.splitlines()]
    translated = lines
    normalised = [_alnum(line) for line in lines]

    detected: Dict[str, int] = {}
    for section in spec.get("sections", []):
        for index, (line, normal) in enumerate(zip(translated, normalised)):
            if any(_alias_hit(line, normal, alias, section.get("match", "")) for alias in section.get("aliases", [])):
                detected[section["id"]] = index
                break

    abstract = spec.get("abstract", {})
    abstract_mode = abstract.get("match", "")
    abstract_index = None
    for index, (line, normal) in enumerate(zip(translated, normalised)):
        if any(_alias_hit(line, normal, alias, abstract_mode) for alias in abstract.get("aliases", [])):
            abstract_index = index
            break

    heading_indices = sorted(set(detected.values()) | ({abstract_index} if abstract_index is not None else set()))

    def block_end(index: int) -> int:
        later = [i for i in heading_indices if i > index]
        return later[0] if later else min(len(lines), index + 60)

    def count_chars(index: int) -> int:
        return len("\n".join(lines[index:block_end(index)]).strip())

    issues: List[str] = []
    sections_out: List[Dict[str, Any]] = []
    for section in spec.get("sections", []):
        sid = section["id"]
        index = detected.get(sid)
        minimum = int(section.get("min_chars", 0) or 0)
        chars = count_chars(index) if index is not None else 0
        status = "found"
        if index is None:
            status = "MISSING (optional)" if section.get("optional") else "MISSING"
            if not section.get("optional"):
                issues.append(f"Missing official section {sid}: {section['english']}")
        elif minimum and chars < minimum:
            status = f"SHORT ({chars}/{minimum} chars)"
            issues.append(f"{sid} is only {chars} characters (official minimum {minimum}).")
        sections_out.append({
            "id": sid, "name": section["english"], "status": status, "chars": chars,
        })

    abstract_words = 0
    if abstract_index is None:
        issues.append("Missing SUMMARY/OZET section.")
        abstract_status = "MISSING"
    else:
        block = "\n".join(lines[abstract_index:block_end(abstract_index)])
        abstract_words = len(block.split())
        low = int(abstract.get("min_words", 25))
        high = int(abstract.get("max_words", 450))
        if not (low <= abstract_words <= high):
            issues.append(f"SUMMARY/OZET has {abstract_words} words (official range {low}-{high}).")
            abstract_status = f"OUT OF RANGE ({abstract_words} words)"
        else:
            abstract_status = f"OK ({abstract_words} words)"
    return {
        "abstract": abstract_status,
        "abstract_words": abstract_words,
        "sections": sections_out,
        "issues": issues,
        "found_count": sum(1 for item in sections_out if item["status"] == "found"),
        "total_count": len(sections_out),
    }


DEFAULT_EXCLUDE = re.compile(
    r"^(timestamp|start time|completion time|grade posted time|submission time"
    r"|zaman|tarih|date)|^(points|feedback|total points|quiz feedback)\b",
    re.I,
)
ID_HINTS = [r"group", r"^name$", r"student name", r"isim", r"soyad", r"submitter", r"email", r"e-posta"]


def fail(message: str) -> None:
    print(f"ERROR: {message}", file=sys.stderr)
    sys.exit(1)


# --------------------------------------------------------------------------- #
# Loading
# --------------------------------------------------------------------------- #

def load_rubric(path: Path) -> Dict[str, Any]:
    if not path.exists():
        fail(f"Rubric file not found: {path}")
    with open(path, encoding="utf-8") as handle:
        rubric = json.load(handle)
    criteria = rubric.get("criteria")
    if not criteria:
        fail("The rubric file contains no criteria.")
    seen = set()
    for criterion in criteria:
        if "id" not in criterion or "max_score" not in criterion:
            fail("Every criterion must have an 'id' and a 'max_score'.")
        cid = str(criterion["id"]).upper()
        if cid in seen:
            fail(f"Duplicate criterion id: {cid}")
        seen.add(cid)
        try:
            float(criterion["max_score"])
        except (TypeError, ValueError):
            fail(f"Invalid max_score for {cid}")
    rubric["_total"] = round(sum(float(c["max_score"]) for c in criteria), 2)
    components = rubric.get("components") or []
    rubric["_components"] = {
        str(comp["id"]).upper(): comp for comp in components if "id" in comp
    }
    rubric["_content_scale"] = float(
        next(
            (c.get("max_score", 30) for c in components if str(c.get("id", "")).upper() == "B"),
            30,
        )
    )
    return rubric


def load_config(path: Path) -> Dict[str, Any]:
    if not path.exists():
        fail(
            f"Config file not found: {path}. "
            "Copy config.example.json to config.json and set your API key."
        )
    with open(path, encoding="utf-8") as handle:
        return json.load(handle)


def load_submissions(path: Path, sheet: Optional[str]) -> "pd.DataFrame":
    if pd is None:
        fail("pandas is required. Run: pip install -r requirements.txt")
    if not path.exists():
        fail(f"Input file not found: {path}")
    suffix = path.suffix.lower()
    if suffix in (".csv", ".tsv"):
        separator = "\t" if suffix == ".tsv" else ","
        return pd.read_csv(path, sep=separator, dtype=str).fillna("")
    if sheet:
        return pd.read_excel(path, sheet_name=sheet, dtype=str).fillna("")
    return pd.read_excel(path, dtype=str).fillna("")


def split_list(value: Optional[str]) -> List[str]:
    if not value:
        return []
    return [part.strip() for part in value.split(",") if part.strip()]


# --------------------------------------------------------------------------- #
# Column and name helpers
# --------------------------------------------------------------------------- #

def detect_id_column(columns: List[str], explicit: Optional[str]) -> Optional[str]:
    if explicit:
        if explicit not in columns:
            fail(f"ID column '{explicit}' not found. Available columns: {columns}")
        return explicit
    for pattern in ID_HINTS:
        for column in columns:
            if re.search(pattern, column, re.I):
                return column
    return None


def find_column(columns: List[str], candidates: List[str]) -> Optional[str]:
    for candidate in candidates:
        for column in columns:
            if column.strip().lower() == candidate.lower():
                return column
    for candidate in candidates:
        for column in columns:
            if candidate.lower() in column.lower():
                return column
    return None


def resolve_columns(
    columns: List[str],
    id_column: Optional[str],
    text_columns: List[str],
    exclude_columns: List[str],
) -> List[str]:
    excluded = set(exclude_columns)
    for column in columns:
        if DEFAULT_EXCLUDE.match(column.strip()):
            if column != id_column and column not in text_columns:
                excluded.add(column)
    for column in text_columns:
        if column not in columns:
            fail(f"Text column '{column}' not found. Available columns: {columns}")
    selected = text_columns if text_columns else [c for c in columns if c != id_column and c not in excluded]
    if not selected:
        fail("No text columns selected. Check --text-columns / --exclude-columns.")
    return selected


def normalise_group_name(value: str) -> str:
    translation = str.maketrans({
        "İ": "i", "ı": "i", "Ş": "s", "ş": "s", "Ğ": "g", "ğ": "g",
        "Ü": "u", "ü": "u", "Ö": "o", "ö": "o", "Ç": "c", "ç": "c",
    })
    text = str(value).translate(translation).lower()
    return re.sub(r"[^a-z0-9]", "", text)


# Free hosting providers whose subdomains do NOT count as a purchased domain.
FREE_HOST_SUFFIXES = (
    "onrender.com", "render.com", "vercel.com", "vercel.app", "netlify.app",
    "netlify.com", "netlify.page", "github.io", "gitlab.io", "pages.dev",
    "workers.dev", "lovable.app", "lovable.dev", "herokuapp.com",
    "firebaseapp.com", "web.app", "surge.sh", "glitch.me", "replit.dev",
    "replit.app", "appspot.com", "azurewebsites.net", "cloudflareworkers.com",
    "tinyurl.com", "ngrok.io", "ngrok-free.app", "onrender.com",
)


def classify_url_domain(url: Any) -> Tuple[bool, str]:
    """Return (is_purchased_domain, note) for a submitted project URL."""
    raw = str(url or "").strip()
    if not raw or raw.lower() == "nan":
        return False, "no URL submitted"
    value = raw if "://" in raw else "https://" + raw
    try:
        host = (urllib.parse.urlparse(value).hostname or "").lower().strip().rstrip(".")
    except Exception:  # noqa: BLE001 - malformed URL is just evidence
        return False, f"malformed URL: {raw[:80]}"
    if not host:
        return False, f"no hostname in URL: {raw[:80]}"
    for suffix in FREE_HOST_SUFFIXES:
        if host == suffix or host.endswith("." + suffix):
            return False, f"free hosting subdomain: {host}"
    return True, f"purchased custom domain: {host}"


def domain_result_for_urls(urls: List[str], max_score: float = 10.0) -> Tuple[float, str]:
    """Binary domain score: full points if any submitted URL uses a purchased domain, else 0."""
    urls = [u for u in (urls or []) if u and str(u).lower() != "nan"]
    if not urls:
        return 0.0, "No project URL was submitted; domain requirement not met."
    notes = []
    purchased = False
    for url in urls:
        ok, note = classify_url_domain(url)
        notes.append(note)
        purchased = purchased or ok
    return (max_score if purchased else 0.0), "; ".join(notes)


def build_submission_text(row: "pd.Series", text_columns: List[str]) -> str:
    blocks = []
    for column in text_columns:
        value = row.get(column, "")
        if value is None:
            continue
        text = str(value).strip()
        if not text or text.lower() in ("nan", "n/a", "none", "-"):
            continue
        blocks.append(f"### {column}\n{text}")
    return "\n\n".join(blocks)


def truncate(text: str, max_chars: int) -> str:
    if max_chars and len(text) > max_chars:
        return text[:max_chars] + f"\n\n[TRUNCATED — original was {len(text)} characters]"
    return text


# --------------------------------------------------------------------------- #
# PDF handling
# --------------------------------------------------------------------------- #

def list_pdfs(folder: Path) -> List[Path]:
    if not folder.exists() or not folder.is_dir():
        fail(f"PDF folder not found or not a directory: {folder}")
    return sorted(path for path in folder.rglob("*") if path.suffix.lower() == ".pdf")


def filename_from_url(url: Any) -> str:
    if not url or str(url).strip() in ("nan", ""):
        return ""
    clean = str(url).split("?")[0].split("#")[0].rstrip("/")
    return urllib.parse.unquote(clean.split("/")[-1])


def extract_pdf_text(path: Path) -> str:
    text = ""
    try:
        from pypdf import PdfReader

        reader = PdfReader(str(path))
        text = "\n".join((page.extract_text() or "") for page in reader.pages).strip()
    except Exception as exc:  # noqa: BLE001 - fall back to pdfplumber
        print(f"  NOTE: pypdf could not read {path.name}: {exc}")

    if len(text) < 200:
        try:
            import pdfplumber

            with pdfplumber.open(str(path)) as pdf:
                alternative = "\n".join((page.extract_text() or "") for page in pdf.pages).strip()
            if len(alternative) > len(text):
                text = alternative
        except Exception:  # noqa: BLE001 - optional fallback
            pass

    if not text:
        print(
            f"  WARNING: no selectable text in {path.name}. "
            "It may be a scanned PDF; OCR is required before evaluation."
        )
    return text


def exact_pdf_match(
    row: "pd.Series", pdf_files: List[Path], pdf_column: Optional[str],
) -> Optional[Path]:
    """Match a row only to a PDF whose filename comes from that row's own link."""
    if not pdf_column:
        return None
    target = filename_from_url(row.get(pdf_column, ""))
    if not target:
        return None
    low = target.lower()
    for path in pdf_files:
        if path.name.lower() == low:
            return path
    stem = Path(target).stem.lower()
    for path in pdf_files:
        if path.stem.lower() == stem:
            return path
    return None


def match_pdf_for_row(
    row: "pd.Series",
    pdf_files: List[Path],
    pdf_column: Optional[str],
    name_column: Optional[str],
    group_column: Optional[str],
) -> Optional[Path]:
    target = filename_from_url(row.get(pdf_column, "")) if pdf_column else ""
    if target:
        for path in pdf_files:
            if path.name.lower() == target.lower():
                return path
        target_stem = Path(target).stem.lower()
        for path in pdf_files:
            if path.stem.lower() == target_stem:
                return path
    if name_column:
        for token in str(row.get(name_column, "")).split():
            token_key = normalise_group_name(token)
            if len(token_key) < 4:
                continue
            for path in pdf_files:
                if token_key in normalise_group_name(path.name):
                    return path
    if group_column:
        group_key = normalise_group_name(str(row.get(group_column, "")))
        if group_key:
            for path in pdf_files:
                if group_key in normalise_group_name(path.name):
                    return path
    return None


def _row_timestamp(row: "pd.Series", columns: List[str]) -> float:
    """Return a sortable submission timestamp for a response row, or 0."""
    from datetime import datetime

    for candidate in ("Completion time", "Last modified time", "Start time"):
        column = find_column(columns, [candidate])
        if not column:
            continue
        value = row.get(column)
        if value is None:
            continue
        if hasattr(value, "timestamp"):
            try:
                return float(value.timestamp())
            except Exception:  # noqa: BLE001
                pass
        try:
            return float(value)
        except (TypeError, ValueError):
            pass
        text = str(value).strip()
        if text:
            for fmt in (
                "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
                "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y",
                "%m/%d/%Y %H:%M:%S", "%m/%d/%Y %H:%M", "%m/%d/%Y",
            ):
                try:
                    return datetime.strptime(text, fmt).timestamp()
                except ValueError:
                    continue
            try:
                return datetime.fromisoformat(text).timestamp()
            except ValueError:
                pass
    return 0.0


def build_pdf_tasks(
    dataframe: "pd.DataFrame",
    pdf_dir: Path,
    columns: List[str],
) -> List[Dict[str, Any]]:
    pdf_files = list_pdfs(pdf_dir)
    if not pdf_files:
        fail(f"No PDF files found in {pdf_dir}")
    group_column = find_column(columns, ["Group Name", "Group", "Grup Adı"])
    title_column = find_column(columns, ["Project Title", "Title", "Proje Başlığı"])
    url_column = find_column(columns, ["Your Project URL ( Web site )", "Project URL", "Website"])
    pdf_column = find_column(columns, ["Upload your Project Document ( PDF format)", "Project Document", "PDF"])
    name_column = find_column(columns, ["Name", "Student Name", "İsim"])

    groups: Dict[str, Dict[str, Any]] = {}
    for index, row in dataframe.iterrows():
        raw_group = str(row.get(group_column, "")).strip() if group_column else ""
        group_name = raw_group or f"submission_{index + 1}"
        key = normalise_group_name(group_name) or f"submission{index + 1}"
        if key not in groups:
            groups[key] = {"id": group_name, "members": [], "pdfs": [], "pdf_entries": [], "titles": [], "urls": []}
        groups[key]["members"].append(str(row.get(name_column, "")).strip() if name_column else "")
        if title_column:
            groups[key]["titles"].append(str(row.get(title_column, "")).strip())
        if url_column:
            groups[key]["urls"].append(str(row.get(url_column, "")).strip())
        exact = exact_pdf_match(row, pdf_files, pdf_column)
        match = exact or match_pdf_for_row(row, pdf_files, pdf_column, name_column, group_column)
        if match:
            timestamp = _row_timestamp(row, columns)
            quality = 1 if exact else 0
            entries = groups[key]["pdf_entries"]
            existing = next((e for e in entries if e[1] == match), None)
            if existing is None:
                entries.append([timestamp, match, quality])
            elif (quality, timestamp) > (existing[2], existing[0]):
                existing[0] = timestamp
                existing[2] = quality

    tasks: List[Dict[str, Any]] = []
    for key, group in groups.items():
        metadata_lines = [f"Group name: {group['id']}"]
        titles = sorted({t for t in group["titles"] if t and t.lower() != "nan"})
        if titles:
            metadata_lines.append("Project title(s): " + " | ".join(titles))
        urls = sorted({u for u in group["urls"] if u and u.lower() != "nan"})
        if urls:
            metadata_lines.append("Project website URL(s): " + " | ".join(urls))
        members = sorted({m for m in group["members"] if m and m.lower() != "nan"})
        if members:
            metadata_lines.append("Group members: " + ", ".join(members))
        metadata = "\n".join(metadata_lines)

        entries = sorted(group["pdf_entries"], key=lambda e: (e[2], e[0]), reverse=True)
        if entries:
            chosen = entries[0][1]
            pdf_content = extract_pdf_text(chosen)
            source = chosen.name
            skipped = [p.name for _, p, _ in entries[1:]]
            extra = []
            if skipped:
                extra.append(
                    "NOTE: multiple PDFs were uploaded by this group; the most recently "
                    "submitted file was evaluated and the following were ignored: "
                    + ", ".join(skipped)
                )
        else:
            pdf_content = ""
            source = "no matching PDF (form metadata only)"
            skipped = []
            extra = ["", "WARNING: no uploaded PDF could be matched to this group."]

        submission_text = metadata + "\n\n### PROJECT DOCUMENT TEXT\n" + pdf_content + "\n".join(extra)
        tasks.append({
            "id": group["id"], "text": submission_text, "source": source,
            "skipped": skipped, "urls": urls, "members": members,
        })
    return tasks


# --------------------------------------------------------------------------- #
# Prompting and LLM calls
# --------------------------------------------------------------------------- #

def build_prompt(
    rubric: Dict[str, Any], submission_text: str, language: str = "English",
    format_spec: Optional[Dict[str, Any]] = None,
    format_check: Optional[Dict[str, Any]] = None,
    web_evidence: Optional[Dict[str, Any]] = None,
) -> Tuple[str, str]:
    rubric_data = {
        key: rubric[key]
        for key in ("title", "total_points", "components", "criteria")
        if key in rubric
    }
    rubric_json = json.dumps(rubric_data, ensure_ascii=False, indent=2)
    system = (
        "You are a meticulous and fair evaluator for a university-level "
        "Innovation and Entrepreneurship course. You evaluate student project "
        "proposals written for a TUBITAK 2209 undergraduate research project "
        "application and based on a Business Model Canvas assignment.\n\n"
        "The final grade has four weighted parts: "
        "A = 2209 compliance (score from 0 up to its max_score using the official 2209-A structure), "
        "B = report content (you score criteria C01-C15; their sum is scaled to the report-content maximum by the program), "
        "C = web page content (score from 0 up to its max_score using the website evidence only), and "
        "D = purchased domain (either 0 or its full max_score, computed programmatically, do not score it).\n"
        "Score A, every criterion, and C. Do NOT score B or D and do not include a total_score.\n"
        "Rules:\n"
        "- Score EVERY criterion from 0 up to its max_score using the anchors.\n"
        "- Use only evidence present in the submission or the automated-check evidence. "
        "Do not invent, assume, or reward information that is not actually written.\n"
        "- For compliance_2209, judge how completely and substantively the document "
        "follows the official 2209-A structure (all required sections present and filled, "
        "a valid SUMMARY/OZET, and the numeric rules). Use the programmatic section check "
        "as supporting evidence but make your own judgement about substance.\n"
        "- For web_content, use ONLY the WEB APPLICATION EVIDENCE supplied. If the site "
        "is offline or no working URL was verified, score 0 and say so. Do not reward "
        "features merely claimed in the report unless the evidence confirms them.\n"
        "- If a section is missing or empty, give a low score for the related "
        "criterion and say so in the justification.\n"
        "- Give one or two short, evidence-based sentences per justification.\n"
        "- The score MUST match the justification. Reserve the maximum score "
        "only when the justification contains no limitation at all. If you "
        "write 'however', 'could be more...', 'lacks', 'limited', 'vague', "
        "'not clearly', or any similar weakness, the score MUST be clearly "
        "below the maximum (roughly 60-85% of it).\n"
        f"- Write all justifications and feedback in {language}.\n"
        "- Return ONLY a single valid JSON object. No markdown, no code fences, "
        "no commentary.\n\n"
        "Required JSON schema:\n"
        "{\n"
        '  "compliance_2209": {"score": <number>, "justification": "<reason>"},\n'
        '  "criteria": [\n'
        '    {"id": "C01", "score": <number>, "justification": "<reason>"}\n'
        "  ],\n"
        '  "web_content": {"score": <number>, "justification": "<reason>"},\n'
        '  "overall_feedback": "<2-4 sentences>",\n'
        '  "strengths": ["<strength>", "..."],\n'
        '  "improvements": ["<actionable suggestion>", "..."]\n'
        "}\n"
    )
    evidence_lines: List[str] = []
    if format_check:
        evidence_lines.append("OFFICIAL 2209-A FORMAT CHECK (programmatic evidence for compliance_2209):")
        evidence_lines.append(
            f"- Required sections found: {format_check.get('found_count')}/{format_check.get('total_count')}"
        )
        evidence_lines.append(f"- SUMMARY/OZET: {format_check.get('abstract')}")
        for section in format_check.get("sections", []):
            evidence_lines.append(
                f"  * {section['id']} {section['name']}: {section['status']} ({section['chars']} chars)"
            )
        for issue in format_check.get("issues", []):
            evidence_lines.append(f"  ! {issue}")
    if web_evidence:
        evidence_lines.append("WEB APPLICATION EVIDENCE (sole basis for web_content):")
        evidence_lines.append(f"- Verdict: {web_evidence.get('verdict', 'unknown')}")
        evidence_lines.append(f"- Working URL: {web_evidence.get('working_url') or 'none'}")
        evidence_lines.append(f"- Page title: {web_evidence.get('title') or 'none'}")
        evidence_lines.append(
            f"- Detected features: {', '.join(web_evidence.get('keywords', [])) or 'none'}"
        )
        snippet = str(web_evidence.get("visible_text") or "")[:3000]
        evidence_lines.append(f"- Visible page text: {snippet or 'none'}")
        if not web_evidence.get("working_url"):
            evidence_lines.append("- The site could not be reached, so web_content must be 0.")
    evidence = "\n".join(evidence_lines)
    brief = format_brief(format_spec)
    user = (
        "RUBRIC (components and criteria with scoring anchors):\n"
        f"{rubric_json}\n\n"
        + (f"{brief}\n\n" if brief else "")
        + ("EVIDENCE FROM AUTOMATED CHECKS:\n" + evidence + "\n\n" if evidence else "")
        + "STUDENT SUBMISSION (metadata and project document text):\n"
        f"{submission_text}\n\n"
        "Evaluate this submission now. Return only the JSON object described above."
    )
    return system, user


def extract_text(provider: str, data: Dict[str, Any]) -> str:
    try:
        if provider in ("openai", "openai-compatible", "openrouter", "azure", "ollama"):
            return data["choices"][0]["message"]["content"]
        if provider == "anthropic":
            return "".join(
                block.get("text", "") for block in data.get("content", []) if block.get("type") == "text"
            )
        if provider in ("gemini", "google"):
            return data["candidates"][0]["content"]["parts"][0]["text"]
    except (KeyError, IndexError, TypeError) as exc:
        raise RuntimeError(f"Unexpected LLM response shape: {str(data)[:400]}") from exc
    raise RuntimeError("Could not extract text from the LLM response.")


def call_llm(config: Dict[str, Any], system: str, user: str) -> str:
    if requests is None:
        fail("requests is required. Run: pip install -r requirements.txt")
    provider = str(config.get("provider", "openai")).lower()
    model = config.get("model")
    if not model:
        fail("'model' must be set in config.json")
    api_key = os.environ.get(config.get("api_key_env", "OPENAI_API_KEY"), "")
    temperature = float(config.get("temperature", 0.2))
    max_tokens = int(config.get("max_tokens", 2500))
    timeout = float(config.get("timeout", 120))
    retries = int(config.get("max_retries", 3))

    if provider in ("openai", "openai-compatible", "openrouter", "azure", "ollama"):
        base_url = str(config.get("base_url", "https://api.openai.com/v1")).rstrip("/")
        url = f"{base_url}/chat/completions"
        headers = {"Content-Type": "application/json"}
        if api_key:
            headers["Authorization"] = f"Bearer {api_key}"
        payload: Dict[str, Any] = {
            "model": model,
            "messages": [
                {"role": "system", "content": system},
                {"role": "user", "content": user},
            ],
            "temperature": temperature,
            "max_tokens": max_tokens,
        }
        if config.get("json_mode", True):
            payload["response_format"] = {"type": "json_object"}
    elif provider == "anthropic":
        url = "https://api.anthropic.com/v1/messages"
        headers = {
            "x-api-key": api_key,
            "anthropic-version": "2023-06-01",
            "content-type": "application/json",
        }
        payload = {
            "model": model,
            "max_tokens": max_tokens,
            "temperature": temperature,
            "system": system,
            "messages": [{"role": "user", "content": user}],
        }
    elif provider in ("gemini", "google"):
        key = api_key or str(config.get("api_key", ""))
        url = (
            f"https://generativelanguage.googleapis.com/v1beta/models/"
            f"{model}:generateContent?key={key}"
        )
        headers = {"Content-Type": "application/json"}
        payload = {
            "contents": [{"parts": [{"text": system + "\n\n" + user}]}],
            "generationConfig": {
                "temperature": temperature,
                "maxOutputTokens": max_tokens,
                "responseMimeType": "application/json",
            },
        }
    else:
        fail(f"Unsupported provider: {provider}. See README.md for supported values.")

    last_error: Optional[Exception] = None
    for attempt in range(retries + 1):
        try:
            response = requests.post(url, headers=headers, json=payload, timeout=timeout)
            if response.status_code == 429 or response.status_code >= 500:
                raise RuntimeError(f"HTTP {response.status_code}: {response.text[:200]}")
            response.raise_for_status()
            data = response.json()
            text = extract_text(provider, data)
            if not text.strip():
                raise RuntimeError(
                    "Empty response content — the model may have spent all tokens on reasoning."
                )
            return text
        except Exception as exc:  # noqa: BLE001 - retry on any transport/parse error
            last_error = exc
            if "max_tokens" in payload and "Empty response" in str(exc):
                payload["max_tokens"] = int(payload["max_tokens"]) * 2
            if attempt < retries:
                time.sleep(min(2 ** attempt, 8))
    raise RuntimeError(f"LLM request failed after {retries + 1} attempts: {last_error}")


def parse_llm_json(raw: str) -> Dict[str, Any]:
    text = raw.strip()
    text = re.sub(r"^```(?:json)?\s*", "", text)
    text = re.sub(r"\s*```$", "", text)
    start, end = text.find("{"), text.rfind("}")
    if start < 0 or end <= start:
        raise ValueError("No JSON object found in the LLM response.")
    return json.loads(text[start:end + 1])


# --------------------------------------------------------------------------- #
# Scoring
# --------------------------------------------------------------------------- #

def grade_for(score: float, rubric: Dict[str, Any]) -> Tuple[str, str]:
    bands = sorted(rubric.get("grade_bands", []), key=lambda b: float(b["min"]), reverse=True)
    for band in bands:
        if score >= float(band["min"]):
            return str(band["grade"]), str(band.get("label", ""))
    return "FF", "Fail"


def _component_score(
    parsed: Dict[str, Any], key: str, maximum: float,
    warnings: List[str], default_note: str,
) -> Tuple[float, str]:
    """Read one AI-scored component (score + justification) and clamp it."""
    aliases = {
        "compliance_2209": ("compliance_2209", "format_compliance", "compliance", "a_2209_compliance"),
        "web_content": ("web_content", "web_page_content", "website_content", "c_web_content"),
    }.get(key, (key,))
    item = next((parsed.get(name) for name in aliases if parsed.get(name) is not None), None)
    if item is None:
        warnings.append(f"Missing {key}; score set to 0.")
        return 0.0, default_note
    if isinstance(item, (int, float)):
        score = float(item)
        justification = default_note
    elif isinstance(item, dict):
        try:
            score = float(item.get("score", 0))
        except (TypeError, ValueError):
            score = 0.0
            warnings.append(f"Invalid score for {key}; set to 0.")
        justification = str(item.get("justification", "")).strip() or default_note
    else:
        warnings.append(f"Unexpected value for {key}; score set to 0.")
        return 0.0, default_note
    score = max(0.0, min(maximum, score))
    if score >= maximum and LIMITATION_CUES.search(justification):
        score = round(maximum - 1.0, 2)
        warnings.append(f"{key}: full score reduced because the justification notes a limitation.")
    return round(score, 2), justification


def normalise_result(
    parsed: Dict[str, Any], rubric: Dict[str, Any],
    domain_score: float = 0.0, domain_note: str = "",
) -> Dict[str, Any]:
    by_id: Dict[str, Any] = {}
    for item in parsed.get("criteria", []) or []:
        if isinstance(item, dict) and "id" in item:
            by_id[str(item["id"]).strip().upper()] = item

    scored: List[Dict[str, Any]] = []
    warnings: List[str] = []
    for criterion in rubric["criteria"]:
        cid = str(criterion["id"]).upper()
        maximum = float(criterion["max_score"])
        item = by_id.get(cid)
        if item is None:
            scored.append({
                "id": cid, "name": criterion.get("name", cid), "max_score": maximum,
                "score": 0.0, "justification": "Not evaluated by the model; score set to 0.",
            })
            warnings.append(f"Missing score for {cid}.")
            continue
        try:
            score = float(item.get("score", 0))
        except (TypeError, ValueError):
            score = 0.0
            warnings.append(f"Invalid score for {cid}; set to 0.")
        score = max(0.0, min(maximum, score))
        justification = str(item.get("justification", "")).strip() or "No justification provided."
        if score >= maximum and LIMITATION_CUES.search(justification):
            score = round(maximum - 1.0, 2)
            warnings.append(
                f"{cid}: full score reduced because the justification notes a limitation; please review."
            )
        scored.append({
            "id": cid, "name": criterion.get("name", cid), "max_score": maximum,
            "score": round(score, 2), "justification": justification,
        })

    content_raw = round(sum(item["score"] for item in scored), 2)

    comp_defs = rubric.get("_components", {})
    max_a = float(comp_defs.get("A", {}).get("max_score", 40))
    max_b = float(rubric.get("_content_scale", 30))
    max_c = float(comp_defs.get("C", {}).get("max_score", 15))
    max_d = float(comp_defs.get("D", {}).get("max_score", 15))
    content_max = float(rubric["_total"]) or 100.0

    score_a, just_a = _component_score(
        parsed, "compliance_2209", max_a, warnings,
        "No 2209 compliance judgement was provided.",
    )
    content_scaled = round(content_raw / content_max * max_b, 2) if content_max else 0.0
    score_c, just_c = _component_score(
        parsed, "web_content", max_c, warnings,
        "No web application evidence was provided; the site cannot be credited.",
    )
    score_d = round(max(0.0, min(max_d, float(domain_score or 0))), 2)
    domain_note = (domain_note or "").strip() or "Domain requirement not evaluated."

    components = {
        "A": {
            "id": "A", "name": comp_defs.get("A", {}).get("name", "2209 Compliance"),
            "score": score_a, "max_score": max_a, "justification": just_a,
        },
        "B": {
            "id": "B", "name": comp_defs.get("B", {}).get("name", "Report Content"),
            "score": content_scaled, "max_score": max_b,
            "justification": (
                f"Report criteria scored {content_raw}/{content_max} and scaled to {max_b} points."
            ),
        },
        "C": {
            "id": "C", "name": comp_defs.get("C", {}).get("name", "Web Page Content"),
            "score": score_c, "max_score": max_c, "justification": just_c,
        },
        "D": {
            "id": "D", "name": comp_defs.get("D", {}).get("name", "Purchased Domain"),
            "score": score_d, "max_score": max_d, "justification": domain_note,
        },
    }
    total = round(score_a + content_scaled + score_c + score_d, 2)
    grade, label = grade_for(total, rubric)
    strengths = parsed.get("strengths", []) or []
    improvements = parsed.get("improvements", []) or []
    if isinstance(strengths, str):
        strengths = [strengths]
    if isinstance(improvements, str):
        improvements = [improvements]
    return {
        "criteria": scored,
        "components": components,
        "content_raw": content_raw,
        "total_score": total,
        "total_max": rubric["_total"],
        "grade": grade,
        "grade_label": label,
        "overall_feedback": str(parsed.get("overall_feedback", "")).strip() or "No overall feedback provided.",
        "strengths": [str(s).strip() for s in strengths if str(s).strip()],
        "improvements": [str(s).strip() for s in improvements if str(s).strip()],
        "warnings": warnings,
    }


def mock_evaluate(text: str, rubric: Dict[str, Any]) -> Dict[str, Any]:
    """Deterministic fake evaluation for testing the pipeline without API calls."""
    criteria = []
    for criterion in rubric["criteria"]:
        digest = hashlib.md5(f"{criterion['id']}|{text[:1500]}".encode("utf-8")).hexdigest()
        fraction = 0.35 + (int(digest[:2], 16) / 255.0) * 0.60
        criteria.append({
            "id": criterion["id"],
            "score": round(float(criterion["max_score"]) * fraction, 1),
            "justification": "[MOCK] Deterministic test score, not a real evaluation.",
        })
    return {
        "compliance_2209": {
            "score": 28.0,
            "justification": "[MOCK] Deterministic test score, not a real evaluation.",
        },
        "criteria": criteria,
        "web_content": {
            "score": 14.0,
            "justification": "[MOCK] Deterministic test score, not a real evaluation.",
        },
        "overall_feedback": "[MOCK] Test run. Remove --mock and configure config.json for real AI-assisted scoring.",
        "strengths": ["[MOCK] Pipeline executed successfully."],
        "improvements": ["[MOCK] Run again without --mock to score real submissions."],
    }


def evaluate_one(
    text: str,
    rubric: Dict[str, Any],
    config: Optional[Dict[str, Any]],
    language: str,
    mock: bool,
    format_spec: Optional[Dict[str, Any]] = None,
    format_check: Optional[Dict[str, Any]] = None,
    web_evidence: Optional[Dict[str, Any]] = None,
) -> Tuple[Dict[str, Any], str]:
    raw_response = ""
    if mock:
        parsed = mock_evaluate(text, rubric)
    else:
        assert config is not None
        system, user = build_prompt(rubric, text, language, format_spec, format_check, web_evidence)
        raw_response = call_llm(config, system, user)
        try:
            parsed = parse_llm_json(raw_response)
        except (ValueError, json.JSONDecodeError) as exc:
            raise RuntimeError(f"Could not parse AI response: {exc}\nRaw response:\n{raw_response[:800]}") from exc
    return parsed, raw_response


# --------------------------------------------------------------------------- #
# Output
# --------------------------------------------------------------------------- #

def safe_name(value: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", str(value)).strip("_")
    return cleaned or "submission"


def write_summary_csv(path: Path, records: List[Dict[str, Any]], rubric: Dict[str, Any]) -> None:
    comp_defs = rubric.get("_components", {})
    comp_ids = ("A", "B", "C", "D")
    header = ["Submission", "Group Members", "Source Document", "Duplicates Ignored"]
    header += [f"{cid} {comp_defs.get(cid, {}).get('name', cid)} (0-{comp_defs.get(cid, {}).get('max_score', 0):g})" for cid in comp_ids]
    header += ["Content raw (0-100)"]
    header += [f"{c['id']} {c.get('name', '')} (/{c['max_score']})" for c in rubric["criteria"]]
    header += ["TOTAL", "Grade", "Grade Label", "Overall Feedback", "Strengths", "Improvements", "Warnings"]
    header += ["2209-A Sections Found", "2209-A Format Issues"]
    with open(path, "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(header)
        for record in records:
            result = record["result"]
            scores = {item["id"]: item["score"] for item in result["criteria"]}
            components = result.get("components", {})
            row = [record["id"], " | ".join(record.get("members", [])), record.get("source", ""), " | ".join(record.get("skipped", []))]
            row += [components.get(cid, {}).get("score", 0) for cid in comp_ids]
            row += [result.get("content_raw", 0)]
            row += [scores.get(str(c["id"]).upper(), 0) for c in rubric["criteria"]]
            compliance = record.get("format_compliance") or {}
            row += [
                result["total_score"], result["grade"], result["grade_label"], result["overall_feedback"],
                " | ".join(result["strengths"]), " | ".join(result["improvements"]),
                " | ".join(result["warnings"]),
                f"{compliance.get('found_count', 0)}/{compliance.get('total_count', 0)}"
                if compliance else "",
                " | ".join(compliance.get("issues", [])),
            ]
            writer.writerow(row)


def write_summary_xlsx(csv_path: Path, xlsx_path: Path) -> bool:
    if pd is None:
        return False
    try:
        pd.read_csv(csv_path, encoding="utf-8-sig").to_excel(xlsx_path, index=False)
        return True
    except Exception as exc:  # noqa: BLE001 - convenience output
        print(f"WARNING: could not write {xlsx_path.name}: {exc}")
        return False


def write_report(path: Path, record: Dict[str, Any]) -> None:
    result = record["result"]
    lines = [
        "# Project Evaluation Report", "",
        f"**Submission:** {record['id']}", "",
        f"**Source document:** {record.get('source', 'n/a')}", "",
    ]
    if record.get("skipped"):
        lines += [f"**Duplicate uploads ignored (not evaluated):** {', '.join(record['skipped'])}", ""]
    lines += [
        f"**Total score:** {result['total_score']} / {result['total_max']}", "",
        f"**Grade:** {result['grade']} ({result['grade_label']})", "",
        "## Weighted grade composition", "",
        "| Component | Score | Max | Justification |", "|---|---:|---:|---|",
    ]
    for cid in ("A", "B", "C", "D"):
        item = result.get("components", {}).get(cid)
        if not item:
            continue
        justification = str(item["justification"]).replace("|", "\\|").replace("\n", " ")
        lines.append(
            f"| {cid} {item['name']} | {item['score']} | {item['max_score']} | {justification} |"
        )
    lines += [
        "", f"Report content raw score: {result.get('content_raw', 0)}/100, "
        f"scaled to {result.get('components', {}).get('B', {}).get('max_score', 30)} points.", "",
        "## Rubric breakdown (report content, C01-C15)", "",
        "| Criterion | Score | Max | Justification |", "|---|---:|---:|---|",
    ]
    for item in result["criteria"]:
        justification = str(item["justification"]).replace("|", "\\|").replace("\n", " ")
        lines.append(f"| {item['id']} {item['name']} | {item['score']} | {item['max_score']} | {justification} |")
    lines += ["", "## Overall feedback", "", result["overall_feedback"], "", "## Strengths", ""]
    lines += [f"- {item}" for item in result["strengths"]] or ["- None identified."]
    lines += ["", "## Suggested improvements", ""]
    lines += [f"- {item}" for item in result["improvements"]] or ["- None identified."]
    if result["warnings"]:
        lines += ["", "## Warnings", ""] + [f"- {item}" for item in result["warnings"]]
    compliance = record.get("format_compliance")
    if compliance:
        lines += ["", "## TÜBİTAK 2209-A 2026 format compliance", ""]
        lines += [f"- **Official sections found:** {compliance['found_count']}/{compliance['total_count']}"]
        lines += [f"- **SUMMARY / ÖZET:** {compliance['abstract']}"]
        lines += ["", "| Official section | Status | Characters |", "|---|---|---:|"]
        for section in compliance["sections"]:
            lines.append(f"| {section['id']} {section['name']} | {section['status']} | {section['chars']} |")
        if compliance["issues"]:
            lines += ["", "**Format issues:**", ""] + [f"- {issue}" for issue in compliance["issues"]]
    lines += ["", "---", "", "_AI-assisted evaluation. Please review before assigning final grades._", ""]
    path.write_text("\n".join(lines), encoding="utf-8")


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #

def parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Evaluate TUBITAK 2209 project submissions exported from a course form.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("--input", required=True, help="Path to the .xlsx/.csv/.tsv export of responses.")
    parser.add_argument("--sheet", default=None, help="Worksheet name (Excel only). Defaults to the first sheet.")
    parser.add_argument("--pdf-dir", default=None, help="Folder containing the uploaded project PDFs (PDF mode).")
    parser.add_argument("--config", default=str(BASE_DIR / "config.json"), help="AI provider config file.")
    parser.add_argument("--rubric", default=str(BASE_DIR / "rubric.json"), help="Rubric file.")
    parser.add_argument(
        "--format-spec", default=str(BASE_DIR / "format_2209a.json"),
        help="Official 2209-A format specification file (set to a missing path to disable).",
    )
    parser.add_argument(
        "--web-data", default=None,
        help="JSON from check_websites.py with per-group web evidence (default: <output-dir>/web_data.json).",
    )
    parser.add_argument("--output-dir", default=str(BASE_DIR / "results"), help="Directory for generated reports.")
    parser.add_argument("--id-column", default=None, help="Column containing the group/student name (text mode).")
    parser.add_argument("--text-columns", default=None, help="Comma-separated question columns (text mode).")
    parser.add_argument("--exclude-columns", default=None, help="Comma-separated columns to ignore (text mode).")
    parser.add_argument("--max-chars", type=int, default=70000, help="Maximum submission characters sent to the AI.")
    parser.add_argument("--language", default=None, help="Feedback language; overrides config if set.")
    parser.add_argument("--mock", action="store_true", help="Test the pipeline without calling an AI provider.")
    parser.add_argument("--force", action="store_true", help="Re-evaluate even if a cached result exists.")
    parser.add_argument("--limit", type=int, default=None, help="Evaluate at most this many submissions.")
    parser.add_argument("--list-columns", action="store_true", help="Print the input columns and exit.")
    return parser.parse_args(argv)


def main(argv: Optional[List[str]] = None) -> None:
    args = parse_args(argv)
    rubric = load_rubric(Path(args.rubric))
    format_spec = load_format_spec(Path(args.format_spec))
    dataframe = load_submissions(Path(args.input), args.sheet)
    columns = [str(column) for column in dataframe.columns]

    if args.list_columns:
        print("Columns in the input file:")
        for index, column in enumerate(columns, start=1):
            print(f"  {index:>2}. {column}")
        return

    config = None if args.mock else load_config(Path(args.config))
    if args.pdf_dir:
        tasks = build_pdf_tasks(dataframe, Path(args.pdf_dir), columns)
        print(f"PDF mode: {len(tasks)} distinct group(s) found.")
    else:
        id_column = detect_id_column(columns, args.id_column)
        text_columns = resolve_columns(
            columns, id_column, split_list(args.text_columns), split_list(args.exclude_columns)
        )
        tasks = []
        for index, row in dataframe.iterrows():
            raw_id = str(row[id_column]).strip() if id_column else ""
            group_id = raw_id or f"submission_{index + 1}"
            tasks.append({
                "id": group_id,
                "text": truncate(build_submission_text(row, text_columns), args.max_chars),
                "source": "form answers (text mode)",
            })

    language = args.language or (config or {}).get("feedback_language", "English")
    output_dir = Path(args.output_dir)
    raw_dir = output_dir / "raw"
    report_dir = output_dir / "reports"
    raw_dir.mkdir(parents=True, exist_ok=True)
    report_dir.mkdir(parents=True, exist_ok=True)

    web_data_path = Path(args.web_data) if args.web_data else output_dir / "web_data.json"
    web_by_key: Dict[str, Dict[str, Any]] = {}
    if web_data_path.exists():
        with open(web_data_path, encoding="utf-8") as handle:
            loaded_web = json.load(handle)
        web_by_key = loaded_web.get("groups", loaded_web) if isinstance(loaded_web, dict) else {}
        print(f"Website evidence loaded for {len(web_by_key)} group(s) from {web_data_path}")
    else:
        print(f"WARNING: no website evidence at {web_data_path}; web-content scores will be 0.")

    records: List[Dict[str, Any]] = []
    for position, task in enumerate(tasks, start=1):
        if args.limit is not None and len(records) >= args.limit:
            break
        group_id = task["id"]
        submission_text = truncate(task["text"], args.max_chars)
        compliance = check_format_compliance(task["text"], format_spec)
        group_key = normalise_group_name(group_id)
        web_evidence = web_by_key.get(group_key) or {
            "verdict": "NO EVIDENCE", "working_url": "", "title": "",
            "keywords": [], "visible_text": "",
        }
        domain_score, domain_note = domain_result_for_urls(
            task.get("urls", []),
            float(rubric.get("_components", {}).get("D", {}).get("max_score", 10)),
        )
        if compliance is not None:
            print(
                f"[{group_id}] 2209-A format: {compliance['found_count']}/{compliance['total_count']} "
                f"official sections, SUMMARY {compliance['abstract']}"
                + (f", {len(compliance['issues'])} issue(s)" if compliance["issues"] else "")
            )
        if not submission_text.strip():
            print(f"[{group_id}] WARNING: submission appears to be empty.")

        cache_path = raw_dir / f"{safe_name(group_id)}.json"
        parsed: Optional[Dict[str, Any]] = None
        if cache_path.exists() and not args.force:
            try:
                with open(cache_path, encoding="utf-8") as handle:
                    cached = json.load(handle)
                cached_parsed = cached.get("parsed", {})
                if (
                    cached.get("schema_version") == 2
                    and isinstance(cached_parsed, dict)
                    and "compliance_2209" in cached_parsed
                    and "web_content" in cached_parsed
                ):
                    parsed = cached_parsed
                    print(f"[{group_id}] Using cached result ({cache_path.name}).")
            except (ValueError, OSError):
                parsed = None
        if parsed is None:
            print(f"[{group_id}] Evaluating ({len(submission_text)} characters, source: {task['source']})...")
            parsed, raw_response = evaluate_one(
                submission_text, rubric, config, str(language), args.mock,
                format_spec, compliance, web_evidence,
            )
            cache_path.write_text(
                json.dumps(
                    {
                        "schema_version": 2,
                        "group": group_id,
                        "parsed": parsed,
                        "raw": raw_response,
                        "text_chars": len(submission_text),
                        "source": task["source"],
                        "skipped": task.get("skipped", []),
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                encoding="utf-8",
            )

        result = normalise_result(parsed, rubric, domain_score, domain_note)
        report_path = report_dir / f"{safe_name(group_id)}.md"
        record = {
            "id": group_id, "result": result, "source": task["source"],
            "skipped": task.get("skipped", []), "report": str(report_path),
            "format_compliance": compliance, "web_evidence": web_evidence,
            "members": task.get("members", []),
        }
        write_report(report_path, record)
        records.append(record)
        print(f"[{group_id}] {result['total_score']}/{result['total_max']} -> {result['grade']}")

    if not records:
        print("No submissions were evaluated.")
        return

    summary_csv = output_dir / "evaluation_summary.csv"
    summary_xlsx = output_dir / "evaluation_summary.xlsx"
    write_summary_csv(summary_csv, records, rubric)
    xlsx_written = write_summary_xlsx(summary_csv, summary_xlsx)

    scores = [record["result"]["total_score"] for record in records]
    print("\nDone.")
    print(f"  Evaluated submissions : {len(records)}")
    print(f"  Mean score            : {sum(scores) / len(scores):.1f}")
    print(f"  Score range           : {min(scores)} - {max(scores)}")
    print(f"  Summary CSV           : {summary_csv}")
    if xlsx_written:
        print(f"  Summary XLSX          : {summary_xlsx}")
    print(f"  Detailed reports      : {report_dir}")


if __name__ == "__main__":
    main()
