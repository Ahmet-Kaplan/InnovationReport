#!/usr/bin/env python3
"""Verify that each project's submitted web application is actually online.

Reads the course-form Excel export, finds each group's project URL(s), tests
DNS and HTTP for the apex and www variants, inspects the served page, and
writes a verification report. Results can be appended to the AI evaluation
reports so the website check supports criteria C09 and C11.
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import socket
from pathlib import Path
from typing import Any, Dict, List, Tuple
from urllib.parse import urlparse

import requests

from evaluate import (
    BASE_DIR, classify_url_domain, domain_result_for_urls, find_column,
    load_rubric, load_submissions, normalise_group_name, safe_name,
)

FEATURE_KEYWORDS = [
    "login", "sign in", "sign up", "register", "search", "listing", "price",
    "budget", "expense", "income", "transaction", "dashboard", "profile",
    "message", "category", "filter", "export", "subscription", "add item",
    "post", "sale", "product", "giriş", "kayıt", "işlem", "bütçe", "gelir",
    "gider", "ara", "liste", "fiyat", "mesaj", "kategori", "ekle", "çıkar",
]


def url_variants(raw: str) -> List[str]:
    value = str(raw).strip()
    if not value or value.lower() == "nan":
        return []
    if "://" not in value:
        value = "https://" + value
    parsed = urlparse(value)
    host = parsed.netloc.lower()
    variants = [value]
    if host.startswith("www."):
        apex = value.replace("://www.", "://", 1)
        if apex not in variants:
            variants.append(apex)
    else:
        www = value.replace("://", "://www.", 1)
        if www not in variants:
            variants.append(www)
    return variants


def dns_resolves(host: str) -> bool:
    try:
        socket.getaddrinfo(host, None)
        return True
    except OSError:
        return False


def check_one(url: str, timeout: float) -> Dict[str, Any]:
    result: Dict[str, Any] = {
        "url": url,
        "host": urlparse(url).netloc,
        "dns": dns_resolves(urlparse(url).hostname or ""),
        "status": 0,
        "final_url": "",
        "bytes": 0,
        "title": "",
        "keywords": [],
        "visible_text": "",
        "error": "",
    }
    if not result["dns"]:
        result["error"] = "DNS does not resolve"
        return result
    try:
        response = requests.get(
            url,
            timeout=timeout,
            allow_redirects=True,
            headers={"User-Agent": "Mozilla/5.0 (compatible; CourseProjectEvaluator/1.0)"},
        )
        result["status"] = response.status_code
        result["final_url"] = response.url
        content = response.content
        result["bytes"] = len(content)
        try:
            html = content.decode("utf-8")
        except UnicodeDecodeError:
            html = content.decode(response.encoding or "latin-1", errors="ignore")
        title_match = re.search(r"<title[^>]*>(.*?)</title>", html, re.I | re.S)
        if title_match:
            result["title"] = re.sub(r"\s+", " ", title_match.group(1)).strip()
        visible = re.sub(r"<(script|style)[^>]*>.*?</\1>", " ", html, flags=re.I | re.S)
        visible = re.sub(r"<[^>]+>", " ", visible)
        visible = re.sub(r"\s+", " ", visible).strip()
        result["visible_text"] = visible[:4000]
        visible = visible.lower()
        result["keywords"] = sorted({word for word in FEATURE_KEYWORDS if word in visible})
        if len(result["keywords"]) < 4:
            script_sources = re.findall(r'<script[^>]+src=["\']([^"\']+\.js[^"\']*)["\']', html, re.I)
            for source in script_sources[:2]:
                script_url = requests.compat.urljoin(response.url, source)
                try:
                    bundle = requests.get(
                        script_url, timeout=timeout,
                        headers={"User-Agent": "Mozilla/5.0 (compatible; CourseProjectEvaluator/1.0)"},
                    ).content[:2_000_000].decode("utf-8", errors="ignore").lower()
                    result["keywords"] = sorted(set(result["keywords"]) | {
                        word for word in FEATURE_KEYWORDS if word in bundle
                    })
                except Exception:  # noqa: BLE001 - JS bundle is optional evidence
                    pass
    except Exception as exc:  # noqa: BLE001 - network errors are expected data
        result["error"] = f"{type(exc).__name__}: {exc}"[:180]
    return result


def group_urls(dataframe: Any, columns: List[str]) -> Dict[str, List[str]]:
    group_column = find_column(columns, ["Group Name", "Group", "Grup Adı"])
    url_column = find_column(columns, ["Your Project URL ( Web site )", "Project URL", "Website", "URL"])
    groups: Dict[str, List[str]] = {}
    for index, row in dataframe.iterrows():
        raw_group = str(row.get(group_column, "")).strip() if group_column else ""
        group_id = raw_group or f"submission_{index + 1}"
        key = normalise_group_name(group_id) or f"submission{index + 1}"
        groups.setdefault(key, {"id": group_id, "urls": []})
        raw_url = str(row.get(url_column, "")).strip() if url_column else ""
        if raw_url and raw_url.lower() != "nan" and raw_url not in groups[key]["urls"]:
            groups[key]["urls"].append(raw_url)
    return groups


def verdict_for(checks: List[Dict[str, Any]]) -> Tuple[str, str]:
    working = [c for c in checks if c["status"] == 200]
    if not working:
        reachable = [c for c in checks if c["status"] > 0]
        if reachable:
            return "NOT WORKING", "Site responded but not with HTTP 200."
        return "OFFLINE", "No URL resolved or responded."
    best = working[0]
    host = best["host"].lower()
    apex_failed = any(c["host"].lower() == host.lstrip("www.") and c["status"] == 0 for c in checks)
    if host.startswith("www.") and apex_failed:
        return "LIVE (www only)", "Bare domain fails; only the www subdomain serves the app."
    return "LIVE", f"Serving {best['bytes']} bytes at {best['final_url']}."


def write_csv(path: Path, rows: List[Dict[str, Any]]) -> None:
    header = [
        "Group", "Submitted URLs", "Verdict", "Working URL", "HTTP status",
        "Bytes", "Page title", "Detected app features", "Domain points", "Domain note", "Notes",
    ]
    with open(path, "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(header)
        for row in rows:
            writer.writerow([
                row["group"], " | ".join(row["urls"]), row["verdict"], row["working_url"],
                row["status"], row["bytes"], row["title"], ", ".join(row["keywords"]),
                f"{row.get('domain_score', 0):g}", row.get("domain_note", ""), row["notes"],
            ])


def write_markdown(path: Path, rows: List[Dict[str, Any]]) -> None:
    lines = ["# Project Web Application Verification", ""]
    for row in rows:
        lines += [f"## {row['group']}", "", f"- **Verdict:** {row['verdict']}"]
        lines += [f"- **Submitted URLs:** {', '.join(row['urls']) or 'none'}"]
        lines += [f"- **Working URL:** {row['working_url'] or 'none'}"]
        lines += [f"- **HTTP status:** {row['status'] or 'n/a'}  |  **Size:** {row['bytes'] or 0} bytes"]
        if row["title"]:
            lines += [f"- **Page title:** {row['title']}"]
        if row["keywords"]:
            lines += [f"- **Detected features:** {', '.join(row['keywords'])}"]
        lines += [f"- **Domain points:** {row.get('domain_score', 0):g} — {row.get('domain_note', '')}"]
        lines += [f"- **Notes:** {row['notes']}", ""]
    path.write_text("\n".join(lines), encoding="utf-8")


def append_to_reports(rows: List[Dict[str, Any]], report_dir: Path) -> None:
    marker_start = "<!-- WEBSITE_CHECK_START -->"
    marker_end = "<!-- WEBSITE_CHECK_END -->"
    for row in rows:
        report_path = report_dir / f"{safe_name(row['group'])}.md"
        if not report_path.exists():
            continue
        text = report_path.read_text(encoding="utf-8")
        section = (
            f"{marker_start}\n## Project web application verification\n\n"
            f"- **Verdict:** {row['verdict']}\n"
            f"- **Working URL:** {row['working_url'] or 'none'}\n"
            f"- **Page title:** {row['title'] or 'n/a'}\n"
            f"- **Detected app features:** {', '.join(row['keywords']) or 'none'}\n"
            f"- **Domain points:** {row.get('domain_score', 0):g} — {row.get('domain_note', '')}\n"
            f"- **Notes:** {row['notes']}\n{marker_end}"
        )
        if marker_start in text and marker_end in text:
            before = text.split(marker_start)[0]
            after = text.split(marker_end)[1]
            text = before + section + after
        else:
            text = text.rstrip() + "\n\n" + section + "\n"
        report_path.write_text(text, encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description="Verify submitted project web applications are online.")
    parser.add_argument("--input", default=str(BASE_DIR / "TUBITAK 2209 Project Document.xlsx"))
    parser.add_argument("--sheet", default=None)
    parser.add_argument("--output-dir", default=str(BASE_DIR / "results"))
    parser.add_argument("--timeout", type=float, default=25.0)
    parser.add_argument("--no-append", action="store_true", help="Do not append results to evaluation reports.")
    args = parser.parse_args()

    dataframe = load_submissions(Path(args.input), args.sheet)
    columns = [str(c) for c in dataframe.columns]
    groups = group_urls(dataframe, columns)
    domain_max = float(load_rubric(BASE_DIR / "rubric.json").get("_components", {}).get("D", {}).get("max_score", 10))

    rows: List[Dict[str, Any]] = []
    for key, group in groups.items():
        all_urls: List[str] = []
        for raw in group["urls"]:
            for variant in url_variants(raw):
                if variant not in all_urls:
                    all_urls.append(variant)
        checks = [check_one(url, args.timeout) for url in all_urls]
        verdict, notes = verdict_for(checks)
        working = next((c for c in checks if c["status"] == 200), None)
        domain_value, domain_note = domain_result_for_urls(group["urls"], domain_max)
        rows.append({
            "group": group["id"],
            "urls": group["urls"],
            "verdict": verdict,
            "working_url": working["final_url"] if working else "",
            "status": working["status"] if working else 0,
            "bytes": working["bytes"] if working else 0,
            "title": working["title"] if working else "",
            "keywords": working["keywords"] if working else [],
            "visible_text": working["visible_text"] if working else "",
            "domain_score": domain_value,
            "domain_note": domain_note,
            "notes": notes,
        })
        print(
            f"[{group['id']}] {verdict} | domain {domain_value:g}/{domain_max:g} | "
            f"{working['final_url'] if working else ', '.join(group['urls'])}"
        )

    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    web_payload = {
        "groups": {
            normalise_group_name(row["group"]): {
                "id": row["group"],
                "urls": row["urls"],
                "verdict": row["verdict"],
                "working_url": row["working_url"],
                "title": row["title"],
                "keywords": row["keywords"],
                "visible_text": row["visible_text"],
                "domain_score": row["domain_score"],
                "domain_note": row["domain_note"],
                "notes": row["notes"],
            }
            for row in rows
        }
    }
    (output_dir / "web_data.json").write_text(
        json.dumps(web_payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    write_csv(output_dir / "website_checks.csv", rows)
    write_markdown(output_dir / "website_checks.md", rows)
    if not args.no_append:
        append_to_reports(rows, output_dir / "reports")
    print(f"Written: {output_dir / 'website_checks.csv'}")
    print(f"Written: {output_dir / 'website_checks.md'}")
    print(f"Written: {output_dir / 'web_data.json'}")


if __name__ == "__main__":
    main()
