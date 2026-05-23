#!/usr/bin/env python3
"""
Compliance-first workflow for Word Doc Maestro.

This app reads existing source folders but writes all reports and copied files
inside compliance_workflow/. It is intentionally conservative: automation can
triage, but final submission approval must remain manual.
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import shutil
import subprocess
import sys
import zipfile
from collections import Counter
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Iterable
from xml.etree import ElementTree


APP_DIR = Path(__file__).resolve().parent
CONFIG_PATH = APP_DIR / "config.json"

PDF_MAGIC = b"%PDF-"
ZIP_MAGIC = b"PK\x03\x04"


PRIVACY_PATTERNS = {
    "EMAIL": re.compile(r"\b[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}\b"),
    "PHONE": re.compile(r"(?<!\d)(?:\+?\d{1,3}[-.\s]?)?\(?\d{3}\)?[-.\s]\d{3}[-.\s]\d{4}(?!\d)"),
    "SSN": re.compile(r"\b\d{3}[-\s]\d{2}[-\s]\d{4}\b"),
    "IP_ADDRESS": re.compile(r"\b(?:\d{1,3}\.){3}\d{1,3}\b"),
    "CREDIT_CARD": re.compile(r"\b(?:\d{4}[-\s]){3}\d{4}\b"),
    "BANK_IBAN": re.compile(r"\b[A-Z]{2}\d{2}[A-Z0-9]{4}\d{7}(?:[A-Z0-9]?){0,16}\b", re.I),
    "DATE_OF_BIRTH": re.compile(r"\b(?:DOB|Date\s+of\s+Birth)\s*:\s*\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b", re.I),
    "FINANCIAL_DATA": re.compile(r"\$\s*\d[\d,]*(?:\.\d{1,2})?\s*(?:M|B|K|million|billion|thousand)?\b", re.I),
    "INTERNAL_ID": re.compile(r"\b(?:Project|Ticket|Case|Ref|ID)\s*[:#]\s*[A-Z0-9\-]{4,20}\b", re.I),
}


@dataclass
class Config:
    default_input: Path
    domains: list[str]
    minimum_pages: int
    preferred_minimum_pages: int
    public_source_signals: list[str]
    template_signals: list[str]
    ai_risk_phrases: list[str]


def load_config() -> Config:
    with CONFIG_PATH.open("r", encoding="utf-8") as f:
        raw = json.load(f)
    return Config(
        default_input=(APP_DIR / raw["default_input"]).resolve(),
        domains=list(raw["domains"]),
        minimum_pages=int(raw["minimum_pages"]),
        preferred_minimum_pages=int(raw["preferred_minimum_pages"]),
        public_source_signals=list(raw["public_source_signals"]),
        template_signals=list(raw["template_signals"]),
        ai_risk_phrases=list(raw["ai_risk_phrases"]),
    )


def read_magic(path: Path, length: int = 8) -> bytes:
    try:
        with path.open("rb") as f:
            return f.read(length)
    except OSError:
        return b""


def detect_file_type(path: Path) -> str:
    magic = read_magic(path)
    suffix = path.suffix.lower()
    if magic.startswith(PDF_MAGIC):
        return "pdf"
    if magic.startswith(ZIP_MAGIC):
        try:
            with zipfile.ZipFile(path) as zf:
                names = set(zf.namelist())
                if "[Content_Types].xml" in names and "word/document.xml" in names:
                    return "docx"
        except (OSError, zipfile.BadZipFile):
            pass
        return "zip"
    if suffix == ".json":
        return "json"
    if suffix in {".txt", ".md", ".csv"}:
        return suffix.lstrip(".")
    return "unknown"


def discover_files(input_root: Path) -> Iterable[Path]:
    for path in input_root.rglob("*"):
        if not path.is_file():
            continue
        if path.name.startswith("~$"):
            continue
        yield path


def infer_domain(path: Path, input_root: Path, domains: list[str]) -> str:
    try:
        rel_parts = path.relative_to(input_root).parts
    except ValueError:
        rel_parts = path.parts
    normalized = {d.lower(): d for d in domains}
    for part in rel_parts:
        hit = normalized.get(part.lower())
        if hit:
            return hit
    return "UNKNOWN"


def pdf_page_count(path: Path) -> int:
    try:
        from pypdf import PdfReader  # type: ignore

        reader = PdfReader(str(path))
        return len(reader.pages)
    except Exception:
        pass

    try:
        data = path.read_bytes()
    except OSError:
        return -1

    # Fallback heuristic. It is not perfect, but good enough for triage when
    # pypdf is unavailable.
    pages = re.findall(rb"/Type\s*/Page\b", data)
    return len(pages) if pages else -1


def docx_page_count(path: Path) -> int:
    try:
        with zipfile.ZipFile(path) as zf:
            with zf.open("docProps/app.xml") as f:
                root = ElementTree.parse(f).getroot()
        for elem in root.iter():
            if elem.tag.endswith("Pages") and elem.text and elem.text.isdigit():
                return int(elem.text)
    except Exception:
        return -1
    return -1


def docx_text_sample(path: Path, max_chars: int = 25000) -> str:
    try:
        with zipfile.ZipFile(path) as zf:
            with zf.open("word/document.xml") as f:
                root = ElementTree.parse(f).getroot()
        texts = []
        for elem in root.iter():
            if elem.tag.endswith("}t") and elem.text:
                texts.append(elem.text)
                if sum(len(t) for t in texts) >= max_chars:
                    break
        return " ".join(texts)[:max_chars]
    except Exception:
        return ""


def pdf_text_sample(path: Path, max_pages: int = 3, max_chars: int = 25000) -> str:
    try:
        from pypdf import PdfReader  # type: ignore

        reader = PdfReader(str(path))
        chunks = []
        for page in reader.pages[:max_pages]:
            chunks.append(page.extract_text() or "")
            if sum(len(c) for c in chunks) >= max_chars:
                break
        return "\n".join(chunks)[:max_chars]
    except Exception:
        return ""


def normalize_for_scan(path: Path, text_sample: str) -> str:
    return f"{path.name}\n{text_sample}".lower().replace("-", "_").replace(" ", "_")


def find_signal_hits(scan_text: str, signals: list[str]) -> list[str]:
    hits = []
    for signal in signals:
        normalized = signal.lower().replace("-", "_").replace(" ", "_")
        if normalized in scan_text:
            hits.append(signal)
    return sorted(set(hits))


def find_privacy_hits(text_sample: str) -> list[str]:
    if not text_sample:
        return []
    hits = []
    for name, pattern in PRIVACY_PATTERNS.items():
        count = len(pattern.findall(text_sample))
        if count:
            hits.append(f"{name}({count})")
    return hits


def classify_record(
    *,
    file_type: str,
    extension: str,
    page_count: int,
    domain: str,
    source_hits: list[str],
    template_hits: list[str],
    ai_hits: list[str],
    privacy_hits: list[str],
    cfg: Config,
) -> tuple[str, list[str]]:
    reject_reasons = []
    review_reasons = []

    if domain == "UNKNOWN":
        review_reasons.append("domain_not_recognized")

    if file_type not in {"pdf", "docx"}:
        reject_reasons.append("not_pdf_or_docx_source")

    if source_hits:
        reject_reasons.append("public_or_academic_source_signal")

    if template_hits:
        reject_reasons.append("template_or_sample_signal")

    if page_count == -1:
        review_reasons.append("page_count_unknown")
    elif page_count < cfg.minimum_pages:
        reject_reasons.append(f"under_{cfg.minimum_pages}_pages")
    elif page_count < cfg.preferred_minimum_pages:
        review_reasons.append(f"borderline_{cfg.minimum_pages}_to_{cfg.preferred_minimum_pages - 1}_pages")

    if file_type != "docx":
        review_reasons.append("not_final_docx_needs_conversion_after_approval")

    if extension.lower() not in {".pdf", ".docx"}:
        review_reasons.append("extension_missing_or_truncated")

    if privacy_hits:
        review_reasons.append("manual_pii_bii_review_required")

    if ai_hits:
        review_reasons.append("ai_generated_content_risk")

    if reject_reasons:
        return "REJECT", reject_reasons + review_reasons
    if review_reasons:
        return "REVIEW", review_reasons
    return "CANDIDATE", ["manual_ownership_and_quality_review_required"]


def triage(
    input_root: Path,
    output_root: Path,
    limit: int | None = None,
    include_non_docs: bool = False,
) -> Path:
    cfg = load_config()
    input_root = input_root.resolve()
    output_root.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    run_dir = output_root / f"triage_{timestamp}"
    run_dir.mkdir(parents=True, exist_ok=True)
    report_path = run_dir / "triage_report.csv"
    summary_path = run_dir / "summary.json"

    rows = []
    counts = Counter()

    files = list(discover_files(input_root))
    if limit is not None:
        files = files[:limit]

    for index, path in enumerate(files, start=1):
        file_type = detect_file_type(path)
        if file_type not in {"pdf", "docx"} and not include_non_docs:
            counts["SKIPPED_NON_DOC_SOURCE"] += 1
            continue

        domain = infer_domain(path, input_root, cfg.domains)

        if file_type == "pdf":
            page_count = pdf_page_count(path)
            text_sample = pdf_text_sample(path)
        elif file_type == "docx":
            page_count = docx_page_count(path)
            text_sample = docx_text_sample(path)
        else:
            page_count = -1
            text_sample = ""

        scan_text = normalize_for_scan(path, text_sample)
        source_hits = find_signal_hits(scan_text, cfg.public_source_signals)
        template_hits = find_signal_hits(scan_text, cfg.template_signals)
        ai_hits = find_signal_hits(scan_text, cfg.ai_risk_phrases)
        privacy_hits = find_privacy_hits(text_sample)

        status, reasons = classify_record(
            file_type=file_type,
            extension=path.suffix,
            page_count=page_count,
            domain=domain,
            source_hits=source_hits,
            template_hits=template_hits,
            ai_hits=ai_hits,
            privacy_hits=privacy_hits,
            cfg=cfg,
        )

        counts[status] += 1
        counts[f"type:{file_type}"] += 1
        counts[f"domain:{domain}"] += 1

        rows.append(
            {
                "index": index,
                "status": status,
                "domain": domain,
                "file_type": file_type,
                "extension": path.suffix,
                "page_count": page_count,
                "size_kb": round(path.stat().st_size / 1024, 1),
                "decision_reasons": " | ".join(reasons),
                "source_hits": " | ".join(source_hits),
                "template_hits": " | ".join(template_hits),
                "ai_hits": " | ".join(ai_hits),
                "privacy_hits": " | ".join(privacy_hits),
                "source_path": str(path),
                "relative_path": str(path.relative_to(input_root)),
            }
        )

        if index % 100 == 0:
            print(f"triaged {index}/{len(files)} files...")

    fieldnames = [
        "index",
        "status",
        "domain",
        "file_type",
        "extension",
        "page_count",
        "size_kb",
        "decision_reasons",
        "source_hits",
        "template_hits",
        "ai_hits",
        "privacy_hits",
        "source_path",
        "relative_path",
    ]
    with report_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

    summary = {
        "input_root": str(input_root),
        "report_path": str(report_path),
        "total_files": len(rows),
        "counts": dict(counts),
        "note": "Automation triage only. Manual ownership, quality, formatting, and PII/BII review are still required.",
    }
    summary_path.write_text(json.dumps(summary, indent=2), encoding="utf-8")

    print(f"report: {report_path}")
    print(f"summary: {summary_path}")
    print(f"counts: {dict(counts)}")
    return report_path


def read_csv_rows(path: Path) -> list[dict[str, str]]:
    with path.open("r", newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def write_csv_rows(path: Path, rows: list[dict[str, object]], fieldnames: list[str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def parse_statuses(value: str) -> set[str]:
    return {item.strip().upper() for item in value.split(",") if item.strip()}


def safe_copy_into(source: Path, target_root: Path, label: str) -> Path:
    target_dir = target_root / label
    target_dir.mkdir(parents=True, exist_ok=True)
    target = target_dir / source.name
    if target.exists():
        stem = target.stem
        suffix = target.suffix
        counter = 2
        while target.exists():
            target = target_dir / f"{stem}_{counter}{suffix}"
            counter += 1
    shutil.copy2(source, target)
    return target


def create_approval_template(
    triage_report: Path,
    output_path: Path,
    statuses: set[str],
    limit: int | None = None,
) -> None:
    rows = []
    for row in read_csv_rows(triage_report):
        if row.get("status", "").upper() not in statuses:
            continue
        rows.append(
            {
                "source_path": row.get("source_path", ""),
                "approved": "",
                "reviewer": "",
                "ownership_confirmed": "",
                "manual_pii_bii_redacted": "",
                "formatting_checked": "",
                "notes": row.get("decision_reasons", ""),
            }
        )
        if limit is not None and len(rows) >= limit:
            break

    write_csv_rows(
        output_path,
        rows,
        [
            "source_path",
            "approved",
            "reviewer",
            "ownership_confirmed",
            "manual_pii_bii_redacted",
            "formatting_checked",
            "notes",
        ],
    )
    print(f"approval template rows: {len(rows)}")
    print(f"approval template: {output_path}")


def export_review_queue(
    triage_report: Path,
    output_root: Path,
    statuses: set[str],
    limit: int | None = None,
) -> None:
    output_root.mkdir(parents=True, exist_ok=True)
    copied_rows = []
    skipped_missing = 0

    for row in read_csv_rows(triage_report):
        if row.get("status", "").upper() not in statuses:
            continue
        source_value = row.get("source_path", "")
        if not source_value:
            continue
        source = Path(source_value)
        if not source.exists():
            skipped_missing += 1
            continue

        domain = row.get("domain") or "UNKNOWN"
        status = row.get("status") or "UNKNOWN"
        destination = safe_copy_into(source, output_root, f"{status.lower()}_{domain}")
        copied_rows.append({**row, "review_copy": str(destination)})
        if limit is not None and len(copied_rows) >= limit:
            break

    manifest_path = output_root / "review_queue_manifest.csv"
    if copied_rows:
        fieldnames = list(copied_rows[0].keys())
        write_csv_rows(manifest_path, copied_rows, fieldnames)

    print(f"review files copied: {len(copied_rows)}")
    print(f"missing sources skipped: {skipped_missing}")
    print(f"review queue: {output_root}")


def collect_approved(approval_csv: Path, approved_root: Path) -> None:
    approved_root.mkdir(parents=True, exist_ok=True)
    copied = 0
    needs_conversion = 0
    rejected_by_guardrails = 0
    report_rows = []

    with approval_csv.open("r", newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        required = {"source_path", "approved"}
        missing = required - set(reader.fieldnames or [])
        if missing:
            raise SystemExit(f"approval CSV missing columns: {', '.join(sorted(missing))}")

        for row in reader:
            if row.get("approved", "").strip().lower() not in {"yes", "y", "true", "1"}:
                continue
            guardrails = {
                "ownership_confirmed": row.get("ownership_confirmed", "").strip().lower(),
                "manual_pii_bii_redacted": row.get("manual_pii_bii_redacted", "").strip().lower(),
                "formatting_checked": row.get("formatting_checked", "").strip().lower(),
            }
            missing_guardrails = [
                name
                for name, value in guardrails.items()
                if value not in {"yes", "y", "true", "1"}
            ]
            if missing_guardrails:
                rejected_by_guardrails += 1
                report_rows.append(
                    {
                        "source_path": row.get("source_path", ""),
                        "status": "SKIPPED",
                        "destination": "",
                        "reason": "missing_manual_guardrails: " + "|".join(missing_guardrails),
                    }
                )
                continue

            source = Path(row["source_path"]).resolve()
            if not source.exists():
                print(f"missing approved source: {source}", file=sys.stderr)
                continue

            file_type = detect_file_type(source)
            if file_type == "docx":
                destination = safe_copy_into(source, approved_root, "final_docx")
                copied += 1
            else:
                destination = safe_copy_into(source, approved_root, "source_needs_conversion")
                needs_conversion += 1

            report_rows.append(
                {
                    "source_path": str(source),
                    "status": "COPIED",
                    "destination": str(destination),
                    "reason": "final_docx" if file_type == "docx" else "source_needs_conversion",
                }
            )

    report_path = approved_root / "collection_report.csv"
    write_csv_rows(report_path, report_rows, ["source_path", "status", "destination", "reason"])
    print(f"approved docx copied: {copied}")
    print(f"approved sources needing conversion copied: {needs_conversion}")
    print(f"approved rows skipped by guardrails: {rejected_by_guardrails}")
    print(f"collection report: {report_path}")


def convert_with_libreoffice(source: Path, output_dir: Path, timeout: int) -> tuple[bool, str, Path | None]:
    output_dir.mkdir(parents=True, exist_ok=True)
    expected = output_dir / f"{source.stem}.docx"
    if expected.exists() and expected.stat().st_size > 0:
        return True, "already_exists", expected

    try:
        result = subprocess.run(
            [
                "soffice",
                "--headless",
                "--convert-to",
                "docx",
                "--outdir",
                str(output_dir),
                str(source),
            ],
            capture_output=True,
            text=True,
            timeout=timeout,
        )
    except FileNotFoundError:
        return False, "libreoffice_soffice_not_found", None
    except subprocess.TimeoutExpired:
        return False, f"timeout_{timeout}s", None
    except Exception as exc:
        return False, f"conversion_error: {exc}", None

    if result.returncode == 0 and expected.exists():
        return True, "libreoffice", expected

    message = (result.stderr or result.stdout or "unknown conversion failure").strip()
    return False, message[:300], None


def convert_approved_sources(source_root: Path, output_root: Path, timeout: int = 180) -> None:
    source_root = source_root.resolve()
    output_root.mkdir(parents=True, exist_ok=True)
    rows = []

    sources = [p for p in source_root.rglob("*") if p.is_file()]
    for source in sources:
        file_type = detect_file_type(source)
        if file_type == "docx":
            destination = safe_copy_into(source, output_root, "final_docx_from_source")
            rows.append(
                {
                    "source_path": str(source),
                    "status": "COPIED_DOCX",
                    "method": "copy",
                    "output_path": str(destination),
                    "error": "",
                }
            )
            continue
        if file_type != "pdf":
            rows.append(
                {
                    "source_path": str(source),
                    "status": "SKIPPED",
                    "method": "",
                    "output_path": "",
                    "error": f"unsupported_file_type:{file_type}",
                }
            )
            continue

        rel_parent = source.parent.relative_to(source_root) if source.parent != source_root else Path(".")
        output_dir = output_root / "converted_pending_manual_review" / rel_parent
        ok, method, converted = convert_with_libreoffice(source, output_dir, timeout)
        rows.append(
            {
                "source_path": str(source),
                "status": "OK" if ok else "FAIL",
                "method": method if ok else "",
                "output_path": str(converted) if converted else "",
                "error": "" if ok else method,
            }
        )

    report_path = output_root / "conversion_report.csv"
    write_csv_rows(report_path, rows, ["source_path", "status", "method", "output_path", "error"])
    print(f"sources inspected: {len(rows)}")
    print(f"converted/copied: {sum(1 for r in rows if r['status'] in {'OK', 'COPIED_DOCX'})}")
    print(f"conversion report: {report_path}")


def audit_docx_folder(input_root: Path, output_path: Path) -> None:
    cfg = load_config()
    rows = []
    for path in input_root.rglob("*"):
        if not path.is_file():
            continue
        file_type = detect_file_type(path)
        text_sample = docx_text_sample(path) if file_type == "docx" else ""
        page_count = docx_page_count(path) if file_type == "docx" else -1
        privacy_hits = find_privacy_hits(text_sample)
        scan_text = normalize_for_scan(path, text_sample)
        ai_hits = find_signal_hits(scan_text, cfg.ai_risk_phrases)

        issues = []
        if file_type != "docx":
            issues.append("not_docx")
        if page_count == -1:
            issues.append("page_count_unknown")
        elif page_count < cfg.minimum_pages:
            issues.append(f"under_{cfg.minimum_pages}_pages")
        elif page_count < cfg.preferred_minimum_pages:
            issues.append(f"borderline_{cfg.minimum_pages}_to_{cfg.preferred_minimum_pages - 1}_pages")
        if privacy_hits:
            issues.append("possible_pii_bii_remaining")
        if ai_hits:
            issues.append("ai_risk_phrase")

        rows.append(
            {
                "status": "REVIEW" if issues else "PASS_AUTOMATED_AUDIT",
                "issues": " | ".join(issues),
                "file_type": file_type,
                "page_count": page_count,
                "privacy_hits": " | ".join(privacy_hits),
                "ai_hits": " | ".join(ai_hits),
                "path": str(path),
            }
        )

    write_csv_rows(
        output_path,
        rows,
        ["status", "issues", "file_type", "page_count", "privacy_hits", "ai_hits", "path"],
    )
    print(f"audited files: {len(rows)}")
    print(f"review needed: {sum(1 for r in rows if r['status'] == 'REVIEW')}")
    print(f"audit report: {output_path}")


def build_parser() -> argparse.ArgumentParser:
    cfg = load_config()
    parser = argparse.ArgumentParser(description="Compliance-first Maestro workflow")
    sub = parser.add_subparsers(dest="command", required=True)

    triage_parser = sub.add_parser("triage", help="Create compliance triage report")
    triage_parser.add_argument("--input", default=str(cfg.default_input), help="Source folder to scan")
    triage_parser.add_argument("--output", default=str(APP_DIR / "runs"), help="Folder for reports")
    triage_parser.add_argument("--limit", type=int, default=None, help="Optional file limit for smoke tests")
    triage_parser.add_argument(
        "--include-non-docs",
        action="store_true",
        help="Include non-PDF/non-DOCX files in the report instead of skipping them",
    )

    template_parser = sub.add_parser("approval-template", help="Create a manual approval CSV from triage")
    template_parser.add_argument("--triage-report", required=True, help="Path to triage_report.csv")
    template_parser.add_argument("--output", default=str(APP_DIR / "approval_template.csv"))
    template_parser.add_argument("--statuses", default="CANDIDATE,REVIEW", help="Comma-separated statuses to include")
    template_parser.add_argument("--limit", type=int, default=None)

    review_parser = sub.add_parser("export-review-queue", help="Copy selected triage files for manual review")
    review_parser.add_argument("--triage-report", required=True, help="Path to triage_report.csv")
    review_parser.add_argument("--output", default=str(APP_DIR / "review_queue"))
    review_parser.add_argument("--statuses", default="CANDIDATE,REVIEW", help="Comma-separated statuses to copy")
    review_parser.add_argument("--limit", type=int, default=None)

    collect_parser = sub.add_parser("collect-approved", help="Copy manually approved files into approved/")
    collect_parser.add_argument("--approval-csv", required=True, help="CSV with source_path,approved,notes")
    collect_parser.add_argument("--output", default=str(APP_DIR / "approved"), help="Approved output folder")

    convert_parser = sub.add_parser("convert-approved", help="Convert approved PDF sources to DOCX for manual review")
    convert_parser.add_argument(
        "--source",
        default=str(APP_DIR / "approved" / "source_needs_conversion"),
        help="Folder of manually approved non-DOCX sources",
    )
    convert_parser.add_argument("--output", default=str(APP_DIR / "approved"))
    convert_parser.add_argument("--timeout", type=int, default=180)

    audit_parser = sub.add_parser("audit-approved", help="Audit final DOCX files before submission")
    audit_parser.add_argument("--input", default=str(APP_DIR / "approved" / "final_docx"))
    audit_parser.add_argument("--output", default=str(APP_DIR / "approved" / "approved_audit.csv"))

    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    if args.command == "triage":
        triage(Path(args.input), Path(args.output), args.limit, args.include_non_docs)
    elif args.command == "approval-template":
        create_approval_template(
            Path(args.triage_report),
            Path(args.output),
            parse_statuses(args.statuses),
            args.limit,
        )
    elif args.command == "export-review-queue":
        export_review_queue(
            Path(args.triage_report),
            Path(args.output),
            parse_statuses(args.statuses),
            args.limit,
        )
    elif args.command == "collect-approved":
        collect_approved(Path(args.approval_csv), Path(args.output))
    elif args.command == "convert-approved":
        convert_approved_sources(Path(args.source), Path(args.output), args.timeout)
    elif args.command == "audit-approved":
        audit_docx_folder(Path(args.input), Path(args.output))
    else:
        parser.error("unknown command")


if __name__ == "__main__":
    main()
