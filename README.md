# Maestro Compliance Workflow

This is a separate, compliance-first workflow for the Word Doc Maestro project.
It does not modify the original `doc_pipeline.py` or its output folders.

The goal is to avoid processing or submitting documents that conflict with the
project rules:

- Submit only `.docx` files.
- Documents must be authentic, human-authored enterprise business documents.
- Documents should be owned by you or explicitly shareable.
- Minimum length is 5 pages; 8+ pages is preferred.
- Public samples, templates, academic papers, open-access papers, marketing
  collateral, and AI-generated filler should not be submitted.
- PII and BII must be manually reviewed and redacted before submission.

## Folder Layout

```text
compliance_workflow/
  maestro_compliance.py
  config.json
  runs/                 # triage reports, created by the app
  review_queue/         # optional copied files for manual review
  approved/             # optional copied files after manual approval
  rejected/             # optional copied files for quarantined inputs
```

## Run Triage

From this folder:

```bash
python maestro_compliance.py triage
```

Or provide an explicit source folder:

```bash
python maestro_compliance.py triage --input ../pdfs/harvested_docs
```

For compliant production work, put owned/shareable source documents under
`source_documents/` and triage that folder:

```bash
python maestro_compliance.py triage --input source_documents
```

By default, obvious non-document files such as `manifest.json` are skipped. Use
`--include-non-docs` if you want them listed in the report.

The app writes a timestamped report under `runs/`. The most important columns are:

- `status`: `CANDIDATE`, `REVIEW`, or `REJECT`
- `decision_reasons`: why the file received that status
- `domain`: Consulting, Data Science, Finance, Legal, Product, or SWE
- `file_type`: detected by file content, not only extension
- `page_count`: best-effort page count
- `privacy_hits`: possible PII/BII categories
- `source_hits`: public-source/template/academic warning signals

## Manual Approval

The app intentionally does not auto-approve files for submission. Use the CSV
report to inspect candidates, verify ownership/right-to-share, check formatting,
and manually redact PII/BII.

Create a manual approval template from a triage report:

```bash
python maestro_compliance.py approval-template --triage-report runs/triage_YYYYMMDD_HHMMSS/triage_report.csv
```

Optionally copy candidate/review files into `review_queue/` for easier manual
inspection:

```bash
python maestro_compliance.py export-review-queue --triage-report runs/triage_YYYYMMDD_HHMMSS/triage_report.csv --limit 50
```

After manual review, create an approval CSV with this shape:

```csv
source_path,approved,reviewer,ownership_confirmed,manual_pii_bii_redacted,formatting_checked,notes
C:\path\to\document.docx,yes,Eugene,yes,yes,yes,owned by contributor and manually redacted
```

Then copy approved files into this app's `approved/` folder:

```bash
python maestro_compliance.py collect-approved --approval-csv my_approval.csv
```

Only files marked `yes` are copied. Non-DOCX files are copied into
`approved/source_needs_conversion/` so they cannot be mistaken for final
submission files.

## Convert Approved Sources

If a manually approved source is a PDF, convert it only after approval:

```bash
python maestro_compliance.py convert-approved
```

This uses LibreOffice (`soffice`) when available and writes converted files into
`approved/converted_pending_manual_review/`. These converted files are not final
until a human checks formatting, page count, and PII/BII again.

## Audit Approved DOCX Files

Run a final automated audit of approved `.docx` files:

```bash
python maestro_compliance.py audit-approved
```

This writes `approved/approved_audit.csv`. A `PASS_AUTOMATED_AUDIT` row still
does not replace manual review; it only means the automated checks did not find
obvious page-count, file-type, AI-risk phrase, or privacy-pattern problems.

## Why This Exists

The previous pipeline was optimized for converting many PDFs. The project rules
require a stricter first step: source compliance. Faster conversion does not help
if the source files are public academic papers, templates, or documents you do
not have the right to share.

The harvested document folder is useful for testing the workflow, but current
triage treats public academic, open-access, NIST/reference, and template-like
sources as rejects because they do not satisfy the project requirement for
authentic enterprise working documents that the contributor owns or may share.

## Git Safety

This folder is designed to be its own Git repository. Generated reports,
approved/review files, and large document payloads are ignored by `.gitignore`.
The harvested source documents remain outside this repository by default.
