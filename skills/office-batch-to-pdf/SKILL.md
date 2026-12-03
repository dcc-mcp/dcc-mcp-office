---
name: office-batch-to-pdf
description: "Batch-convert local PPTX/DOCX/XLSX files to high-fidelity PDF through the Office COM sidecar. Graph conversion is planned, not implemented. Open XML performs preflight only — it never claims to render PDF."
license: "MIT"
compatibility: "Windows, Office 2019+ / Microsoft 365; Graph connector is not implemented"
metadata:
  dcc-mcp:
    dcc: office
    version: "0.1.0"
    tags: ["office", "convert", "pdf", "batch", "job"]
    capabilities:
      - office.batch.convert
      - office.job.get
      - office.job.cancel
      - office.document.validate
---

# office-batch-to-pdf

Batch-convert office documents to PDF with per-file validation and a full
artifact report (proposal §15.1).

## Input contract

- `inputs` — array of file paths or simple `*`, `?`, `**/` globs
- `target_format` — "pdf"
- `backend` — "auto" | "desktop_com" locally; "graph" is routed by the
  gateway when the Phase 3 connector is available; "openxml" is rejected for
  PDF rendering
- `output_directory` — destination directory
- `overwrite` — "versioned" | "fail" | "overwrite"
- `validation` — e.g. ["output_openable", "non_empty", "page_count_reasonable"]

## Planning steps

1. Resolve inputs → inspect formats (Open XML preflight).
2. Select backend per file: local + high fidelity → COM native export.
   Graph conversion for OneDrive/SharePoint is planned but unavailable;
   unsupported requests need an explicit error, never a silent substitute.
3. Submit as one Job (`office.batch.convert`); the immediate result has
   `backend: "job"`, `job_id`, and `phase`. Poll `office.job.get` until a
   terminal phase and read the command result from its `result` field.
4. Validate PDFs; publish artifacts.

## Provider choice

Local files: `desktop_com`. The `graph` connector is a placeholder and does
not currently convert cloud files. Open XML is preflight only. Unsupported
formats return `OFFICE_CAPABILITY_UNSUPPORTED` with a reason.

## Safety confirmation

- Read-only conversion → no confirmation required.
- Overwriting existing outputs in `versioned` mode → automatic
  (never overwrites originals); `overwrite.original` → checkpoint +
  confirm policy.

## Validation rules

- output openable, non-empty, page-count reasonable;
- per-file result in the job report (ok / error / warnings / backend used).

## Failure compensation

- Per-file failures do not abort the job → `partially_succeeded`.
- `office.job.cancel` only requests cancellation; poll until `cancelled`.
  The Host stops at the next file boundary and never interrupts a COM write
  halfway through an item.
- Busy/timeout → auto-retry (policy-defined); modal dialog → report and wait.
- Determinable failures surface `OFFICE_PARTIAL_SUCCESS` with the item list.

## Artifact naming

- Mirror tree: `<output>/<relative-path>.pdf`
- Versioned overwrite: `.v2.pdf`, `.v3.pdf` (never clobber).

## Agent-visible summary

The job result lists: files converted, files failed (with reason), warnings,
artifact paths + sha256, backend per file, and whether human review is needed.
