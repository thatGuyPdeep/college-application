# Error Handling & Logging

The batch must **never crash** on a single bad PDF. Failures are logged, quarantined when useful, and summarized at the end.

## Failure Modes

| Error | Cause | Behavior |
|-------|--------|----------|
| Unreadable / corrupted PDF | Invalid file, password, broken xref | Log error; skip file; continue |
| Empty / insufficient text | Scan-only PDF | Log `insufficient_text_ocr_required`; skip; continue |
| LLM timeout | Network / provider latency | Retry with backoff up to `LLM_MAX_RETRIES`; then fail file |
| LLM rate limit | 429 / quota | Retry with longer backoff; then fail file |
| Invalid JSON | Model returned non-JSON | Save raw response under `data/output/errors/`; continue |
| Pydantic validation failure | Wrong shape/types | Save raw JSON; log validation errors; continue |
| Missing fields | Partial form | **Not an error** if schema allows `null` / `[]` |
| CSV write failure | Disk full / locked file | Fail the **export step** after processing (hard fail for write); applicants already in memory — log clearly |
| Config / missing API key | Bad `.env` | Fail **startup** before processing (hard fail) |

## Quarantine Layout

```
data/output/errors/
  {pdf_stem}__invalid.json      # raw LLM body
  {pdf_stem}__validation.txt    # optional human-readable Pydantic errors
```

Also maintain a machine-readable run summary, e.g. `data/output/run_summary.json` (optional in v1).

## Logging Requirements

Use Python `logging` (not `print` for operational messages).

| Event | Level |
|-------|-------|
| Application startup / config loaded (no secrets) | INFO |
| Each PDF start / success | INFO |
| PDF extraction duration | DEBUG or INFO |
| LLM call duration | INFO |
| Validation errors | WARNING |
| Retries | WARNING |
| Failed file final | ERROR |
| Export complete + path | INFO |
| Unexpected exception | EXCEPTION / ERROR with stack |

Support `LOG_LEVEL=INFO|DEBUG` via env.

Handlers:

- Console (INFO+)
- Optional rotating file under `data/output/logs/app.log`

## Progress & Summary

CLI / pipeline end state:

```text
PDFs found: N
Successful: S
Failed: F
Elapsed: Hh Mm Ss
CSV: data/output/applicants.csv
Failed files:
  - a.pdf: corrupted_pdf
  - b.pdf: invalid_json
```

Exit codes (recommended):

- `0` — all succeeded (or no PDFs with clear message)
- `1` — startup/config/export hard failure
- `2` — completed with some per-file failures (`S > 0` and `F > 0`, or all failed after start)

## Principles

1. Never silently swallow exceptions.
2. Log every failure with PDF path and reason code.
3. Continue remaining PDFs after per-file errors.
4. Do not write partial rows for failed validations into the main CSV.
