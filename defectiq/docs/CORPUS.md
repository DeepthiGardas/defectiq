# LEXA synthetic corpus guide

Everything here is fictional: company, people (example.com emails), incidents, numbers. No real client data.

## Folders

| Folder | Purpose |
|---|---|
| `data/corpus/` | Core corpus (46 files) - ingest this first |
| `data/corpus_updates/` | v2 / new / deleted docs - practice incremental ingestion and change detection |
| `data/corpus_experiments/` | Duplicates, near-duplicates, prompt-injection text, big table, messy OCR-style notes |
| `data/manifest_*.csv` | Metadata per file: department, access level, allowed roles, date, version, related incident |
| `evals/datasets/golden_qa.json` | 35 questions with expected answers, asking role, source docs, refuse/abstain flags |
| `data/raw/telemetry/` | Raw metrics/logs from `python -m data.synthetic.telemetry` (gitignored) |

## Source systems and file types

| Source system | Extensions |
|---|---|
| sharepoint_policies | .docx, .pdf |
| hr_system, finance_system, spreadsheets | .xlsx |
| wiki_runbooks | .html |
| wiki_architecture | .md |
| incident_postmortems | .pdf, .docx |
| release_notes | .md, .txt |
| ticketing_exports | .csv, .json |
| presentations | .pptx |
| email_archive | .eml |
| telemetry_exports | .csv, .jsonl, .log |

## Roles (for secure retrieval, Module D)

`employee`, `engineer`, `hr`, `finance`, `security`, `admin`.
`allowed_roles` in the manifests is a semicolon-separated list. Examples:
- HR-415 compensation bands: `hr;admin`
- FIN-220 budget: `finance;admin`
- Runbooks, postmortems, telemetry: `engineer;security;admin`
- Policies, release notes, onboarding: all roles

## Experiments each folder supports

- `corpus_updates`: HR-204, FIN-101 and RB-EXPORT-001 change (hash changes -> re-embed only those); ARCH-006 is new; REL-4.1.0 is deleted (remove its vectors).
- `corpus_experiments/duplicates`: exact copy (same hash) and near-duplicate draft (dedup).
- `corpus_experiments/security_tests`: indirect prompt injection inside a retrieved document.
- `corpus_experiments/tables`: 42-row table in a PDF (chunking splits rows).
- `corpus_experiments/messy_text`: OCR-style typos and broken words (cleaning, hybrid search).

## Important

docx/pptx/xlsx/pdf files embed creation timestamps. Re-running the generator creates NEW files with NEW hashes.
Commit the generated corpus and treat it as the source of truth; only regenerate on purpose.
The ticket CSV has `category` and `severity` ground-truth columns: hide them from the model when evaluating the classifier.
