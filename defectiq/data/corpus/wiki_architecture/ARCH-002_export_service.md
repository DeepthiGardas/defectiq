# Export Service Design

## Document control

| Field | Value |
|---|---|
| Document ID | ARCH-002 |
| Version | 1.0 |
| Owner | Rohan Mehta |
| Department | Engineering |
| Classification | engineering |
| Last updated | 2025-11-10 |

## Design

The export service converts studies to PDF in batches of 50 slices. Each worker has a 4 GiB memory limit and the maximum supported study size is 2,000 slices.

## Streaming mode

When the feature flag export.streaming is true, slices are streamed to the PDF writer instead of being loaded into memory.
