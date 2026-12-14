# Viewer Service Design

## Document control

| Field | Value |
|---|---|
| Document ID | ARCH-005 |
| Version | 1.0 |
| Owner | Rohan Mehta |
| Department | Engineering |
| Classification | engineering |
| Last updated | 2025-11-16 |

## Rendering

The slice renderer keeps decoded image buffers in a pool of at most 256 buffers per session. Buffers must be released when a study is closed.
