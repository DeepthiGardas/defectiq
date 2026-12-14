# Platform Overview

## Document control

| Field | Value |
|---|---|
| Document ID | ARCH-001 |
| Version | 1.0 |
| Owner | Rohan Mehta |
| Department | Engineering |
| Classification | engineering |
| Last updated | 2025-11-01 |

## Services

| Service | Port | Purpose |
|---|---|---|
| viewer | 8101 | Renders imaging studies |
| export | 8102 | Exports studies to PDF |
| auth | 8103 | Login and token validation |
| storage | 8104 | Stores study files |

## Infrastructure

All services run on Kubernetes. Metadata lives in PostgreSQL, tokens are cached in Redis, and files are kept in object storage.
