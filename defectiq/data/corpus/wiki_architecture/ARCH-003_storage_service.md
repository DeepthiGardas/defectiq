# Storage Service Design

## Document control

| Field | Value |
|---|---|
| Document ID | ARCH-003 |
| Version | 1.0 |
| Owner | Rohan Mehta |
| Department | Engineering |
| Classification | engineering |
| Last updated | 2025-11-12 |

## Capacity

Each storage host has a 2 TB volume. Disk alerts: warning at 80% and critical at 90% usage.

## Temporary objects

Temporary upload objects expire after 7 days and are removed by the cleanup-temp job.
