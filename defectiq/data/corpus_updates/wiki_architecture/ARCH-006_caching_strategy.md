# Caching Strategy

## Document control

| Field | Value |
|---|---|
| Document ID | ARCH-006 |
| Version | 1.0 |
| Owner | Rohan Mehta |
| Department | Engineering |
| Classification | engineering |
| Last updated | 2026-01-25 |

## Caches

Search results are cached in Redis for 120 seconds. Token validation cache TTL gets a random jitter of plus or minus 60 seconds to avoid synchronized expiry (see AI-107).
