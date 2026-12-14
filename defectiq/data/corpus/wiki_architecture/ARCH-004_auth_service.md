# Auth Service Design

## Document control

| Field | Value |
|---|---|
| Document ID | ARCH-004 |
| Version | 1.0 |
| Owner | Rohan Mehta |
| Department | Engineering |
| Classification | engineering |
| Last updated | 2025-11-14 |

## Tokens

Access tokens (JWT) are valid for 15 minutes and refresh tokens for 8 hours.

## Caching

Token validation results are cached in Redis for 5 minutes. The database connection pool defaults to 50.
