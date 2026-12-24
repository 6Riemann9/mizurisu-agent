# Security Policy

## Defense-in-Depth Boundaries

- **Desktop CSP & Capabilities**: The Tauri desktop shell enforces a strict Content Security Policy (blocking inline & remote script injection) and omits unused `shell` plugin permissions. Workspace command execution runs exclusively through the bounded Rust `run_workspace_command` handler with timeouts and UTF-8 safe output caps.
- **Spreadsheet Supply-Chain Safety**: `.xlsx` files are handled via `exceljs` and `.csv`/`.tsv` via an internal RFC 4180 parser; legacy `xlsx@0.18.5` (SheetJS) has been removed to eliminate CVE-2023-30533 and CVE-2024-22363.
- **Document & Sandbox Isolation**: Slide HTML/CSS is sanitized before rendering and JS data analysis executes inside a network-isolated Web Worker with prototype-chain lockdown.

## Reporting a Vulnerability

Please report vulnerabilities privately via GitHub Security Advisories rather than opening a public issue.
