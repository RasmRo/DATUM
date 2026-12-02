# Security policy

## Reporting a vulnerability

Please **do not open a public issue**. Use GitHub's private reporting instead: **Security › Report a vulnerability** on this repository. We aim to respond within 7 days.

## Design principles

- **No server, no telemetry.** The add-in is static files. Charts, data and themes are processed on the user's machine and stored only in their own files.
- **Minimal permissions.** The add-in requests `ReadWriteDocument` only. The MCP server runs locally over stdio and only touches the file paths it is given.
- **Small supply chain.** Two runtime dependencies (`fflate`, `@xmldom/xmldom`). CI pins GitHub Actions to commit SHAs, and Dependabot keeps everything current.
- **Untrusted input.** Decks, workbooks and specs are parsed as data and never executed.
