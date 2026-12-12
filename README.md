# Document Hygiene MCP

A privacy-conscious MCP server for technical DOCX inspection and transparent writing-quality checks.

## Current prototype

- `audit_docx`: inspect DOCX package integrity, document properties, comments, external relationships, tracked changes, hidden-text flags, and selected invisible Unicode characters.
- `clean_docx`: create a **new** DOCX copy with explicitly selected, limited cleanup operations. The source is never overwritten.
- `analyze_text`: report objective text statistics and heuristic quality signals; it does not identify AI authorship.
- `analyze_structure`: compare supplied required section names with headings/text.
- `check_references`: flag potentially incomplete or inconsistent bibliography entries; it does not verify that sources exist.

## Important limitations

This service does **not** detect whether a text was written by AI, remove AI watermarks, bypass AI detectors, or guarantee an originality score. AI-text detectors are not reliable proof of authorship.

The first version accepts DOCX files as Base64 strings. This is intentionally simple for testing, but can be inconvenient for large files and depends on the MCP client accepting large text arguments. A later iteration can add a short-lived upload/download flow once the target ChatGPT file-transfer interface is confirmed.

## Privacy and safety

- Documents are processed in memory; no document database or object storage is configured.
- The server does not intentionally persist uploaded document contents.
- Input size, ZIP entry count, total expanded size, and compression ratio are bounded.
- Cleanup returns a separate Base64 document; it never overwrites the original.
- Do not upload documents containing secrets or sensitive personal data until the deployment's privacy and retention behavior has been independently reviewed.

## Run locally

Requires Python 3.11+.

```bash
python -m venv .venv
. .venv/bin/activate
pip install -e .
python -m document_hygiene_mcp
```

The Streamable HTTP MCP endpoint is exposed at `/mcp` on port `8000` by default.

## Deploy

The repository includes a Dockerfile suitable for Railway. Configure the service to build from this repository and expose the port provided by Railway through `PORT`.

## Development

```bash
pip install -e ".[dev]"
pytest
```

This is an early prototype. Run tests and review security/privacy behavior before using it with important documents.
