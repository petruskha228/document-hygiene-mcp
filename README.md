# Document Hygiene MCP

A privacy-conscious MCP server for technical DOCX inspection and transparent writing-quality checks.

## Local desktop mode (recommended)

The local mode runs as an STDIO MCP process on the user's computer and is intended for ChatGPT Desktop or another MCP client that supports local STDIO servers.

Available local tools:

- `audit_docx_file(file_path)`: inspect DOCX package integrity, document properties, comments, external relationships, tracked changes, hidden-text flags and selected invisible Unicode characters.
- `clean_docx_file(file_path, ...)`: create a separate cleaned copy next to the source file. The original is never overwritten; an existing output file is never replaced.
- `analyze_docx_text(file_path)`: extract main-document text locally and report basic statistics and transparent heuristic writing-quality signals.

The local process reads only the exact DOCX path supplied to a tool. It does not crawl folders, execute shell commands, or upload documents to this project. The process runs with the permissions of the signed-in desktop user, so users should only provide files they intend to inspect. Cleaning writes one new file beside the selected source.

### Unicode scan and selective cleanup

The Windows app can scan parseable DOCX XML/relationship parts for Unicode control and invisible formatting characters. The report lists each exact code point, Unicode name/category, occurrence count, DOCX part and context examples. It covers C0/C1 controls (excluding normal tab/newline/carriage-return whitespace), format controls including bidi marks and joiners, non-standard spaces, line separators, variation selectors, selected default-ignorable/filler points and Unicode tag characters.

In the table, select only the exact code points to remove. The app creates a new `*_unicode_cleaned.docx` copy, preserves the original, and performs a second scan before reporting success. If any XML part cannot be parsed, cleanup is disabled rather than claiming a complete result. Review the risk/context shown for each finding: some characters are essential for languages, directionality, typography and emoji.

This is a technical Unicode cleanup feature. It does not infer AI authorship, detect/remove statistical or model watermarks, or guarantee any detector outcome.

### Windows build and installation

A preliminary Windows build script is included:

```powershell
scripts\build_windows.ps1
```

It creates `dist\document-hygiene-mcp-local.exe` using PyInstaller. The Inno Setup definition is in `installer\Document-Hygiene-MCP.iss`; compile it with Inno Setup 6 after the executable has been built to produce a Windows installer.

**This packaging path has not yet been validated on a clean Windows computer.** It is a development build, not yet a signed production installer.

### ChatGPT Desktop setup

1. Install the Windows package (once a tested installer release is available).
2. In ChatGPT Desktop, open Settings and find the MCP servers section.
3. Add a local STDIO server and set the command to the installed `document-hygiene-mcp-local.exe` path. Leave arguments empty.
4. Save, restart ChatGPT Desktop if requested, then check that the three local tools are available.

A sample configuration is in `docs/chatgpt-desktop-mcp-config.example.json`. The current development command, if running from a Python environment, is `document-hygiene-mcp-local`.

## Prototype HTTP mode

The repository also retains the original Streamable HTTP prototype:

- `audit_docx(docx_base64)`
- `clean_docx(docx_base64, ...)`
- `analyze_text(text)`
- `analyze_structure(text, required_sections)`
- `check_references(references)`

Run it with `document-hygiene-mcp`. The endpoint is exposed at `/mcp` on port `8000` by default. This mode is not needed for the local desktop workflow.

## Important limitations

This service does **not** detect whether a text was written by AI, remove AI watermarks, bypass AI detectors, or guarantee an originality score. AI-text detectors are not reliable proof of authorship.

DOCX inspection is a technical review, not a malware scan or a complete inspection of every Word feature. Text extraction in local mode currently focuses on the main document body and may omit headers, footers, footnotes and embedded objects.

## Privacy and safety

- Local mode processes document bytes on the user's computer and does not send them to a remote service.
- No document database or object storage is configured.
- Input size, ZIP entry count, total expanded size and compression ratio are bounded.
- Cleanup creates a separate copy and never overwrites the original.
- The MCP process has the current user's local file permissions. Only provide paths to files you intend to inspect.
- Do not use this prototype with sensitive documents until its behavior has been tested on your own machine.

## Development

Requires Python 3.11+.

```bash
pip install -e ".[dev]"
pytest
```

This is an early prototype. Run tests and review security/privacy behavior before using it with important documents.

и так, пошаговый гайд как пользоваться:
1) установить архив
2) открыть его
3) достать от туда зип архив Document-Hygiene-MCP-Windows
4) перенести этот архив куда угодно
5) скачать из этого архива установщик

   а теперь объясняю как это работает
     плагин вставляем в чат гпт (добавить свой плагин), установленную exe используем для поиска базовых знаков unicode, которые обычно и попадаются в проверках на нейронки. пользуйтесь, если есть что добавить или изменить, миолости прошу
   седьмое чудо вайбкодинга
