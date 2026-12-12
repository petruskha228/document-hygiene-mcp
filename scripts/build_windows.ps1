# Build a standalone Windows executable for the local MCP server.
# Run from the repository root in PowerShell.
$ErrorActionPreference = "Stop"

python -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -e ".[dev]"
.\.venv\Scripts\pyinstaller.exe --clean --noconfirm --onefile --name document-hygiene-mcp-local --paths src --collect-all mcp scripts\run_local.py

Write-Host ""
Write-Host "Build complete: dist\document-hygiene-mcp-local.exe"
Write-Host "Add this executable as a local STDIO MCP server in ChatGPT Desktop."
