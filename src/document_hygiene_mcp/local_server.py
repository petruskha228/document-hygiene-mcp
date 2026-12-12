from __future__ import annotations

import base64
from pathlib import Path
from typing import Any
import zipfile
from xml.etree import ElementTree as ET

from mcp.server.fastmcp import FastMCP

from .server import (
    MAX_INPUT_BYTES,
    DocumentError,
    _audit,
    _text,
    analyze_text,
    clean_docx,
)

APP_NAME = "Document Hygiene MCP (Local)"
mcp = FastMCP(APP_NAME)


def _selected_docx(file_path: str) -> tuple[Path, bytes]:
    """Resolve one explicitly supplied DOCX path and read it within the size limit."""
    if not isinstance(file_path, str) or not file_path.strip():
        raise ValueError("file_path must be a non-empty path to a DOCX file.")
    path = Path(file_path).expanduser().resolve(strict=True)
    if not path.is_file() or path.suffix.lower() != ".docx":
        raise ValueError("Select an existing .docx file.")
    size = path.stat().st_size
    if size > MAX_INPUT_BYTES:
        raise ValueError(f"File exceeds the {MAX_INPUT_BYTES // (1024 * 1024)} MiB limit.")
    raw = path.read_bytes()
    if not raw:
        raise ValueError("The selected file is empty.")
    return path, raw


@mcp.tool()
def audit_docx_file(file_path: str) -> dict[str, Any]:
    """Audit one DOCX file at the exact path supplied by the user. Reads the file locally; does not upload or persist its contents."""
    _, raw = _selected_docx(file_path)
    return _audit(raw)


@mcp.tool()
def clean_docx_file(
    file_path: str,
    remove_document_properties: bool = False,
    remove_selected_invisible_characters: bool = False,
) -> dict[str, Any]:
    """Create a cleaned copy beside the selected DOCX. The original is never overwritten, and an existing output file is never replaced."""
    source_path, raw = _selected_docx(file_path)
    result = clean_docx(
        base64.b64encode(raw).decode("ascii"),
        remove_document_properties=remove_document_properties,
        remove_selected_invisible_characters=remove_selected_invisible_characters,
    )
    cleaned = base64.b64decode(result["docx_base64"], validate=True)
    output_path = source_path.with_name(f"{source_path.stem}_cleaned.docx")
    # Exclusive creation prevents accidental replacement of an existing file.
    with output_path.open("xb") as output:
        output.write(cleaned)
    return {
        "source_file": str(source_path),
        "cleaned_file": str(output_path),
        "original_bytes": len(raw),
        "cleaned_bytes": len(cleaned),
        "operations": result["operations"],
        "note": "A separate copy was created. Review it in Word. The original file was not changed.",
    }


@mcp.tool()
def analyze_docx_text(file_path: str) -> dict[str, Any]:
    """Extract the main document text locally and return basic writing-quality statistics. No AI-authorship score is produced."""
    _, raw = _selected_docx(file_path)
    from .server import _open_package

    with _open_package(raw) as package:
        try:
            root = ET.fromstring(package.read("word/document.xml"))
        except ET.ParseError as exc:
            raise DocumentError("The main Word document XML could not be parsed.") from exc
        extracted = _text(root)
    if not extracted.strip():
        raise DocumentError("No readable main-document text was found.")
    return {
        "analysis": analyze_text(extracted),
        "extracted_characters": len(extracted),
        "note": "Text was extracted and analyzed locally. Headers, footers, footnotes and text inside some embedded objects may not be included.",
    }


def main() -> None:
    # FastMCP defaults to STDIO when no transport is specified.
    mcp.run()


if __name__ == "__main__":
    main()
