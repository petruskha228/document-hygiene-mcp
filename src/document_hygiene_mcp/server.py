from __future__ import annotations

import base64
import io
import json
import os
import re
import zipfile
from collections import Counter
from typing import Any
from xml.etree import ElementTree as ET

from mcp.server.fastmcp import FastMCP

APP_NAME = "Document Hygiene MCP"
MAX_INPUT_BYTES = 20 * 1024 * 1024
MAX_ENTRIES = 2_000
MAX_EXPANDED_BYTES = 100 * 1024 * 1024
MAX_COMPRESSION_RATIO = 200
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/package/2006/relationships"
CORE = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC = "http://purl.org/dc/elements/1.1/"
APP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
CUSTOM = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
NS = {"w": W, "r": R}

mcp = FastMCP(APP_NAME, host="0.0.0.0", port=int(os.getenv("PORT", "8000")))


class DocumentError(ValueError):
    """Raised when an input is not a safe, supported DOCX package."""


def _decode_docx(data_base64: str) -> bytes:
    if not isinstance(data_base64, str) or not data_base64.strip():
        raise DocumentError("docx_base64 must be a non-empty Base64 string.")
    # Bound encoded input before decoding to avoid unbounded allocation.
    if len(data_base64) > ((MAX_INPUT_BYTES + 2) // 3) * 4 + 16:
        raise DocumentError(f"Input exceeds the {MAX_INPUT_BYTES // (1024 * 1024)} MiB limit.")
    try:
        raw = base64.b64decode(data_base64, validate=True)
    except Exception as exc:
        raise DocumentError("Input is not valid Base64.") from exc
    if len(raw) > MAX_INPUT_BYTES:
        raise DocumentError(f"Input exceeds the {MAX_INPUT_BYTES // (1024 * 1024)} MiB limit.")
    return raw


def _open_package(raw: bytes) -> zipfile.ZipFile:
    try:
        zf = zipfile.ZipFile(io.BytesIO(raw))
        infos = zf.infolist()
        if len(infos) > MAX_ENTRIES:
            raise DocumentError(f"DOCX has too many ZIP entries (limit {MAX_ENTRIES}).")
        names = [i.filename for i in infos]
        if len(names) != len(set(names)):
            raise DocumentError("DOCX contains duplicate ZIP entry names.")
        total = sum(i.file_size for i in infos)
        if total > MAX_EXPANDED_BYTES:
            raise DocumentError("Expanded DOCX package exceeds the 100 MiB safety limit.")
        for info in infos:
            if info.flag_bits & 0x1:
                raise DocumentError("Encrypted ZIP entries are not supported.")
            if info.file_size and info.compress_size == 0:
                raise DocumentError("Invalid ZIP entry compression metadata.")
            if info.compress_size and info.file_size / info.compress_size > MAX_COMPRESSION_RATIO:
                raise DocumentError("DOCX contains an entry with an unsafe compression ratio.")
        bad = zf.testzip()
        if bad:
            raise DocumentError(f"ZIP CRC check failed for: {bad}")
        if "[Content_Types].xml" not in names or "word/document.xml" not in names:
            raise DocumentError("The package does not appear to be a valid Word DOCX document.")
        return zf
    except zipfile.BadZipFile as exc:
        raise DocumentError("The uploaded file is not a valid ZIP/DOCX package.") from exc


def _xml(zf: zipfile.ZipFile, path: str) -> ET.Element | None:
    try:
        return ET.fromstring(zf.read(path))
    except KeyError:
        return None
    except ET.ParseError:
        return None


def _text(root: ET.Element | None) -> str:
    if root is None:
        return ""
    return " ".join((node.text or "") for node in root.iter() if node.tag.endswith("}t"))


def _properties(zf: zipfile.ZipFile) -> dict[str, dict[str, str]]:
    result: dict[str, dict[str, str]] = {}
    for path, label in (
        ("docProps/core.xml", "core"),
        ("docProps/app.xml", "application"),
        ("docProps/custom.xml", "custom"),
    ):
        root = _xml(zf, path)
        if root is None:
            continue
        vals: dict[str, str] = {}
        for child in list(root):
            key = child.tag.rsplit("}", 1)[-1]
            val = child.text or ""
            if label == "custom":
                val = " ".join((x.text or "") for x in child.iter() if x is not child)
            if val:
                vals[key] = val[:500]
        if vals:
            result[label] = vals
    return result


def _audit(raw: bytes) -> dict[str, Any]:
    with _open_package(raw) as zf:
        names = zf.namelist()
        props = _properties(zf)
        rels: list[dict[str, str]] = []
        for name in names:
            if name.endswith(".rels"):
                root = _xml(zf, name)
                if root is not None:
                    for rel in root:
                        if rel.attrib.get("TargetMode") == "External":
                            rels.append({
                                "part": name,
                                "type": rel.attrib.get("Type", "").rsplit("/", 1)[-1],
                                "target": rel.attrib.get("Target", "")[:500],
                            })
        comments = [n for n in names if re.fullmatch(r"word/comments(?:Extended|Ids|Extensible)?\.xml", n)]
        tracked = []
        hidden = []
        invisible_counts: Counter[str] = Counter()
        document = _xml(zf, "word/document.xml")
        if document is not None:
            for tag in ("ins", "del", "moveFrom", "moveTo"):
                count = len(document.findall(f".//w:{tag}", NS))
                if count:
                    tracked.append({"element": tag, "count": count})
            for tag in ("vanish", "specVanish"):
                count = len(document.findall(f".//w:{tag}", NS))
                if count:
                    hidden.append({"marker": tag, "count": count})
        scan_parts = [n for n in names if n.endswith(".xml") and n.startswith("word/")]
        for part in scan_parts:
            try:
                content = zf.read(part).decode("utf-8", errors="ignore")
            except Exception:
                continue
            for char, label in (
                ("\u200b", "ZERO WIDTH SPACE"),
                ("\u200c", "ZERO WIDTH NON-JOINER"),
                ("\u200d", "ZERO WIDTH JOINER"),
                ("\ufeff", "ZERO WIDTH NO-BREAK SPACE/BOM"),
                ("\u2060", "WORD JOINER"),
                ("\u00ad", "SOFT HYPHEN"),
            ):
                count = content.count(char)
                if count:
                    invisible_counts[label] += count
        embedded = [n for n in names if n.startswith(("word/embeddings/", "word/activeX/"))]
        macro_parts = [n for n in names if n.lower().endswith("vbaproject.bin")]
        return {
            "valid_docx": True,
            "package_entries": len(names),
            "expanded_size_bytes": sum(i.file_size for i in zf.infolist()),
            "properties": props,
            "external_relationships": rels,
            "comment_parts": comments,
            "tracked_changes": tracked,
            "hidden_text_markers": hidden,
            "invisible_unicode": dict(invisible_counts),
            "embedded_or_active_x_parts": embedded,
            "macro_parts": macro_parts,
            "document_text_characters": len(_text(document)),
            "limitations": [
                "This is a technical inspection, not a malware scan.",
                "Not every Word formatting feature or hidden-data location is inspected.",
                "No conclusion about AI authorship or detector outcomes can be drawn.",
            ],
        }


@mcp.tool()
def audit_docx(docx_base64: str) -> dict[str, Any]:
    """Inspect a Base64-encoded DOCX for package integrity, metadata, comments, external links, tracked changes and selected hidden/invisible markers. No document is stored."""
    raw = _decode_docx(docx_base64)
    return _audit(raw)


@mcp.tool()
def clean_docx(
    docx_base64: str,
    remove_document_properties: bool = False,
    remove_selected_invisible_characters: bool = False,
) -> dict[str, Any]:
    """Create a separate cleaned DOCX copy. Only explicitly selected operations run; the original is never overwritten. This does not remove AI markers or guarantee detector results."""
    raw = _decode_docx(docx_base64)
    with _open_package(raw) as source:
        output = io.BytesIO()
        remove_props = {"docProps/core.xml", "docProps/app.xml", "docProps/custom.xml"}
        invisible = ("\u200b", "\ufeff", "\u2060", "\u00ad")
        with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as target:
            for info in source.infolist():
                if remove_document_properties and info.filename in remove_props:
                    continue
                content = source.read(info.filename)
                if remove_document_properties and info.filename == "_rels/.rels":
                    try:
                        root = ET.fromstring(content)
                        for rel in list(root):
                            target_name = rel.attrib.get("Target", "").lstrip("/")
                            if target_name in remove_props:
                                root.remove(rel)
                        content = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                    except ET.ParseError:
                        raise DocumentError("Could not safely update package relationships while removing properties.")
                if remove_document_properties and info.filename == "[Content_Types].xml":
                    try:
                        root = ET.fromstring(content)
                        for override in list(root):
                            if override.attrib.get("PartName", "").lstrip("/") in remove_props:
                                root.remove(override)
                        content = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                    except ET.ParseError:
                        raise DocumentError("Could not safely update content types while removing properties.")
                if remove_selected_invisible_characters and info.filename.startswith("word/") and info.filename.endswith(".xml"):
                    try:
                        decoded = content.decode("utf-8")
                        for char in invisible:
                            decoded = decoded.replace(char, "")
                        content = decoded.encode("utf-8")
                    except UnicodeDecodeError:
                        pass
                target.writestr(info, content)
    cleaned = output.getvalue()
    # Validate the resulting package before returning it to the caller.
    with _open_package(cleaned):
        pass
    return {
        "filename": "cleaned-copy.docx",
        "docx_base64": base64.b64encode(cleaned).decode("ascii"),
        "original_bytes": len(raw),
        "cleaned_bytes": len(cleaned),
        "operations": {
            "remove_document_properties": remove_document_properties,
            "remove_selected_invisible_characters": remove_selected_invisible_characters,
        },
        "note": "A separate copy was created. Review it in Word before use; some metadata and formatting may be meaningful.",
    }

@mcp.tool()
def analyze_text(text: str) -> dict[str, Any]:
    """Provide basic text statistics and transparent heuristic writing-quality signals. Does not detect AI authorship or estimate AI probability."""
    if not isinstance(text, str) or not text.strip():
        raise ValueError("text must be non-empty.")
    if len(text) > 200_000:
        raise ValueError("Text exceeds the 200,000-character limit.")
    words = re.findall(r"\b[\w'-]+\b", text, flags=re.UNICODE)
    sentences = [s for s in re.split(r"(?<=[.!?])\s+", text.strip()) if s]
    paragraphs = [p for p in re.split(r"\n\s*\n", text.strip()) if p.strip()]
    normalized = [re.sub(r"\W+", "", w.lower()) for w in words]
    freq = Counter(w for w in normalized if len(w) >= 5)
    repeated = [{"word": w, "count": c} for w, c in freq.most_common(15) if c >= 4]
    long_sentences = [s for s in sentences if len(re.findall(r"\b[\w'-]+\b", s)) > 35]
    return {
        "characters": len(text),
        "words": len(words),
        "sentences": len(sentences),
        "paragraphs": len(paragraphs),
        "average_words_per_sentence": round(len(words) / max(1, len(sentences)), 1),
        "frequently_repeated_words": repeated,
        "sentences_over_35_words": long_sentences[:20],
        "review_prompts": [
            "Check whether each paragraph develops one clear idea.",
            "Verify factual claims and citations against the original sources.",
            "Replace vague generalizations with evidence where appropriate.",
        ],
        "disclaimer": "These are transparent heuristics, not an AI detector or an authorship assessment.",
    }


@mcp.tool()
def analyze_structure(text: str, required_sections: list[str]) -> dict[str, Any]:
    """Compare required section names against headings and text in a supplied document excerpt. Reports matches and possible omissions; does not invent missing content."""
    if len(text) > 200_000:
        raise ValueError("Text exceeds the 200,000-character limit.")
    if len(required_sections) > 100:
        raise ValueError("At most 100 required section names are supported.")
    lines = [line.strip().lstrip("#").strip() for line in text.splitlines() if line.strip()]
    normalized = lambda s: re.sub(r"\s+", " ", s.casefold()).strip()
    headings = [line for line in lines if len(line) < 160]
    results = []
    for section in required_sections:
        exact = any(normalized(section) == normalized(h) for h in headings)
        mention = normalized(section) in normalized(text)
        results.append({"section": section, "heading_match": exact, "mentioned_in_text": mention})
    return {
        "sections": results,
        "possibly_missing": [x["section"] for x in results if not x["heading_match"] and not x["mentioned_in_text"]],
        "note": "A mention is not proof that a section adequately satisfies the requirement. Review the document manually.",
    }


@mcp.tool()
def check_references(references: list[str]) -> dict[str, Any]:
    """Flag potentially incomplete bibliography entries based on simple formatting heuristics. Does not verify source existence or correctness."""
    if len(references) > 500:
        raise ValueError("At most 500 references are supported.")
    findings = []
    for index, entry in enumerate(references, 1):
        issues = []
        value = entry.strip()
        if not value:
            issues.append("empty_entry")
        if value and not re.search(r"\b(19|20)\d{2}\b", value):
            issues.append("year_not_obvious")
        if value and len(value) < 25:
            issues.append("entry_very_short")
        if value and not re.search(r"https?://|doi\s*:", value, re.I) and not re.search(r"[А-Яа-яЁёA-Za-z].*[.:]", value):
            issues.append("publication_details_unclear")
        if issues:
            findings.append({"entry_number": index, "entry": value[:500], "possible_issues": issues})
    return {
        "total_entries": len(references),
        "entries_flagged_for_review": findings,
        "limitation": "Formatting heuristics only. Verify bibliographic facts and required style against authoritative sources and your institution's rules.",
    }


def main() -> None:
    mcp.run(transport="streamable-http")


if __name__ == "__main__":
    main()
