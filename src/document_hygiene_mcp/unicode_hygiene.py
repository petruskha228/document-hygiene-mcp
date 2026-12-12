"""DOCX Unicode scanning and exact-codepoint cleanup.

Reports technical characters only; it does not infer authorship or detect or
remove statistical/model watermarks.
"""
from __future__ import annotations

import io
import re
import unicodedata
import zipfile
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, Iterable
from xml.etree import ElementTree as ET

MAX_INPUT_BYTES = 20 * 1024 * 1024
MAX_ENTRIES = 2_000
MAX_EXPANDED_BYTES = 100 * 1024 * 1024
MAX_COMPRESSION_RATIO = 200
XML_SUFFIXES = (".xml", ".rels")
CODEPOINT_RE = re.compile(r"^U\+([0-9A-Fa-f]{4,6})$")


def _group(ch: str) -> str | None:
    cp = ord(ch)
    category = unicodedata.category(ch)
    # Ordinary XML indentation/tab/newline whitespace is structural, not a finding.
    if category == "Cc" and ch not in {"\t", "\n", "\r"}:
        return "control"
    if 0xFE00 <= cp <= 0xFE0F or 0xE0100 <= cp <= 0xE01EF or 0x180B <= cp <= 0x180D or cp == 0x180F:
        return "variation_selector"
    if cp == 0x034F or 0x115F <= cp <= 0x1160 or 0x17B4 <= cp <= 0x17B5 or cp in {0x3164, 0xFFA0} or 0xFFF0 <= cp <= 0xFFF8:
        return "default_ignorable_or_filler"
    if 0xE0000 <= cp <= 0xE007F:
        return "tag_character"
    if category == "Cf":
        return "format_invisible"
    if category in {"Zl", "Zp"}:
        return "line_separator"
    if category == "Zs" and ch != " ":
        return "nonstandard_space"
    return None


def _risk(group: str, name: str) -> tuple[str, str]:
    upper = name.upper()
    if group == "control":
        return "высокий", "Управляющий символ может менять структуру или отображение текста."
    if "BIDI" in upper or "RIGHT-TO-LEFT" in upper or "LEFT-TO-RIGHT" in upper:
        return "высокий", "Управляет направлением письма; удаление может изменить порядок отображения."
    if group == "variation_selector" or "JOINER" in upper or "GRAPHEME JOINER" in upper:
        return "высокий", "Может быть нужен для правильного отображения письменности или emoji."
    if group == "nonstandard_space":
        return "средний", "Удаление может изменить интервалы и переносы строк."
    if "SOFT HYPHEN" in upper or group == "line_separator":
        return "средний", "Может влиять на переносы или структуру абзацев."
    if group == "tag_character":
        return "высокий", "Может входить в специальную последовательность Unicode."
    return "средний", "Служебный невидимый знак; сначала проверьте контекст."


def _context(value: str, index: int, radius: int = 32) -> str:
    pieces = []
    for ch in value[max(0, index-radius):min(len(value), index+radius+1)]:
        group = _group(ch)
        if group:
            name = unicodedata.name(ch, "UNNAMED")
            pieces.append(f"⟦U+{ord(ch):04X} {name}⟧")
        elif ch == "\n":
            pieces.append("\\n")
        elif ch == "\r":
            pieces.append("\\r")
        elif ch == "\t":
            pieces.append("\\t")
        else:
            pieces.append(ch)
    return "".join(pieces)


def _parse_xml(data: bytes):
    if re.search(br"<!\s*(?:DOCTYPE|ENTITY)\b", data, re.IGNORECASE):
        raise ValueError("DTD/custom XML entities are not supported")
    parser = ET.XMLParser(target=ET.TreeBuilder(insert_comments=True, insert_pis=True))
    return ET.fromstring(data, parser=parser)


def _register_namespaces(data: bytes) -> None:
    try:
        for _, pair in ET.iterparse(io.BytesIO(data), events=("start-ns",)):
            prefix, uri = pair
            try:
                ET.register_namespace(prefix or "", uri)
            except ValueError:
                continue
    except ET.ParseError:
        return


def _validate(raw: bytes):
    if not raw or len(raw) > MAX_INPUT_BYTES:
        raise ValueError("DOCX is empty or exceeds the 20 MiB input limit.")
    stream = io.BytesIO(raw)
    if not zipfile.is_zipfile(stream):
        raise ValueError("Input is not a valid DOCX/ZIP package.")
    stream.seek(0)
    archive = zipfile.ZipFile(stream, "r")
    infos = archive.infolist()
    names = [x.filename for x in infos]
    if len(infos) > MAX_ENTRIES or len(names) != len(set(names)):
        archive.close()
        raise ValueError("DOCX entry count is too large or contains duplicate part names.")
    if "[Content_Types].xml" not in names or "word/document.xml" not in names:
        archive.close()
        raise ValueError("Required DOCX package parts are missing.")
    if sum(x.file_size for x in infos) > MAX_EXPANDED_BYTES:
        archive.close()
        raise ValueError("Expanded DOCX size exceeds the 100 MiB limit.")
    for item in infos:
        if item.flag_bits & 1 or (item.file_size and not item.compress_size):
            archive.close()
            raise ValueError("Encrypted or invalid ZIP entry.")
        if item.compress_size and item.file_size / item.compress_size > MAX_COMPRESSION_RATIO:
            archive.close()
            raise ValueError("Unsafe ZIP compression ratio.")
    bad = archive.testzip()
    if bad:
        archive.close()
        raise ValueError(f"ZIP CRC error: {bad}")
    return archive


def scan_docx_unicode_bytes(raw: bytes) -> dict[str, Any]:
    """Scan parsed XML text, comments, processing instructions, tails and attributes."""
    archive = _validate(raw)
    findings = defaultdict(lambda: {"count": 0, "parts": Counter(), "examples": []})
    parse_errors = []
    scanned = 0
    try:
        names = archive.namelist()
        parts = [n for n in names if n.lower().endswith(XML_SUFFIXES)]
        for part in parts:
            try:
                root = _parse_xml(archive.read(part))
            except Exception as exc:
                parse_errors.append({"part": part, "error": type(exc).__name__})
                continue
            scanned += 1
            for element in root.iter():
                tag = element.tag.rsplit("}", 1)[-1] if isinstance(element.tag, str) else "xml-node"
                values = [(f"{tag}.text", element.text), (f"{tag}.tail", element.tail)]
                values.extend((f"@{key.rsplit('}', 1)[-1]}", val) for key, val in element.attrib.items())
                for field, value in values:
                    if not value:
                        continue
                    for offset, ch in enumerate(value):
                        group = _group(ch)
                        if not group:
                            continue
                        cp = ord(ch)
                        item = findings[cp]
                        item["count"] += 1
                        item["parts"][part] += 1
                        if len(item["examples"]) < 5:
                            item["examples"].append({
                                "part": part, "field": field, "offset": offset,
                                "context": _context(value, offset),
                            })
        output = []
        for cp, item in sorted(findings.items()):
            ch = chr(cp)
            group = _group(ch)
            name = unicodedata.name(ch, "UNNAMED")
            risk, reason = _risk(group, name)
            output.append({
                "codepoint": f"U+{cp:04X}", "name": name,
                "unicode_category": unicodedata.category(ch), "group": group,
                "count": item["count"], "risk": risk, "risk_reason": reason,
                "parts": dict(sorted(item["parts"].items())), "examples": item["examples"],
            })
        return {
            "valid_docx": True, "package_entries": len(names),
            "scanned_xml_parts": scanned, "xml_parts_total": len(parts),
            "xml_parse_errors": parse_errors,
            "scan_complete_for_xml": not parse_errors and scanned == len(parts),
            "unicode_findings": output,
            "total_occurrences": sum(x["count"] for x in output),
            "limitations": [
                "Проверяются текст, хвосты, комментарии, инструкции XML и значения атрибутов разобранных XML/RELS-частей.",
                "Бинарные вложения и изображения не декодируются как текст.",
                "Наличие символа не доказывает применение ИИ; статистические/модельные водяные знаки таким способом надёжно не обнаруживаются и не удаляются.",
                "Некоторые невидимые символы необходимы для письменности, направления текста, типографики и emoji; очистка выполняется только по явно выбранным кодовым точкам.",
            ],
        }
    finally:
        archive.close()


def scan_docx_unicode_file(file_path: str | Path) -> dict[str, Any]:
    path = Path(file_path).expanduser().resolve(strict=True)
    if not path.is_file() or path.suffix.lower() != ".docx":
        raise ValueError("Выберите существующий файл .docx.")
    if path.stat().st_size > MAX_INPUT_BYTES:
        raise ValueError("Файл превышает лимит 20 МБ.")
    return scan_docx_unicode_bytes(path.read_bytes())


def clean_docx_unicode_bytes(raw: bytes, selected_codepoints: Iterable[str]) -> dict[str, Any]:
    selected = {x.upper() for x in selected_codepoints}
    if not selected:
        raise ValueError("Не выбраны кодовые точки.")
    cps = {}
    for value in selected:
        match = CODEPOINT_RE.fullmatch(value)
        if not match:
            raise ValueError(f"Некорректная кодовая точка: {value}")
        cp = int(match.group(1), 16)
        if cp > 0x10FFFF or 0xD800 <= cp <= 0xDFFF:
            raise ValueError(f"Недопустимая кодовая точка: {value}")
        cps[cp] = chr(cp)
    before = scan_docx_unicode_bytes(raw)
    if not before["scan_complete_for_xml"]:
        raise ValueError("Очистка отменена: не все XML-части удалось прочитать.")
    present = {x["codepoint"] for x in before["unicode_findings"]}
    if selected - present:
        raise ValueError("Выбранные символы не найдены: " + ", ".join(sorted(selected - present)))
    archive = _validate(raw)
    output = io.BytesIO()
    removed_text = removed_attrs = 0
    try:
        with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as target:
            for info in archive.infolist():
                data = archive.read(info.filename)
                if info.filename.lower().endswith(XML_SUFFIXES):
                    _register_namespaces(data)
                    root = _parse_xml(data)
                    changed = False
                    for element in root.iter():
                        for key, value in list(element.attrib.items()):
                            new = "".join(ch for ch in value if ord(ch) not in cps)
                            removed_attrs += len(value) - len(new)
                            if new != value:
                                element.attrib[key] = new
                                changed = True
                        for field in ("text", "tail"):
                            value = getattr(element, field)
                            if value:
                                new = "".join(ch for ch in value if ord(ch) not in cps)
                                removed_text += len(value) - len(new)
                                if new != value:
                                    setattr(element, field, new)
                                    changed = True
                    if changed:
                        data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                target.writestr(info, data)
    finally:
        archive.close()
    cleaned = output.getvalue()
    after = scan_docx_unicode_bytes(cleaned)
    remaining = selected & {x["codepoint"] for x in after["unicode_findings"]}
    if remaining:
        raise ValueError("Повторная проверка не подтвердила удаление: " + ", ".join(sorted(remaining)))
    return {
        "cleaned_bytes": cleaned, "selected_codepoints": sorted(selected),
        "removed_from_text_and_tail": removed_text, "removed_from_attributes": removed_attrs,
        "before": before, "after": after, "verified": True, "original_preserved": True,
    }


def clean_docx_unicode_file(file_path: str | Path, selected_codepoints: Iterable[str]) -> dict[str, Any]:
    source = Path(file_path).expanduser().resolve(strict=True)
    if not source.is_file() or source.suffix.lower() != ".docx":
        raise ValueError("Выберите существующий файл .docx.")
    if source.stat().st_size > MAX_INPUT_BYTES:
        raise ValueError("Файл превышает лимит 20 МБ.")
    raw = source.read_bytes()
    result = clean_docx_unicode_bytes(raw, selected_codepoints)
    candidate = source.with_name(f"{source.stem}_unicode_cleaned.docx")
    index = 2
    while candidate.exists():
        candidate = source.with_name(f"{source.stem}_unicode_cleaned_{index}.docx")
        index += 1
    try:
        with candidate.open("xb") as output:
            output.write(result["cleaned_bytes"])
    except FileExistsError:
        candidate = source.with_name(f"{source.stem}_unicode_cleaned_{index}.docx")
        with candidate.open("xb") as output:
            output.write(result["cleaned_bytes"])
    return {
        "source_file": str(source), "cleaned_file": str(candidate),
        "original_bytes": len(raw), "cleaned_bytes": len(result["cleaned_bytes"]),
        "selected_codepoints": result["selected_codepoints"],
        "removed_from_text_and_tail": result["removed_from_text_and_tail"],
        "removed_from_attributes": result["removed_from_attributes"],
        "before": result["before"], "after": result["after"],
        "verified": result["verified"], "original_preserved": True,
    }
