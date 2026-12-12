from __future__ import annotations

import io
import zipfile

import pytest

from document_hygiene_mcp.unicode_hygiene import (
    clean_docx_unicode_bytes,
    clean_docx_unicode_file,
    scan_docx_unicode_bytes,
)


def make_docx(document_xml: str, extra: dict[str, str] | None = None) -> bytes:
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="xml" ContentType="application/xml"/></Types>',
        )
        archive.writestr("word/document.xml", document_xml)
        for name, value in (extra or {}).items():
            archive.writestr(name, value)
    return output.getvalue()


def test_scans_full_unicode_groups_across_parts_and_attributes():
    raw = make_docx(
        '<w:document xmlns:w="urn:word" xmlns:x="urn:other"><w:body>'
        '<w:p x:meta="left&#x202E;right"><w:r><w:t>zero&#x200B;nbsp&#x00A0;shy&#x00AD;join&#x200D;</w:t></w:r></w:p>'
        '</w:body></w:document>',
        {"word/header1.xml": '<w:hdr xmlns:w="urn:word"><w:p><w:r><w:t>header&#x2060;text</w:t></w:r></w:p></w:hdr>'},
    )
    report = scan_docx_unicode_bytes(raw)
    by_cp = {x["codepoint"]: x for x in report["unicode_findings"]}
    assert {"U+202E", "U+200B", "U+00A0", "U+00AD", "U+200D", "U+2060"} <= set(by_cp)
    assert by_cp["U+202E"]["examples"][0]["field"] == "@meta"
    assert any(x["part"] == "word/header1.xml" for x in by_cp["U+2060"]["examples"])
    assert report["scan_complete_for_xml"] is True


def test_ordinary_xml_whitespace_is_not_flagged():
    raw = make_docx(
        '<w:document xmlns:w="urn:word">\n  <w:body>\n    <w:p>\n'
        '      <w:r><w:t>ordinary text</w:t></w:r>\n    </w:p>\n  </w:body>\n</w:document>'
    )
    assert scan_docx_unicode_bytes(raw)["unicode_findings"] == []


def test_detects_unicode_tag_and_mongolian_variation_selector():
    raw = make_docx(
        '<w:document xmlns:w="urn:word"><w:body><w:p><w:r><w:t>flag&#xE0067; and &#x180B;</w:t></w:r></w:p></w:body></w:document>'
    )
    by_cp = {x["codepoint"]: x for x in scan_docx_unicode_bytes(raw)["unicode_findings"]}
    assert by_cp["U+E0067"]["group"] == "tag_character"
    assert by_cp["U+180B"]["group"] == "variation_selector"


def test_cleanup_removes_only_selected_codepoint_and_reaudits():
    raw = make_docx(
        '<w:document xmlns:w="urn:word"><w:body><w:p><w:r><w:t>A&#x200B;B&#x200D;C</w:t></w:r></w:p></w:body></w:document>'
    )
    result = clean_docx_unicode_bytes(raw, ["U+200B"])
    remaining = {x["codepoint"] for x in result["after"]["unicode_findings"]}
    assert "U+200B" not in remaining
    assert "U+200D" in remaining
    assert result["verified"] is True
    assert result["original_preserved"] is True
    with zipfile.ZipFile(io.BytesIO(raw)) as original:
        original_xml = original.read("word/document.xml")
    assert b"&#x200B;" in original_xml


def test_cleanup_removes_selected_symbol_from_attribute_only():
    raw = make_docx(
        '<w:document xmlns:w="urn:word" xmlns:x="urn:x"><w:body><w:p x:label="a&#x202E;b">'
        '<w:r><w:t>keep&#x200B;remove</w:t></w:r></w:p></w:body></w:document>'
    )
    result = clean_docx_unicode_bytes(raw, ["U+202E"])
    remaining = {x["codepoint"] for x in result["after"]["unicode_findings"]}
    assert "U+202E" not in remaining
    assert "U+200B" in remaining
    assert result["removed_from_attributes"] == 1
    assert result["removed_from_text_and_tail"] == 0


def test_cleanup_refuses_unknown_absent_or_unparseable_selection():
    empty = make_docx('<w:document xmlns:w="urn:word"><w:body/></w:document>')
    with pytest.raises(ValueError, match="не найдены"):
        clean_docx_unicode_bytes(empty, ["U+200B"])
    with pytest.raises(ValueError, match="Некорректная"):
        clean_docx_unicode_bytes(empty, ["wrong"])
    malformed = make_docx(
        '<w:document xmlns:w="urn:word"><w:body><w:p><w:r><w:t>&#x200B;</w:t></w:r></w:p></w:body></w:document>',
        {"word/footnotes.xml": "<broken"},
    )
    report = scan_docx_unicode_bytes(malformed)
    assert report["scan_complete_for_xml"] is False
    with pytest.raises(ValueError, match="удалось прочитать"):
        clean_docx_unicode_bytes(malformed, ["U+200B"])


def test_refuses_dtd_entity_expansion():
    raw = make_docx(
        '<!DOCTYPE w:document [<!ENTITY x "&#x200B;">]>'
        '<w:document xmlns:w="urn:word"><w:body><w:p><w:r><w:t>&x;</w:t></w:r></w:p></w:body></w:document>'
    )
    report = scan_docx_unicode_bytes(raw)
    assert report["scan_complete_for_xml"] is False


def test_file_cleanup_preserves_source_and_uses_a_new_filename(tmp_path):
    source = tmp_path / "sample.docx"
    original = make_docx(
        '<w:document xmlns:w="urn:word"><w:body><w:p><w:r><w:t>A&#x200B;B</w:t></w:r></w:p></w:body></w:document>'
    )
    source.write_bytes(original)
    first = clean_docx_unicode_file(source, ["U+200B"])
    second = clean_docx_unicode_file(source, ["U+200B"])
    assert source.read_bytes() == original
    assert first["verified"] and second["verified"]
    assert first["cleaned_file"].endswith("sample_unicode_cleaned.docx")
    assert second["cleaned_file"].endswith("sample_unicode_cleaned_2.docx")
