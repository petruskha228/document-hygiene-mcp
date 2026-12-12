import zipfile
from pathlib import Path

from document_hygiene_mcp.local_server import audit_docx_file, clean_docx_file


def make_docx():
    import io

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>',
        )
        z.writestr(
            "word/document.xml",
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello DOCX</w:t></w:r></w:p></w:body></w:document>',
        )
    return out.getvalue()


def test_local_audit_reads_explicit_docx(tmp_path: Path):
    source = tmp_path / "sample.docx"
    source.write_bytes(make_docx())
    report = audit_docx_file(str(source))
    assert report["valid_docx"] is True


def test_local_clean_creates_separate_copy(tmp_path: Path):
    source = tmp_path / "sample.docx"
    original = make_docx()
    source.write_bytes(original)
    result = clean_docx_file(str(source))
    cleaned = tmp_path / "sample_cleaned.docx"
    assert cleaned.exists()
    assert source.read_bytes() == original
    assert result["cleaned_file"] == str(cleaned)


def test_local_clean_refuses_to_overwrite_existing_copy(tmp_path: Path):
    source = tmp_path / "sample.docx"
    source.write_bytes(make_docx())
    output = tmp_path / "sample_cleaned.docx"
    output.write_bytes(b"keep me")
    try:
        clean_docx_file(str(source))
    except FileExistsError:
        pass
    else:
        assert False, "Expected existing output to be protected"
    assert output.read_bytes() == b"keep me"
