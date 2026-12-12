import zipfile

from document_hygiene_mcp.local_server import audit_docx_file, clean_docx_file
from test_smoke import make_docx


def test_local_audit_reads_explicit_docx(tmp_path):
    source = tmp_path / "sample.docx"
    source.write_bytes(make_docx())
    report = audit_docx_file(str(source))
    assert report["valid_docx"] is True


def test_local_clean_creates_separate_copy(tmp_path):
    source = tmp_path / "sample.docx"
    source.write_bytes(make_docx())
    result = clean_docx_file(str(source))
    cleaned = tmp_path / "sample_cleaned.docx"
    assert cleaned.exists()
    assert source.read_bytes() == make_docx()
    assert result["cleaned_file"] == str(cleaned)


def test_local_clean_refuses_to_overwrite_existing_copy(tmp_path):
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
