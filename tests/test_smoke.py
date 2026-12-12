import base64
import io
import zipfile

from document_hygiene_mcp.server import _audit, _decode_docx, DocumentError


def make_docx():
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>""")
        z.writestr("word/document.xml", """<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello DOCX</w:t></w:r></w:p></w:body></w:document>""")
    return out.getvalue()


def test_audit_minimal_docx():
    report = _audit(make_docx())
    assert report["valid_docx"] is True
    assert report["document_text_characters"] > 0


def test_decode_rejects_invalid_base64():
    try:
        _decode_docx("not base64!")
    except DocumentError:
        return
    assert False, "Expected DocumentError"


def test_decode_valid_base64():
    raw = make_docx()
    assert _decode_docx(base64.b64encode(raw).decode()) == raw
