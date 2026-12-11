"""Generate local DOCX fixtures for the browser regression check."""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED

OUT = Path(__file__).resolve().parents[1] / ".tmp" / "fixtures"
OUT.mkdir(parents=True, exist_ok=True)
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
TYPES = '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="' + CT + '"/></Types>'
RELS = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'


def write(name: str, body: str) -> None:
    xml = f'<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="{W}"><w:body>{body}</w:body></w:document>'
    with ZipFile(OUT / name, "w", ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", TYPES)
        z.writestr("_rels/.rels", RELS)
        z.writestr("word/document.xml", xml)


write("master.docx", "<w:p><w:r><w:t>项目预算为100万元。</w:t></w:r></w:p><w:p><w:r><w:t>项目周期为六个月。</w:t></w:r></w:p><w:p><w:r><w:t>先验收再上线。</w:t></w:r></w:p>")
write("budget.docx", "<w:p><w:r><w:t>项目预算为120万元。</w:t></w:r></w:p>")
write("schedule.docx", "<w:p><w:r><w:t>项目周期为八个月。</w:t></w:r></w:p>")
write("tracked.docx", '<w:p><w:r><w:t>项目预算为</w:t></w:r><w:del w:id="1" w:author="审阅人"><w:r><w:delText>100</w:delText></w:r></w:del><w:ins w:id="2" w:author="审阅人"><w:r><w:t>120</w:t></w:r></w:ins><w:r><w:t>万元。</w:t></w:r></w:p>')
write("format.docx", '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr><w:t>重要说明</w:t></w:r></w:p><w:p><w:r><w:rPr><w:i/></w:rPr><w:t>保持这一段落的格式。</w:t></w:r></w:p>')
write("format-edit.docx", '<w:p><w:r><w:t>保持这一段落的格式和斜体。</w:t></w:r></w:p>')
# 非文档部件也必须原封不动地留在导出包里。
fixture = OUT / "format.docx"
with ZipFile(fixture, "a", ZIP_DEFLATED) as z:
    z.writestr("word/media/logo.txt", "KEEP-THIS-ASSET")
print(OUT)
