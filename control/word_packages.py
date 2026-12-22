"""Write the two Word packages the oracle's own cases ask Word about.

    python3 control/word_packages.py

`control.docx` is the package Word is known to open clean. It holds the least
a Word package can: its content types, the relationship that names the
document, and a document of two paragraphs.

`needs-repair.docx` is the control with a table added whose one cell holds a
paragraph and then a table. A cell must end with a paragraph, so the two are
out of order, and Word for Mac 16.118 offers to recover it. Most elements out
of order Word opens without a word: it was seen on 2026-12-22 to take a
`w:pPr` after its run, a `w:sectPr` first in the body, a `w:tblPr` after the
rows and a `w:tcPr` after the cell's paragraph.

Both are written here and never saved by Word, because Word puts its user's
name into what it saves. Nothing is compressed and every date is fixed, so the
same bytes come out of every run.
"""

import pathlib
import zipfile

XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006"
TYPES = "application/vnd.openxmlformats"

PARTS = {
    "[Content_Types].xml": f"""{XML}<Types xmlns="{PACKAGE}/content-types">
<Default Extension="rels" ContentType="{TYPES}-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="{TYPES}-officedocument.wordprocessingml.document.main+xml"/>
</Types>
""",
    "_rels/.rels": f"""{XML}<Relationships xmlns="{PACKAGE}/relationships">
<Relationship Id="rId1" Type="{OFFICE}/officeDocument" Target="word/document.xml"/>
</Relationships>
""",
    "word/document.xml": f"""{XML}<w:document xmlns:w="{WORD}">
<w:body>
<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>The control</w:t></w:r></w:p>
<w:p><w:r><w:t>Word opens this clean.</w:t></w:r></w:p>
<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>
</w:body>
</w:document>
""",
}


TABLE = (
    '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>'
    '<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>'
    "<w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"
)
PARAGRAPH = "<w:p><w:r><w:t>cell</w:t></w:r></w:p>"
OUT_OF_ORDER = TABLE.format(PARAGRAPH + TABLE.format(PARAGRAPH)) + "<w:p/>\n"


def write(name: str, parts: dict[str, str]) -> None:
    path = pathlib.Path(__file__).with_name(name)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_STORED) as package:
        for part, text in parts.items():
            info = zipfile.ZipInfo(part, date_time=(1980, 1, 1, 0, 0, 0))
            package.writestr(info, text.encode("utf-8"))


def main() -> None:
    write("control.docx", PARTS)
    document = PARTS["word/document.xml"].replace(
        "<w:sectPr>", OUT_OF_ORDER + "<w:sectPr>"
    )
    write("needs-repair.docx", PARTS | {"word/document.xml": document})


if __name__ == "__main__":
    main()
