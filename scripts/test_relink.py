"""保留原始 XML 的段落不可留下指向原文件的關係，否則輸出的 Word 會打不開。"""
import sys
import unittest
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import app  # noqa: E402

NS = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
)


class RelinkTest(unittest.TestCase):
    def relink(self, inner, images=None):
        xml = parse_xml(f"<w:p {NS}>{inner}</w:p>")
        document = Document()
        app.relink_xml(document, xml, images or {})
        return document, xml

    def test_old_ole_id_colliding_with_new_image_id_is_removed(self):
        buffer = BytesIO()
        Image.new("RGB", (4, 4)).save(buffer, "PNG")
        probe_document = Document()
        new_id = app.add_image_part(probe_document, {"blob": buffer.getvalue()})
        inner = (
            '<w:r><w:object><v:shape><v:imagedata r:id="rId500"/></v:shape>'
            f'<o:OLEObject r:id="{new_id}"/></w:object></w:r>'
        )
        document, xml = self.relink(inner, {"rId500": {"blob": buffer.getvalue()}})
        self.assertEqual(xml.xpath(".//*[local-name()='OLEObject']"), [])
        image_id = xml.xpath(".//*[local-name()='imagedata']")[0].get(qn("r:id"))
        self.assertIn(image_id, document.part.rels)

    def test_dangling_markers_and_controls_are_removed(self):
        inner = (
            '<w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId9"/></w:sectPr></w:pPr>'
            '<w:commentRangeStart w:id="0"/><w:r><w:footnoteReference w:id="1"/></w:r>'
            '<w:r><w:endnoteReference w:id="1"/></w:r><w:commentRangeEnd w:id="0"/>'
            '<w:r><w:commentReference w:id="0"/></w:r><w:r><w:object><w:control r:id="rId9"/></w:object></w:r>'
        )
        _document, xml = self.relink(inner)
        self.assertEqual(xml.xpath(app.DANGLING_XPATH + " | .//w:control"), [])


if __name__ == "__main__":
    unittest.main()
