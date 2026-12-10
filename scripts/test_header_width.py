import unittest
from docx import Document
from docx.oxml.ns import qn
import app

class HeaderWidthTest(unittest.TestCase):
    def test_header_fits_first_column_for_all_profiles(self):
        for key, profile in app.load_profiles().items():
            with self.subTest(profile=key):
                doc=Document(); app.set_section(profile,doc); app.add_exam_header(doc,profile,{})
                table=doc.tables[0]
                width=sum(col.w.twips for col in table._tbl.tblGrid.gridCol_lst)
                available=profile.width-profile.margins['left']-profile.margins['right']
                column=(available-profile.column_space*(profile.columns-1))//profile.columns
                self.assertLessEqual(width,column)
                self.assertFalse(table.autofit)
                self.assertEqual([c.width.twips for c in table.rows[0].cells],[col.w.twips for col in table._tbl.tblGrid.gridCol_lst])

    def test_preserved_single_column_uses_its_actual_width(self):
        doc=Document(); profile=app.load_profiles()['b4-vertical']; app.add_exam_header(doc,profile,{})
        grid=sum(c.w.twips for c in doc.tables[0]._tbl.tblGrid.gridCol_lst)
        section=doc.sections[0]; available=section.page_width.twips-section.left_margin.twips-section.right_margin.twips
        self.assertGreater(grid,available//2)
        self.assertLessEqual(grid,available)

if __name__=='__main__': unittest.main()
