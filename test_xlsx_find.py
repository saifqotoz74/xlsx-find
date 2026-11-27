import os, tempfile, unittest, zipfile
import xlsx_find as x

M = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'


def make():
    p = os.path.join(tempfile.mkdtemp(), "t.xlsx")
    with zipfile.ZipFile(p, "w") as z:
        z.writestr("xl/workbook.xml", '<workbook %s xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Orders" sheetId="1" r:id="rId1"/><sheet name="Old Data" sheetId="2" state="hidden" r:id="rId2"/></sheets></workbook>' % M)
        z.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="/xl/worksheets/sheet2.xml"/></Relationships>')
        z.writestr("xl/sharedStrings.xml", '<sst %s><si><t>Widget A-100</t></si><si><r><t>Gad</t></r><r><t>get</t></r></si></sst>' % M)
        z.writestr("xl/worksheets/sheet1.xml", '<worksheet %s><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1"><v>4521</v></c></row></sheetData></worksheet>' % M)
        z.writestr("xl/worksheets/sheet2.xml", '<worksheet %s><sheetData><row r="7"><c r="F7" t="s"><v>1</v></c><c r="G7" t="inlineStr"><is><t>widget a-100</t></is></c></row></sheetData></worksheet>' % M)
    return p


class T(unittest.TestCase):
    def test_contains_across_sheets_case_insensitive(self):
        h = x.find(make(), "widget a-100")
        self.assertEqual([(a, b) for a, b, _ in h], [("Orders", "A1"), ("Old Data", "G7")])

    def test_rich_text_shared_string(self):
        self.assertEqual(x.find(make(), "gadget")[0][:2], ("Old Data", "F7"))

    def test_number_exact(self):
        self.assertEqual(x.find(make(), "4521", exact=True)[0][:2], ("Orders", "C1"))
        self.assertEqual(x.find(make(), "452", exact=True), [])

    def test_case_flag_and_exit(self):
        p = make()
        self.assertEqual(x.find(p, "widget a-100", case=True)[0][1], "G7")
        self.assertEqual(x.main([p, "nope"]), 1)
        self.assertEqual(x.main([p, "4521"]), 0)


if __name__ == "__main__":
    unittest.main()
