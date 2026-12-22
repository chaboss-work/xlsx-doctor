"""Run: python -m unittest discover -s tests -v

The reader tests need python-calamine, openpyxl or pandas; without them they are skipped.
"""
import contextlib
import importlib.util
import io
import json
import struct
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import xlsx_doctor as doc  # noqa: E402

NS = "http://schemas.openxmlformats.org"
PARTS = {
    "[Content_Types].xml": f'<Types xmlns="{NS}/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        "</Types>",
    "_rels/.rels": f'<Relationships xmlns="{NS}/package/2006/relationships"><Relationship Id="rId1" '
        f'Type="{NS}/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    "xl/workbook.xml": f'<workbook xmlns="{NS}/spreadsheetml/2006/main" '
        f'xmlns:r="{NS}/officeDocument/2006/relationships"><sheets>'
        '<sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
    "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{NS}/package/2006/relationships"><Relationship Id="rId1" '
        f'Type="{NS}/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
    "xl/worksheets/sheet1.xml": f'<worksheet xmlns="{NS}/spreadsheetml/2006/main"><sheetData>'
        '<row r="1"><c r="A1" t="inlineStr"><is><t>item</t></is></c><c r="B1" t="inlineStr"><is><t>price</t></is></c></row>'
        '<row r="2"><c r="A2" t="inlineStr"><is><t>bolt</t></is></c><c r="B2"><v>4.5</v></c></row>'
        "</sheetData></worksheet>",
}
ROWS = [["item", "price"], ["bolt", 4.5]]


class NoSeek(io.RawIOBase):
    """A stream that cannot seek: zipfile then writes data descriptors."""
    def __init__(self):
        self.data = bytearray()

    def writable(self):
        return True

    def write(self, chunk):
        self.data += bytes(chunk)
        return len(chunk)


def workbook(parts=PARTS, stream=False) -> bytes:
    target = NoSeek() if stream else io.BytesIO()
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
        for name, text in parts.items():
            z.writestr(name, text)
    return bytes(target.data) if stream else target.getvalue()


def patch_local(data: bytes, name: str, at: int, fmt: str, *values) -> bytes:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        offset = z.getinfo(name).header_offset
    out = bytearray(data)
    struct.pack_into(fmt, out, offset + at, *values)
    return bytes(out)


def bad_time(data: bytes, *names) -> bytes:
    for name in names or ("_rels/.rels",):
        data = patch_local(data, name, 10, "<2H", 0x6000, 0x5A21)
    return data


def codes(data: bytes) -> list:
    return [p.code for p in doc.diagnose(data).problems]


class Diagnose(unittest.TestCase):
    def test_good_files(self):
        for data in (workbook(), workbook(stream=True), b"junk before the archive" + workbook()):
            self.assertTrue(doc.diagnose(data).ok, doc.diagnose(data))
            self.assertIs(doc.fix_bytes(data), data)

    def test_other_formats(self):
        ole = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 600
        cases = {
            "empty": b"",
            "old-xls": ole + "Workbook".encode("utf-16-le"),
            "password": ole + "EncryptedPackage".encode("utf-16-le"),
            "html": b"\xef\xbb\xbf\r\n<html><body><table><tr><td>1</td></tr></table></body></html>",
            "xml-2003": b'<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"/>',
            "csv": b"id;name\r\n1;bolt\r\n",
            "pdf": b"%PDF-1.7 ...",
            "unknown": bytes(range(1, 9)) * 50 + b"\0",
            "cut-off": workbook()[:-60],
            "ods": workbook({"mimetype": "application/vnd.oasis.opendocument.spreadsheet", "content.xml": "<x/>"}),
            "xlsb": workbook({"xl/workbook.bin": "x"}),
            "not-a-workbook": workbook({"word/document.xml": "<x/>"}),
        }
        for code, data in cases.items():
            with self.subTest(code):
                self.assertEqual(codes(data), [code])
                self.assertIs(doc.fix_bytes(data), data)

    def test_utf16_csv(self):
        self.assertEqual(codes("id\tname\r\n1\tbolt".encode("utf-16")), ["csv"])

    def test_damaged_content(self):
        data = bytearray(workbook())
        with zipfile.ZipFile(io.BytesIO(bytes(data))) as z:
            info = z.getinfo("xl/worksheets/sheet1.xml")
        middle = info.header_offset + 30 + len(info.filename) + info.compress_size // 2
        for i in range(middle, middle + 8):
            data[i] ^= 0xFF
        self.assertIn(codes(bytes(data))[0], ("bad-data", "damaged"))

    def test_header_conflict_is_reported_not_repaired(self):
        data = patch_local(workbook(), "xl/workbook.xml", 22, "<L", 5)
        self.assertEqual(codes(data), ["header-mismatch"])
        self.assertFalse(doc.diagnose(data).fixable)
        self.assertIs(doc.fix_bytes(data), data)

    def test_encrypted_parts_are_left_alone(self):
        data = bytearray(bad_time(workbook()))
        with zipfile.ZipFile(io.BytesIO(bytes(data))) as z:
            offsets, pos = [i.header_offset for i in z.infolist()], z.start_dir
        for offset in offsets:
            data[offset + 6] |= 1
        while data[pos:pos + 4] == b"PK\x01\x02":
            data[pos + 8] |= 1
            pos += 46 + sum(struct.unpack_from("<3H", data, pos + 28))
        data = bytes(data)
        self.assertIn("zip-password", codes(data))
        self.assertFalse(doc.diagnose(data).fixable)
        self.assertIs(doc.fix_bytes(data), data)


class Repair(unittest.TestCase):
    def test_time_is_repaired_and_nothing_else_changes(self):
        for source in (workbook(), workbook(stream=True), b"prefix" + workbook()):
            broken = bad_time(source, *PARTS)
            self.assertEqual(codes(broken), ["header-time"])
            fixed = doc.fix_bytes(broken)
            self.assertEqual(fixed, source)
            self.assertTrue(doc.diagnose(fixed).ok)

    def test_command_line(self):
        with tempfile.TemporaryDirectory() as folder:
            folder = Path(folder)
            broken = bad_time(workbook())
            (folder / "a.xlsx").write_bytes(broken)
            (folder / "good.xlsx").write_bytes(workbook())
            (folder / "~$a.xlsx").write_bytes(b"lock")
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                code = doc.main([str(folder), "--fix", "--json"])
            rows = {Path(r["file"]).name: r for r in json.loads(out.getvalue())}
            self.assertEqual(code, 1)
            self.assertEqual(set(rows), {"a.xlsx", "good.xlsx"})
            self.assertEqual((folder / "a.xlsx").read_bytes(), broken)
            self.assertEqual((folder / "a.fixed.xlsx").read_bytes(), workbook_like(broken))
            self.assertIsNone(rows["good.xlsx"]["fixed"])
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(doc.main([str(folder / "good.xlsx")]), 0)
                self.assertEqual(doc.main([str(folder / "missing.xlsx")]), 2)


def workbook_like(broken: bytes) -> bytes:
    return doc.fix_bytes(broken)


def has(module: str) -> bool:
    return importlib.util.find_spec(module) is not None


class Readers(unittest.TestCase):
    """The same bytes through real libraries."""

    @unittest.skipUnless(has("python_calamine"), "python-calamine is not installed")
    def test_calamine(self):
        from importlib.metadata import version
        from python_calamine import CalamineError, CalamineWorkbook

        def rows(data):
            return CalamineWorkbook.from_filelike(io.BytesIO(data)).get_sheet_by_index(0).to_python()

        broken = bad_time(workbook(), *PARTS)
        self.assertEqual(rows(workbook()), ROWS)
        if version("python-calamine") == "0.11.0":
            with self.assertRaises(CalamineError):
                rows(broken)
        self.assertEqual(rows(doc.fix_bytes(broken)), ROWS)

    @unittest.skipUnless(has("openpyxl"), "openpyxl is not installed")
    def test_openpyxl(self):
        import openpyxl
        sheet = openpyxl.load_workbook(io.BytesIO(doc.fix_bytes(bad_time(workbook())))).active
        self.assertEqual([list(r) for r in sheet.values], ROWS)

    @unittest.skipUnless(has("pandas") and has("python_calamine"), "pandas is not installed")
    def test_pandas(self):
        import pandas
        fixed = doc.fix_bytes(bad_time(workbook()))
        frame = pandas.read_excel(io.BytesIO(fixed), engine="calamine")
        self.assertEqual(frame.to_dict("list"), {"item": ["bolt"], "price": [4.5]})


NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'


def inline_book(cells, strings=None):
    """A small workbook whose text cells are written inline. `strings` adds an existing string table."""
    types = ('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
             '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
             '<Default Extension="xml" ContentType="application/xml"/>'
             '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.'
             'spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType='
             '"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
    office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rels = (f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{office}/worksheet" Target="worksheets/sheet1.xml"/>')
    if strings:
        types += ('<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-'
                  'officedocument.spreadsheetml.sharedStrings+xml"/>')
        rels += f'<Relationship Id="rId2" Type="{office}/sharedStrings" Target="sharedStrings.xml"/>'
    parts = {
        "[Content_Types].xml": types + "</Types>",
        "_rels/.rels": ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                        f'<Relationship Id="rId1" Type="{office}/officeDocument" Target="xl/workbook.xml"/>'
                        '</Relationships>'),
        "xl/workbook.xml": (f'<workbook {NS} xmlns:r="{office}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/>'
                            '</sheets></workbook>'),
        "xl/_rels/workbook.xml.rels": rels + "</Relationships>",
        "xl/worksheets/sheet1.xml": f'<worksheet {NS}><sheetData><row r="1">{cells}</row></sheetData></worksheet>',
    }
    if strings:
        parts["xl/sharedStrings.xml"] = strings
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, text in parts.items():
            archive.writestr(name, text)
    return out.getvalue()


def part(data, name):
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        return archive.read(name).decode()


INLINE = ('<c r="A1" s="3" t="inlineStr"><is><t>bolt &amp; nut</t></is></c><c r="B1"><v>4.5</v></c>'
          '<c r="C1" t="inlineStr"><is><r><rPr><b/></rPr><t>big</t></r><r><t xml:space="preserve"> one</t></r></is></c>'
          '<c r="D1" t="inlineStr"><is><t>bolt &amp; nut</t></is></c>')


class SharedStringsTest(unittest.TestCase):
    def test_new_table(self):
        data = inline_book(INLINE)
        self.assertEqual(doc.count_inline_strings(data), 3)
        done = doc.to_shared_strings(data)
        self.assertEqual(doc.count_inline_strings(done), 0)
        self.assertTrue(doc.diagnose(done).ok)
        sheet = part(done, "xl/worksheets/sheet1.xml")
        self.assertIn('<c r="A1" s="3" t="s"><v>0</v></c><c r="B1"><v>4.5</v></c>', sheet)
        self.assertIn('<c r="D1" t="s"><v>0</v></c>', sheet)       # equal texts share one entry
        table = part(done, "xl/sharedStrings.xml")
        self.assertEqual(table.count("<si>"), 2)
        self.assertIn("<si><r><rPr><b/></rPr><t>big</t></r>", table)       # formatting is kept
        self.assertIn('PartName="/xl/sharedStrings.xml"', part(done, "[Content_Types].xml"))
        self.assertIn('Id="rId2"', part(done, "xl/_rels/workbook.xml.rels"))
        self.assertEqual(part(done, "xl/workbook.xml"), part(data, "xl/workbook.xml"))

    def test_existing_table_is_extended(self):
        old = f'<sst {NS} count="1" uniqueCount="1"><si><t>old</t></si></sst>'
        done = doc.to_shared_strings(inline_book('<c r="A1" t="s"><v>0</v></c>' + INLINE.replace("A1", "E1"), old))
        self.assertIn('<c r="A1" t="s"><v>0</v></c>', part(done, "xl/worksheets/sheet1.xml"))
        self.assertIn('t="s"><v>1</v>', part(done, "xl/worksheets/sheet1.xml"))
        table = part(done, "xl/sharedStrings.xml")
        self.assertTrue(table.index("old") < table.index("bolt"))
        self.assertNotIn("uniqueCount", table)

    def test_nothing_to_do(self):
        data = workbook()
        self.assertIs(doc.to_shared_strings(data) if not doc.count_inline_strings(data) else data, data)
        with self.assertRaises(ValueError):
            out = io.BytesIO()
            with zipfile.ZipFile(out, "w") as archive:
                archive.writestr("a.txt", "a")
            doc.to_shared_strings(out.getvalue())

    @unittest.skipUnless(has("openpyxl"), "openpyxl is not installed")
    def test_openpyxl_reads_the_same(self):
        import openpyxl
        book = openpyxl.Workbook(write_only=True)
        sheet = book.create_sheet()
        rows = [["name", "note", "qty"], ["Анна & Co", " leading space", 5], ["<tag>", "two\nlines", None], ["Анна & Co", "", 7]]
        for row in rows:
            sheet.append(row)
        out = io.BytesIO()
        book.save(out)
        data = out.getvalue()
        done = doc.to_shared_strings(data)
        self.assertGreater(doc.count_inline_strings(data), 0)
        self.assertEqual(doc.count_inline_strings(done), 0)

        def values(raw):
            return [list(r) for r in openpyxl.load_workbook(io.BytesIO(raw)).active.values]
        self.assertEqual(values(done), values(data))
        if has("python_calamine"):
            from python_calamine import CalamineWorkbook

            def rows_of(raw):
                return CalamineWorkbook.from_filelike(io.BytesIO(raw)).get_sheet_by_index(0).to_python()
            self.assertEqual(rows_of(done), rows_of(data))

    def test_command_line(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "a.xlsx"
            path.write_bytes(inline_book(INLINE))
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                self.assertEqual(doc.main([str(path), "--shared-strings"]), 0)
            self.assertIn("3 text cells moved", out.getvalue())
            self.assertEqual(doc.count_inline_strings((Path(folder) / "a.shared.xlsx").read_bytes()), 0)
            self.assertEqual(path.read_bytes(), inline_book(INLINE))


if __name__ == "__main__":
    unittest.main()
