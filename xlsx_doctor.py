#!/usr/bin/env python3
"""xlsx-doctor: find out why Python cannot read an Excel file, and repair a copy.

    python xlsx_doctor.py report.xlsx              explain what is wrong
    python xlsx_doctor.py report.xlsx --fix        write report.fixed.xlsx
    python xlsx_doctor.py ./inbox --fix            check a whole folder
    python xlsx_doctor.py report.xlsx --shared-strings
                                                   store text the way Excel does

In code, before python-calamine or pandas:

    from xlsx_doctor import fix_bytes
    pd.read_excel(io.BytesIO(fix_bytes(raw)), engine="calamine")

Pure Python 3.9+, standard library only. The original file is never changed.
MIT license. https://github.com/chaboss-work/xlsx-doctor
"""
from __future__ import annotations

import argparse
import io
import json
import re
import struct
import sys
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

__version__ = "0.2.0"
EXCEL_SUFFIXES = {".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb", ".xls"}
FLAG_ENCRYPTED, FLAG_DESCRIPTOR = 0x01, 0x08
ZIP64 = 0xFFFFFFFF


@dataclass
class Problem:
    code: str
    message: str
    advice: str
    fixable: bool = False


@dataclass
class Report:
    kind: str = "unknown"
    problems: list[Problem] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return self.kind == "xlsx" and not self.problems

    @property
    def fixable(self) -> bool:
        return bool(self.problems) and all(p.fixable for p in self.problems)

    def add(self, code: str, message: str, advice: str, fixable: bool = False) -> None:
        self.problems.append(Problem(code, message, advice, fixable))


@dataclass
class Entry:
    """One file inside the archive, as the two zip headers describe it."""
    name: str
    offset: int      # where the local header starts
    central: dict
    local: dict


def _entries(data: bytes) -> list[Entry]:
    """Read every central header together with the local header it points to."""
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        start, infos = archive.start_dir, archive.infolist()
    keys, result, pos = ("flags", "method", "stamp", "crc", "packed", "size"), [], start
    for info in infos:
        c = struct.unpack("<4s6H3L5H2L", data[pos:pos + 46])
        if c[0] != b"PK\x01\x02":
            raise zipfile.BadZipFile("central directory is damaged")
        raw_name = data[pos + 46:pos + 46 + c[10]]
        pos += 46 + c[10] + c[11] + c[12]
        at = info.header_offset
        head = data[at:at + 30]
        if len(head) < 30 or head[:4] != b"PK\x03\x04":
            raise zipfile.BadZipFile(f"local header of {info.filename} is missing")
        h = struct.unpack("<4s5H3L2H", head)
        central = dict(zip(keys, (c[3], c[4], (c[5], c[6]), c[7], c[8], c[9])), name=raw_name)
        local = dict(zip(keys, (h[2], h[3], (h[4], h[5]), h[6], h[7], h[8])),
                     name=data[at + 30:at + 30 + h[9]])
        result.append(Entry(info.filename, at, central, local))
    return result


def _differences(entry: Entry) -> set[str]:
    """Which fields the two headers disagree on (legal differences are skipped)."""
    c, l = entry.central, entry.local
    fields = {"name", "method", "stamp"}
    if not l["flags"] & FLAG_DESCRIPTOR:          # otherwise the sizes follow the data
        fields |= {"crc", "packed", "size"}
    return {k for k in fields if c[k] != l[k]
            and not (k in ("packed", "size") and ZIP64 in (c[k], l[k]))}


def _describe_non_zip(data: bytes, report: Report) -> None:
    head = data[:4096].lstrip(b"\xef\xbb\xbf\r\n\t ")
    low = head.lower()
    if not data:
        report.add("empty", "The file is empty (0 bytes).", "Download or export it again.")
    elif data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        if "EncryptedPackage".encode("utf-16-le") in data:
            report.kind = "encrypted"
            report.add("password", "The workbook is protected with a password.",
                       "Open it in Excel and save it without a password, "
                       "or decrypt it with the msoffcrypto-tool package.")
        else:
            report.kind = "xls"
            report.add("old-xls", "This is the old binary .xls format, not .xlsx.",
                       'Read it with pandas.read_excel(path, engine="xlrd"), '
                       "or save it as .xlsx in Excel.")
    elif b"urn:schemas-microsoft-com:office:spreadsheet" in low:
        report.kind = "xml2003"
        report.add("xml-2003", "This is an XML Spreadsheet 2003 file with an Excel extension.",
                   "Open it in Excel and save it as .xlsx.")
    elif low.startswith((b"<!doctype html", b"<html", b"<table", b"<meta", b"<head", b"<div")):
        report.kind = "html"
        report.add("html", "This is a web page with an Excel extension.",
                   "If it is a report, read it with pandas.read_html(path). "
                   "If it is a login or error page, the download itself failed.")
    elif data[:4] == b"PK\x03\x04":
        report.add("cut-off", "The archive has no end record: the file is cut off.",
                   "Download it again and compare the file size.")
    elif data[:4] == b"%PDF":
        report.kind = "pdf"
        report.add("pdf", "This is a PDF file with an Excel extension.", "Ask for the real workbook.")
    elif data[:2] in (b"\xff\xfe", b"\xfe\xff") or (b"\0" not in head and any(
            sep in head.splitlines()[0] for sep in (b",", b";", b"\t", b"|"))):
        report.kind = "text"
        report.add("csv", "This looks like a CSV or text file with an Excel extension.",
                   'Read it with pandas.read_csv(path, sep=None, engine="python").')
    else:
        report.add("unknown", "This is not an Excel file: the content matches no known format.",
                   "Check where the file came from.")


def diagnose(data: bytes) -> Report:
    """Explain what is wrong with a workbook given as bytes."""
    report = Report()
    if not zipfile.is_zipfile(io.BytesIO(data)):
        _describe_non_zip(data, report)
        return report
    try:
        entries = _entries(data)
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            encrypted = any(e.central["flags"] & FLAG_ENCRYPTED for e in entries)
            broken = None if encrypted else archive.testzip()
            mimetype = archive.read("mimetype") if "mimetype" in archive.namelist() else b""
    except (zipfile.BadZipFile, struct.error, EOFError, NotImplementedError) as error:
        report.add("damaged", f"The archive is damaged: {error}.", "Download or export it again.")
        return report

    names = {e.name for e in entries}
    if "xl/workbook.xml" in names:
        report.kind = "xlsx"
    elif "xl/workbook.bin" in names:
        report.kind = "xlsb"
        report.add("xlsb", "This is a binary .xlsb workbook.",
                   'Read it with pandas.read_excel(path, engine="calamine") '
                   'or engine="pyxlsb"; openpyxl cannot.')
    elif b"opendocument.spreadsheet" in mimetype:
        report.kind = "ods"
        report.add("ods", "This is an OpenDocument .ods spreadsheet with an Excel extension.",
                   'Read it with pandas.read_excel(path, engine="odf") or engine="calamine".')
    else:
        report.kind = "zip"
        report.add("not-a-workbook", "This is a zip archive without xl/workbook.xml inside.",
                   "Unzip it: the workbook may be inside, or it is another Office file.")
    if encrypted:
        report.add("zip-password", "The parts inside the archive are encrypted.",
                   "Ask for a copy without a password.")
    if broken:
        report.add("bad-data", f"The data of {broken} is damaged (wrong checksum).",
                   "Download or export the file again.")

    stamps = [e.name for e in entries if _differences(e) == {"stamp"}]
    others = [(e.name, _differences(e)) for e in entries if _differences(e) - {"stamp"}]
    if stamps:
        report.add("header-time",
                   f"{len(stamps)} of {len(entries)} parts have a different time in the two zip "
                   f"headers, for example {stamps[0]}. Excel ignores this, python-calamine 0.11.0 "
                   'stops with "Cannot detect file format".',
                   "Run with --fix, or call fix_bytes() before reading.", fixable=not encrypted)
    for name, fields in others:
        report.add("header-mismatch",
                   f"The two zip headers of {name} disagree on: {', '.join(sorted(fields))}.",
                   "Open the file in Excel and save it again. Not repaired automatically: "
                   "it is not clear which header is right.")
    return report


def fix_bytes(data: bytes) -> bytes:
    """Return a repaired copy, or the same object if there is nothing safe to repair.

    The only change: the time in a local header is set to the time in the central
    directory. Every byte of the content stays as it was.
    """
    if not zipfile.is_zipfile(io.BytesIO(data)):
        return data
    try:
        entries = _entries(data)
    except (zipfile.BadZipFile, struct.error):
        return data
    todo = [e for e in entries if _differences(e) == {"stamp"}
            and not e.central["flags"] & FLAG_ENCRYPTED]
    if not todo:
        return data
    fixed = bytearray(data)
    for entry in todo:
        struct.pack_into("<2H", fixed, entry.offset + 10, *entry.central["stamp"])
    return bytes(fixed)


# --- inline strings -> shared strings -------------------------------------------------------------
# openpyxl and some export tools write text inside the cell (t="inlineStr"). That is valid, but some
# importers skip such cells and load nothing. Excel itself keeps text in xl/sharedStrings.xml.

STRINGS_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"
STRINGS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
INLINE_CELL = re.compile(
    rb'<c(?P<before>\s[^<>]*?)?\st="inlineStr"(?P<after>[^<>]*)>\s*'
    rb"<is>(?P<text>.*?)</is>\s*</c>", re.S)
SHEET = re.compile(r"xl/worksheets/[^/]+\.xml")


def count_inline_strings(data: bytes) -> int:
    """How many cells keep their text inside the cell."""
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        return sum(len(INLINE_CELL.findall(archive.read(n)))
                   for n in archive.namelist() if SHEET.fullmatch(n))


def to_shared_strings(data: bytes) -> bytes:
    """Return a copy with every inline string moved to xl/sharedStrings.xml, as Excel does.

    Formatting inside the text is kept. Everything else in the workbook stays byte for byte the same.
    Returns the same object if there is nothing to move.
    """
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        infos = archive.infolist()
        parts = {i.filename: archive.read(i) for i in infos}
    if "xl/workbook.xml" not in parts:
        raise ValueError("this is not an .xlsx workbook")
    if not any(INLINE_CELL.search(parts[n]) for n in parts if SHEET.fullmatch(n)):
        return data

    name = "xl/sharedStrings.xml"
    table = parts.get(name)
    if table is None:
        table = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                 f'<sst xmlns="{MAIN_NS}"></sst>').encode()
        types, rels = "[Content_Types].xml", "xl/_rels/workbook.xml.rels"
        if b"</Types>" not in parts.get(types, b"") or b"</Relationships>" not in parts.get(rels, b""):
            raise ValueError("the workbook uses an unusual XML layout; open and save it in Excel")
        parts[types] = parts[types].replace(
            b"</Types>", f'<Override PartName="/{name}" ContentType="{STRINGS_TYPE}"/></Types>'.encode())
        used = set(re.findall(rb'\sId="([^"]+)"', parts[rels]))
        new_id = next(i for i in (f"rId{n}".encode() for n in range(1, len(used) + 2)) if i not in used)
        parts[rels] = parts[rels].replace(
            b"</Relationships>", b'<Relationship Id="' + new_id + b'" Type="' + STRINGS_REL.encode()
            + b'" Target="sharedStrings.xml"/></Relationships>')
    elif b"</sst>" not in table:
        raise ValueError("the workbook uses an unusual XML layout; open and save it in Excel")

    start = len(re.findall(rb"<si[\s>/]", table))
    index: dict[bytes, int] = {}

    def move(match: re.Match[bytes]) -> bytes:
        number = index.setdefault(match["text"], start + len(index))
        return (b"<c" + (match["before"] or b"") + b' t="s"' + match["after"]
                + b"><v>" + str(number).encode() + b"</v></c>")

    for part in parts:
        if SHEET.fullmatch(part):
            parts[part] = INLINE_CELL.sub(move, parts[part])
    items = b"".join(b"<si>" + text + b"</si>" for text in index)
    table = re.sub(rb'\s(?:count|uniqueCount)="\d+"', b"", table, count=2)      # optional, now outdated
    parts[name] = table.replace(b"</sst>", items + b"</sst>")

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as archive:
        for info in infos:
            archive.writestr(info, parts[info.filename], compress_type=info.compress_type)
        if name not in {i.filename for i in infos}:
            archive.writestr(name, parts[name])
    return out.getvalue()


def same_content(before: bytes, after: bytes) -> bool:
    """True if both archives hold the same parts with the same bytes."""
    with zipfile.ZipFile(io.BytesIO(before)) as a, zipfile.ZipFile(io.BytesIO(after)) as b:
        return a.namelist() == b.namelist() and all(a.read(n) == b.read(n) for n in a.namelist())


def _files(paths: list[str]) -> list[Path]:
    found: list[Path] = []
    for item in map(Path, paths):
        if item.is_dir():
            found += sorted(p for p in item.rglob("*") if p.suffix.lower() in EXCEL_SUFFIXES
                            and not {".fixed", ".shared"} & set(p.suffixes) and not p.name.startswith("~$"))
        else:
            found.append(item)
    return found


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="xlsx-doctor", description="Explain why an Excel file does not open in Python.")
    parser.add_argument("paths", nargs="+", help="files or folders")
    parser.add_argument("--fix", action="store_true", help="write a repaired copy: name.fixed.xlsx")
    parser.add_argument("--shared-strings", action="store_true",
                        help="write name.shared.xlsx with text stored the way Excel does")
    parser.add_argument("--json", action="store_true", help="print the result as JSON")
    parser.add_argument("--version", action="version", version=__version__)
    args = parser.parse_args(argv)

    results, exit_code = [], 0
    for path in _files(args.paths):
        row = {"file": str(path), "kind": "unreadable", "problems": [], "fixed": None,
               "inline_strings": 0, "converted": None}
        results.append(row)
        try:
            data = path.read_bytes()
        except OSError as error:
            row["problems"] = [{"code": "no-access", "message": str(error),
                                "advice": "Check the path and close the file in Excel."}]
            exit_code = 2
            continue
        report = diagnose(data)
        row["kind"], row["problems"] = report.kind, [vars(p) for p in report.problems]
        if report.problems:
            exit_code = max(exit_code, 1)
        if args.fix and report.fixable:
            fixed = fix_bytes(data)
            target = path.with_name(f"{path.stem}.fixed{path.suffix}")
            if diagnose(fixed).ok and same_content(data, fixed):
                target.write_bytes(fixed)
                row["fixed"] = str(target)
        if report.ok or row["fixed"]:
            good = fix_bytes(data)
            row["inline_strings"] = count_inline_strings(good)
            if args.shared_strings and row["inline_strings"]:
                target = path.with_name(f"{path.stem}.shared{path.suffix}")
                try:
                    target.write_bytes(to_shared_strings(good))
                    row["converted"] = str(target)
                except ValueError as error:
                    row["problems"].append({"code": "layout", "message": f"Not converted: {error}.",
                                            "advice": "The original file is unchanged."})
                    exit_code = max(exit_code, 1)

    if args.json:
        print(json.dumps(results, indent=2, ensure_ascii=False))
        return exit_code
    if not results:
        print("No Excel files found.")
    for row in results:
        print(f"{row['file']}: {'OK' if not row['problems'] else row['kind']}")
        for problem in row["problems"]:
            print(f"  - {problem['message']}\n    {problem['advice']}")
        if row["fixed"]:
            print(f"  Repaired copy: {row['fixed']} (all parts identical to the original)")
        if row["converted"]:
            print(f"  {row['inline_strings']} text cells moved to shared strings: {row['converted']}")
        elif row["inline_strings"]:
            print(f"  Note: {row['inline_strings']} text cells are inline strings. That is valid, but if a "
                  "program imports nothing from this file, try --shared-strings.")
    return exit_code


if __name__ == "__main__":
    sys.exit(main())
