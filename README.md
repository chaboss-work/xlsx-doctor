# xlsx-doctor

Excel opens the file, Python says `CalamineError: Cannot detect file format`.
This script tells you why, and repairs a copy when it is safe.

One file, **pure Python 3.9+, nothing to install.** The original is never changed.

```bash
python xlsx_doctor.py report.xlsx            # explain what is wrong
python xlsx_doctor.py report.xlsx --fix      # write report.fixed.xlsx
python xlsx_doctor.py ./inbox --fix --json   # a whole folder, JSON output
```

```
report.xlsx: xlsx
  - 10 of 10 parts have a different time in the two zip headers, for example docProps/app.xml.
    Excel ignores this, python-calamine 0.11.0 stops with "Cannot detect file format".
    Run with --fix, or call fix_bytes() before reading.
  Repaired copy: report.fixed.xlsx (all parts identical to the original)
```

## The python-calamine 0.11.0 case
An `.xlsx` is a zip archive, and zip stores the time of every part twice. Some programs write two
different times. python-calamine 0.11.0 refuses such files, 0.10.0 reads them
([tafia/calamine#844](https://github.com/tafia/calamine/issues/844)).

You have three ways out:

1. Pin the old version: `python-calamine<0.11`.
2. Read with `openpyxl`, which ignores the difference but is slower.
3. Stay on 0.11.0 and repair the bytes before reading:

```python
import io
import pandas as pd
from xlsx_doctor import fix_bytes

raw = open("report.xlsx", "rb").read()
df = pd.read_excel(io.BytesIO(fix_bytes(raw)), engine="calamine")
```

`fix_bytes` copies the time from the central directory into the local header, 4 bytes per part.
The content is not touched. If there is nothing to repair, you get the same object back.
When calamine ships its own fix, you can delete the call.

## Text cells that another program shows as empty
Some libraries write text straight into the sheet (`inlineStr`) instead of the shared string table. openpyxl 3.1.5 does
this for every text cell. Excel reads both, but some importers only look at the table and show empty cells
([nextcloud/tables#3541](https://github.com/nextcloud/tables/issues/3541)).

```bash
python xlsx_doctor.py report.xlsx --shared-strings    # write report.shared.xlsx
```

In code: `to_shared_strings(raw_bytes)`. Values, formats and formatted text stay the same, the text only moves.

## What it recognises

| The file is really | Repaired? | What it tells you |
|---|---|---|
| `.xlsx` with two different times in the zip headers | yes, a copy | see above |
| `.xlsx` whose headers disagree on name, size or checksum | no | open and save it in Excel |
| Cut off or damaged archive | no | download it again |
| Workbook with a password | no | remove the password first |
| Old `.xls`, `.xlsb`, `.ods` | no | which pandas engine reads it |
| CSV, HTML, XML 2003 or PDF named `.xlsx` | no | which reader to use |

Exit codes: `0` everything is fine, `1` problems found, `2` a file could not be read.

## Limits
- It does not repair damaged data, formulas or styles.
- It loads each file into memory.
- The time fix is tested on generated workbooks with python-calamine 0.10.0 and 0.11.0, openpyxl 3.1.5,
  pandas 3.1.2 and polars 2.2.0. If your file still fails, open an issue with the output of
  `--json`. Please do not attach private workbooks.

Tests: `python -m unittest discover -s tests`

## More tools
Free: [python-file-tools](https://github.com/chaboss-work/python-file-tools), a folder organizer and a bulk renamer.
Paid ($9): [Python Automation Starter Pack](https://3d-room.exz.info/p/python-automation-pack) with a CSV cleaner,
an Excel report builder, a duplicate finder and a site monitor.

MIT license.
