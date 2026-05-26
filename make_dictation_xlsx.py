import html
import sys
import zipfile
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")

source = Path("5.9听写.xlsx")
out = Path("5.26听写.xlsx")

words = [
    "electrified",
    "charge",
    "attract",
    "repel",
    "Coulomb",
    "atom",
    "nucleus",
    "proton",
    "neutron",
    "electron",
    "neutral",
    "friction",
    "transfer",
    "conductor",
    "insulator",
    "current",
    "circuit",
    "series",
    "parallel",
    "voltage",
]

strings = ["序号", "单词", *words]


def shared_string(value: str) -> str:
    escaped = html.escape(value)
    return f'<si><t>{escaped}</t><phoneticPr fontId="1" type="noConversion"/></si>'


shared_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    f'count="{len(strings)}" uniqueCount="{len(strings)}">'
    + "".join(shared_string(value) for value in strings)
    + "</sst>"
)

rows = [
    '<row r="1" spans="1:2" ht="30" customHeight="1">'
    '<c r="A1" s="3" t="s"><v>0</v></c>'
    '<c r="B1" s="5" t="s"><v>1</v></c>'
    "</row>"
]

for index, _word in enumerate(words, start=1):
    row_number = index + 1
    shared_index = index + 1
    rows.append(
        f'<row r="{row_number}" spans="1:2" ht="30" customHeight="1">'
        f'<c r="A{row_number}" s="3"><v>{index}</v></c>'
        f'<c r="B{row_number}" s="4" t="s"><v>{shared_index}</v></c>'
        "</row>"
    )

for row_number in range(22, 27):
    rows.append(
        f'<row r="{row_number}" spans="1:2" ht="30" customHeight="1">'
        f'<c r="A{row_number}" s="3"/>'
        f'<c r="B{row_number}" s="4"/>'
        "</row>"
    )

sheet_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
    'mc:Ignorable="x14ac xr xr2 xr3" '
    'xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" '
    'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" '
    'xmlns:xr2="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2" '
    'xmlns:xr3="http://schemas.microsoft.com/office/spreadsheetml/2016/revision3" '
    'xr:uid="{67D3B4F2-8E2E-DE40-BE77-458D5E99502C}">'
    '<dimension ref="A1:B26"/>'
    '<sheetViews><sheetView tabSelected="1" zoomScaleNormal="100" workbookViewId="0">'
    '<selection activeCell="B2" sqref="B2"/>'
    "</sheetView></sheetViews>"
    '<sheetFormatPr baseColWidth="10" defaultRowHeight="30" customHeight="1"/>'
    '<cols><col min="1" max="1" width="6" style="1" bestFit="1" customWidth="1"/>'
    '<col min="2" max="2" width="41.83203125" style="2" customWidth="1"/>'
    '<col min="6" max="6" width="29.33203125" bestFit="1" customWidth="1"/></cols>'
    "<sheetData>"
    + "".join(rows)
    + "</sheetData>"
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
    "</worksheet>"
)

with zipfile.ZipFile(source, "r") as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == "xl/sharedStrings.xml":
            data = shared_xml.encode("utf-8")
        elif item.filename == "xl/worksheets/sheet1.xml":
            data = sheet_xml.encode("utf-8")
        zout.writestr(item, data)

print(out.resolve())
for index, word in enumerate(words, start=1):
    print(f"{index}. {word}")
