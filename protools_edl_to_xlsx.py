#!/usr/bin/env python3
"""
Pro Tools "Export Session Info as Text" -> cleaned, sorted Excel sheet.
Uses only the Python standard library (nothing to install).

What it does
  1. Reads the tab-delimited Pro Tools text export (all tracks).
  2. Keeps only the first channel of each track (drops the duplicate .A2 row
     of every stereo clip).
  3. Drops muted clips (use --keep-muted to keep them).
  4. Strips Pro Tools suffixes from clip names (use --raw-names to keep them).
  5. Merges all tracks and sorts by start time (ties stay in track order).
  6. Writes an .xlsx. Timecode stays as hh:mm:ss:ff text, exactly as exported.

Usage
  python3 protools_edl_to_xlsx.py  export.txt [more.txt ...]
Output is saved next to each input as  <name>_cleaned.xlsx
"""
import argparse
import re
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

AUDIO_EXT = re.compile(r"\.(?:wav|aif|aiff|aifc|mp3|m4a|flac)(?=[.\-_]|$)", re.I)
TC = re.compile(r"^\d\d:\d\d:\d\d[:;]\d\d$")
CTRL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def read_text(path):
    raw = Path(path).read_bytes()
    for enc in ("utf-8", "mac_roman"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1")


def clean_name(name):
    """Remove Pro Tools clip-name suffixes, e.g.
    'Lost in the Lab_Full Mix.wav.new.01.Copy.01.new.01_01-04.A1' -> 'Lost in the Lab_Full Mix'
    'Forensic_Title_000_v027.new.02-02.A1'                         -> 'Forensic_Title_000_v027'
    """
    n = name
    m = AUDIO_EXT.search(n)
    if m:
        n = n[: m.start()]
    else:
        n = re.sub(r"(?:\.(?:new|Copy)\.\d+)+.*$", "", n)
        n = re.sub(r"\.[A-Za-z]\d?$", "", n)  # trailing .A1 / .L etc.
    return n.strip()


def parse(text):
    session = ""
    track = None
    rows = []
    for line in text.splitlines():
        parts = [p.strip() for p in line.split("\t")]
        if parts[0] == "SESSION NAME:" and len(parts) > 1:
            session = parts[1]
        elif parts[0] == "TRACK NAME:" and len(parts) > 1:
            track = parts[1]
        elif (
            len(parts) >= 7
            and parts[0].isdigit()
            and parts[1].isdigit()
            and TC.match(parts[3])
        ):
            rows.append(
                dict(track=track, ch=int(parts[0]), ev=int(parts[1]),
                     name=parts[2], start=parts[3], end=parts[4],
                     dur=parts[5], state=parts[6])
            )
    return session, rows


def process(rows, keep_muted=False, raw_names=False):
    first_ch = {}
    for r in rows:
        first_ch[r["track"]] = min(first_ch.get(r["track"], r["ch"]), r["ch"])
    kept = [r for r in rows if r["ch"] == first_ch[r["track"]]]
    n_after_channel = len(kept)
    if not keep_muted:
        kept = [r for r in kept if r["state"].lower() != "muted"]
    for r in kept:
        r["clean"] = r["name"] if raw_names else clean_name(r["name"])
    kept.sort(key=lambda r: r["start"])  # stable: ties keep track order
    return kept, n_after_channel


# ---------------------------------------------------------------- xlsx writer
HEADERS = ["CLIP NAME", "START TIME", "END TIME", "DURATION", None,
           "ORIGINAL CLIP NAME"]  # None = blank spacer column
WIDTHS = [52, 14, 14, 14, 4, 70]
HDR_ROW = 3

# cell styles (see STYLES below): 0 plain, 1 header, 2 timecode, 3 bold label
S_PLAIN, S_HEAD, S_TC, S_BOLD = 0, 1, 2, 3

STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="2">
<font><sz val="10"/><name val="Arial"/></font>
<font><b/><sz val="10"/><name val="Arial"/></font>
</fonts>
<fills count="3">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFDDDDDD"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="4">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyFont="1" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="center"/></xf>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"""

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""

WORKBOOK = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="Music EDL" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""

WORKBOOK_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""


def _col(i):  # 1 -> A
    return chr(64 + i)


def _cell(ref, text, style):
    t = escape(CTRL.sub("", str(text)))
    return (f'<c r="{ref}" s="{style}" t="inlineStr">'
            f'<is><t xml:space="preserve">{t}</t></is></c>')


def _row(n, cells):
    return f'<row r="{n}">{"".join(cells)}</row>'


def write_xlsx(path, session, rows):
    sheet_rows = [_row(1, [_cell("A1", "SESSION NAME:", S_BOLD),
                           _cell("B1", session, S_PLAIN)])]
    head = [_cell(f"{_col(c)}{HDR_ROW}", h, S_HEAD)
            for c, h in enumerate(HEADERS, 1) if h is not None]
    sheet_rows.append(_row(HDR_ROW, head))
    for n, r in enumerate(rows, HDR_ROW + 1):
        vals = [(1, r["clean"], S_PLAIN), (2, r["start"], S_TC),
                (3, r["end"], S_TC), (4, r["dur"], S_TC),
                (6, r["name"], S_PLAIN)]
        sheet_rows.append(_row(n, [_cell(f"{_col(c)}{n}", v, s) for c, v, s in vals]))

    cols = "".join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
                   for i, w in enumerate(WIDTHS, 1))
    top = HDR_ROW + 1
    sheet = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
             '<sheetViews><sheetView workbookViewId="0">'
             f'<pane ySplit="{HDR_ROW}" topLeftCell="A{top}" activePane="bottomLeft" state="frozen"/>'
             '<selection pane="bottomLeft" activeCell="A%d" sqref="A%d"/>'
             '</sheetView></sheetViews>'
             '<sheetFormatPr defaultRowHeight="13"/>'
             f'<cols>{cols}</cols>'
             f'<sheetData>{"".join(sheet_rows)}</sheetData></worksheet>') % (top, top)

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("xl/workbook.xml", WORKBOOK)
        z.writestr("xl/_rels/workbook.xml.rels", WORKBOOK_RELS)
        z.writestr("xl/styles.xml", STYLES)
        z.writestr("xl/worksheets/sheet1.xml", sheet)


# ------------------------------------------------------------------- driver
def convert(path, keep_muted=False, raw_names=False, out_dir=None, quiet=False):
    path = Path(path)
    session, rows = parse(read_text(path))
    if not rows:
        raise ValueError(f"{path.name}: no clip rows found - is this a Pro Tools "
                         "'Export Session Info as Text' file?")
    kept, n_ch = process(rows, keep_muted, raw_names)
    out = Path(out_dir or path.parent) / f"{path.stem}_cleaned.xlsx"
    write_xlsx(out, session, kept)
    if quiet:
        print(out)
    else:
        tracks = len({r["track"] for r in rows})
        print(f"{path.name}: {tracks} tracks, {len(rows)} rows read -> "
              f"{len(rows) - n_ch} duplicate-channel rows dropped, "
              f"{n_ch - len(kept)} muted dropped, {len(kept)} written")
        print(f"  saved {out}")
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("files", nargs="+", help="Pro Tools text export(s)")
    ap.add_argument("--keep-muted", action="store_true", help="keep muted clips")
    ap.add_argument("--raw-names", action="store_true", help="do not strip clip name suffixes")
    ap.add_argument("--out-dir", help="folder for the .xlsx (default: next to the input)")
    ap.add_argument("--quiet", action="store_true",
                    help="print only the saved file path (used by the app)")
    a = ap.parse_args()

    failed = False
    for f in a.files:
        try:
            convert(f, a.keep_muted, a.raw_names, a.out_dir, a.quiet)
        except Exception as e:  # report and carry on with the other files
            print(str(e), file=sys.stderr)
            failed = True
    sys.exit(2 if failed else 0)


if __name__ == "__main__":
    main()
