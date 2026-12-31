"""在月报副本里保留单页公式。仅允许已知本页算式，跨表引用使用原提交缓存。"""

import re
import struct
from copy import deepcopy
from io import BytesIO
from zipfile import ZipFile

from lxml import etree as ET
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_to_tuple

from pages import NeedsReview, Source, q, signature_formula, xml


def legacy_formulas(data, name):
    import xlrd
    from xlrd.formula import FMLA_TYPE_CELL, FMLA_TYPE_SHARED, decompile_formula

    b = xlrd.open_workbook(file_contents=data, formatting_info=True, on_demand=True)
    out = {}
    try:
        b._position = b._sh_abs_posn[b.sheet_names().index(name)]

        def keep(row, col, raw, n, mode):
            try:
                s = decompile_formula(b, raw, n, mode, row, col, r1c1=0)
            except Exception:
                return
            if signature_formula(s):
                f = ET.Element(q("f"))
                f.text = s
                out[get_column_letter(col + 1) + str(row + 1)] = f

        while True:
            typ, n, d = b.get_record_parts()
            if typ == 10:
                break
            if typ == 6 and len(d) >= 23 and d[22] != 1:
                row, col = struct.unpack_from("<HH", d)
                keep(
                    row, col, d[22:], struct.unpack_from("<H", d, 20)[0], FMLA_TYPE_CELL
                )
            elif typ == 0x4BC:
                r, r2, c, c2, _, _, n = struct.unpack_from("<HHBBBBH", d)
                if (r2 - r + 1) * (c2 - c + 1) > 100000:
                    continue
                for row in range(r, r2 + 1):
                    for col in range(c, c2 + 1):
                        keep(row, col, d[10:], n, FMLA_TYPE_SHARED)
        return out
    finally:
        b.release_resources()


def features(raw, name):
    if raw[:4] == b"\xd0\xcf\x11\xe0":
        return legacy_formulas(raw, name), None
    src = Source(raw)
    sh = src.sheet(name)
    shared = {
        f.get("si")
        for f in sh.iter(q("f"))
        if f.get("t") == "shared" and signature_formula(f.text)
    }
    kept = {}
    for cell in sh.iter(q("c")):
        f = cell.find(q("f"))
        if f is None:
            continue
        if f.get("t", "normal") not in ("normal", "shared", "array"):
            continue
        if f.get("t") == "shared" and f.get("si") not in shared:
            continue
        if not signature_formula(f.text) and not (
            f.get("t") == "shared" and not f.text
        ):
            continue
        if f.get("ref") and not re.fullmatch(r"[A-Z0-9:$]+", f.get("ref")):
            continue
        kept[cell.get("r")] = f
    return kept, sh


def restore(path, edits, pages):
    book = Source(path.read_bytes())
    updates = {}
    for name, rec in edits.items():
        if rec["keep"]:
            continue
        title = rec["title"]
        keep, original = features(*pages[name])
        for ref in rec["cells"]:
            keep.pop(ref, None)
        sheet = book.sheet(title)
        table = sheet.find(q("sheetData"))
        cells = {c.get("r"): c for c in table.iter(q("c"))}
        rows = {int(r.get("r")): r for r in table.iter(q("row"))}
        for ref, f in keep.items():
            c = cells.get(ref)
            if c is None:
                n, col = coordinate_to_tuple(ref)
                row = rows.get(n)
                if row is None:
                    row = ET.Element(q("row"), r=str(n))
                    table.insert(
                        next(
                            (i for i, o in enumerate(table) if int(o.get("r")) > n),
                            len(table),
                        ),
                        row,
                    )
                    rows[n] = row
                c = ET.Element(q("c"), r=ref)
                row.insert(
                    next(
                        (
                            i
                            for i, o in enumerate(row)
                            if o.tag == q("c")
                            and coordinate_to_tuple(o.get("r"))[1] > col
                        ),
                        len(row),
                    ),
                    c,
                )
            if c.find(q("f")) is not None:
                raise NeedsReview("工作页含未知公式")
            if c.get("t") == "s":
                v = c.find(q("v"))
                v.text = book.strings[int(v.text)]
                c.set("t", "str")
            c.insert(0, deepcopy(f))
        rec["formula_count"] = len(keep)
        if original is not None:
            for tag in ("autoFilter", "sheetViews"):
                source = original.find(q(tag))
                if source is None:
                    continue
                if tag == "sheetViews" and source.find(".//" + q("pane")) is None:
                    continue
                elem = deepcopy(source)
                for view in elem.iter(q("sheetView")):
                    view.set("workbookViewId", "0")
                    view.attrib.pop("tabSelected", None)
                for node in list(elem.iter()):
                    if node.tag == q("extLst"):
                        node.getparent().remove(node)
                prev = sheet.find(q(tag))
                if prev is not None:
                    sheet.replace(prev, elem)
                elif tag == "sheetViews":
                    at = sheet.find(q("dimension"))
                    sheet.insert(
                        sheet.index(at) + 1
                        if at is not None
                        else int(sheet.find(q("sheetPr")) is not None),
                        elem,
                    )
                else:
                    pos = next(
                        (
                            i
                            for i, c in enumerate(sheet)
                            if ET.QName(c).localname
                            in (
                                "mergeCells",
                                "conditionalFormatting",
                                "dataValidations",
                                "pageMargins",
                                "pageSetup",
                                "drawing",
                                "printOptions",
                            )
                        ),
                        len(sheet),
                    )
                    sheet.insert(pos, elem)
        updates[book.tabs[title]] = xml(sheet)
    if updates:
        updated = BytesIO()
        with ZipFile(updated, "w") as dest:
            for info in book.z.infolist():
                dest.writestr(
                    info,
                    updates.get(info.filename)
                    if info.filename in updates
                    else book.z.read(info.filename),
                )
        path.write_bytes(updated.getvalue())
