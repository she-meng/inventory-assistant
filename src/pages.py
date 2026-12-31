"""只提取提交时报告页的数值及版式。Excel 只接触去掉公式、连接和活动内容的单页临时文件。"""

import json
import posixpath
import re
from hashlib import sha256
from io import BytesIO
from pathlib import PurePosixPath
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as ET
from openpyxl.utils import get_column_letter

from inbound import NeedsReview

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
D = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def q(name, ns=S):
    return "{" + ns + "}" + name


def xml(node):
    return ET.tostring(node, encoding="utf-8", xml_declaration=True, standalone=True)


def root(name, ns=S):
    return ET.Element(q(name, ns), nsmap={None: ns, "r": D})


def read(z, path):
    data = z.read(path)
    if b"<!DOCTYPE" in data:
        raise NeedsReview("附件有不支持的 XML 声明")
    return ET.fromstring(
        data, parser=ET.XMLParser(resolve_entities=False, no_network=True)
    )


def links(z, path):
    loc = posixpath.join(
        posixpath.dirname(path), "_rels", posixpath.basename(path) + ".rels"
    )
    if loc not in z.namelist():
        return {}
    return {
        x.get("Id"): posixpath.normpath(
            posixpath.join(posixpath.dirname(path), x.get("Target"))
        ).lstrip("/")
        for x in read(z, loc)
        if x.get("TargetMode", "Internal") == "Internal"
    }


def relation_set(entries):
    tree = root("Relationships", P)
    for i, (kind, target) in enumerate(entries, 1):
        ET.SubElement(
            tree,
            q("Relationship", P),
            Id="rId" + str(i),
            Type=D + "/" + kind,
            Target=target,
        )
    return xml(tree)


def tabname(name):
    short = name.strip()
    if (
        not short
        or len(short) > 31
        or short.casefold() in ("汇总", "history")
        or short.startswith(("'", "="))
        or short.endswith("'")
        or re.search(r"[\[\]:*?/\\]", short)
    ):
        raise NeedsReview("不能作为工作表名称的仓库：" + name)
    return short


def textval(el):
    if el is None:
        return ""
    return "".join(
        t.text or "" for t in el.findall(q("t")) + el.findall(q("r") + "/" + q("t"))
    )


def as_key(value):
    if isinstance(value, (int, float)):
        return ["n", format(float(value), ".13g")]
    return ["s", str(value).replace("\r\n", "\n").replace("\r", "\n")]


def stamp(values):
    if not values:
        raise NeedsReview("盘点报告页没有可读内容")
    return sha256(
        json.dumps(
            sorted(values.items()), ensure_ascii=False, separators=(",", ":")
        ).encode()
    ).hexdigest()


def page_stamp(values, media):
    """比较单元格与页内嵌图，内嵌图的包内文件名在 Excel 保存后常会变化。"""
    codes = sorted(
        sha256(data).hexdigest()
        for path, data in media.items()
        if path.startswith("xl/media/")
    )
    return stamp(values) + (":" + ",".join(codes) if codes else "")


def signature_formula(s):
    if (
        not s
        or len(s) > 8192
        or any(t in s for t in ("!", "[", "]", "|", "\\", ";", "'"))
    ):
        return False
    s = re.sub(r'"(?:[^"]|"")*"', "0", s.upper())
    s = re.sub(
        r"\b(?:SUM|SUMIF|SUMIFS|COUNT|COUNTIF|COUNTIFS|COUNTA|ABS|ROUND|ROUNDUP|ROUNDDOWN|INT|MOD|IF|IFERROR|MAX|MIN|AND|OR|NOT|ISNUMBER|ISBLANK|AVERAGE|SUBTOTAL|PRODUCT|SUMPRODUCT)\s*(?=\()",
        "",
        s,
    )
    s = re.sub(r"(?<![A-Z0-9_])\$?[A-Z]{1,3}\$?[1-9]\d*(?![A-Z0-9_(])", "0", s)
    return bool(re.fullmatch(r"[0-9 ,.()\t\r\n+^*/%<>:=&-]+", s))


class Source:
    def __init__(self, data):
        self.z = ZipFile(BytesIO(data))
        z = self.z
        book = read(z, "xl/workbook.xml")
        rel = links(z, "xl/workbook.xml")
        self.tabs = {
            e.get("name"): rel.get(e.get(q("id", D))) for e in book.find(q("sheets"))
        }
        cfg = book.find(q("workbookPr"))
        self.epoch = cfg is not None and cfg.get("date1904") in ("true", "1")
        self.strings = (
            [textval(e) for e in read(z, "xl/sharedStrings.xml")]
            if "xl/sharedStrings.xml" in z.namelist()
            else []
        )

    def sheet(self, name):
        if name not in self.tabs or not self.tabs[name]:
            raise NeedsReview("找不到原报告页 " + name)
        return read(self.z, self.tabs[name])

    def cells(self, tree):
        out = {}
        for c in tree.iter(q("c")):
            typ = c.get("t", "n")
            v = c.findtext(q("v"))
            if typ == "inlineStr":
                v = textval(c.find(q("is")))
            if v in (None, ""):
                continue
            if typ == "s":
                v = self.strings[int(v)]
            elif typ in ("n", "b"):
                v = float(v)
            if v != "":
                out[c.get("r")] = as_key(v)
        return out

    def signature(self, name):
        sheet = self.sheet(name)
        values = self.cells(sheet)
        if not values:
            return None
        media = {}
        self.pictures(self.tabs[name], sheet, media)
        return page_stamp(values, media)

    def pictures(self, part, tree, out):
        z = self.z
        drawing = tree.find(q("drawing"))
        if drawing is None:
            return 0
        target = links(z, part).get(drawing.get(q("id", D)))
        tree.remove(drawing)
        if not target or target not in z.namelist():
            return 0
        rels = links(z, target)
        pics = root("wsDr", XDR)
        embeds = []
        for anchor in read(z, target):
            picture = anchor.find(q("pic", XDR))
            if picture is None:
                continue
            blip = picture.find(".//" + q("blip", A))
            if blip is None:
                continue
            location = rels.get(blip.get(q("embed", D)), "")
            ext = PurePosixPath(location).suffix.lower().lstrip(".")
            if ext not in ("png", "jpg", "jpeg", "gif") or location not in z.namelist():
                continue
            picname = "media/pic" + str(len(embeds) + 1) + "." + ext
            out["xl/" + picname] = z.read(location)
            embeds.append(("image", "../" + picname))
            for node in list(anchor.iter()):
                if ET.QName(node).localname in ("extLst", "hlinkClick", "hlinkHover"):
                    node.getparent().remove(node)
                    continue
                for k in list(node.attrib):
                    if k.startswith("{" + D + "}") or k.lower() == "macro":
                        del node.attrib[k]
            blip.set(q("embed", D), "rId" + str(len(embeds)))
            pics.append(anchor)
        if not embeds:
            return 0
        ET.SubElement(tree, q("drawing"), {q("id", D): "rId1"})
        out["xl/drawings/drawing1.xml"] = xml(pics)
        out["xl/drawings/_rels/drawing1.xml.rels"] = relation_set(embeds)
        out["xl/worksheets/_rels/sheet1.xml.rels"] = relation_set(
            [("drawing", "../drawings/drawing1.xml")]
        )
        return len(embeds)

    def project(self, name, dest, updates=None):
        z = self.z
        tree = self.sheet(name)
        values = self.cells(tree)
        keep = set(
            "sheetPr dimension sheetViews sheetFormatPr cols sheetData autoFilter mergeCells conditionalFormatting printOptions pageMargins pageSetup rowBreaks colBreaks drawing".split()
        )
        for child in list(tree):
            if child.tag not in {q(k) for k in keep}:
                tree.remove(child)
        for view in tree.iter(q("sheetView")):
            view.set("workbookViewId", "0")
            view.attrib.pop("tabSelected", None)
        for cf in list(tree.iter(q("conditionalFormatting"))):
            for rule in list(cf):
                if any(
                    not signature_formula(f.text) for f in rule.iter(q("formula"))
                ) or any(
                    c.get("type") == "formula" and not signature_formula(c.get("val"))
                    for c in rule.iter(q("cfvo"))
                ):
                    cf.remove(rule)
            if not len(cf):
                tree.remove(cf)
        for el in list(tree.iter()):
            if isinstance(el.tag, str) and ET.QName(el).localname in (
                "extLst",
                "f",
                "formula1",
                "formula2",
            ):
                el.getparent().remove(el)
            elif el.tag != q("drawing"):
                for attr in list(el.attrib):
                    if attr.startswith("{" + D + "}"):
                        del el.attrib[attr]
        for c in tree.iter(q("c")):
            for a in ("cm", "vm", "ph"):
                c.attrib.pop(a, None)
            if c.get("t") == "str":
                v = c.find(q("v"))
                val = "" if v is None else (v.text or "")
                if v is not None:
                    c.remove(v)
                c.set("t", "inlineStr")
                t = ET.SubElement(ET.SubElement(c, q("is")), q("t"))
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                t.text = val
            elif c.get("t") in ("e", "b", "n") and not c.findtext(q("v")):
                c.attrib.pop("t", None)
        out = {}
        count = self.pictures(self.tabs[name], tree, out)
        types = root("Types", CT)
        for ext, typ in (
            ("rels", "application/vnd.openxmlformats-package.relationships+xml"),
            ("xml", "application/xml"),
            ("jpg", "image/jpeg"),
            ("jpeg", "image/jpeg"),
            ("png", "image/png"),
            ("gif", "image/gif"),
        ):
            ET.SubElement(types, q("Default", CT), Extension=ext, ContentType=typ)

        def declare(path, kind):
            ET.SubElement(
                types,
                q("Override", CT),
                PartName="/xl/" + path,
                ContentType="application/vnd.openxmlformats-officedocument."
                + kind
                + "+xml",
            )

        wb = root("workbook")
        if self.epoch:
            ET.SubElement(wb, q("workbookPr"), date1904="1")
        ET.SubElement(
            ET.SubElement(wb, q("sheets")),
            q("sheet"),
            {q("id", D): "rId1", "name": "ReportInput", "sheetId": "1"},
        )
        af = tree.find(q("autoFilter"))
        if af is not None and re.fullmatch(
            r"[A-Z]+[0-9]+:[A-Z]+[0-9]+", af.get("ref", "")
        ):
            nm = ET.SubElement(
                ET.SubElement(wb, q("definedNames")),
                q("definedName"),
                name="_xlnm._FilterDatabase",
                localSheetId="0",
                hidden="1",
            )
            nm.text = "ReportInput!" + re.sub(
                r"([A-Z]+)([0-9]+)", r"$\1$\2", af.get("ref")
            )
        out["xl/workbook.xml"] = xml(wb)
        out["xl/worksheets/sheet1.xml"] = xml(tree)
        declare("workbook.xml", "spreadsheetml.sheet.main")
        declare("worksheets/sheet1.xml", "spreadsheetml.worksheet")
        if count:
            declare("drawings/drawing1.xml", "drawing")
        sheetrels = [("worksheet", "worksheets/sheet1.xml")]
        for target, kind in [
            ("styles.xml", "styles"),
            ("sharedStrings.xml", "sharedStrings"),
            ("theme/theme1.xml", "theme"),
        ]:
            if "xl/" + target in z.namelist():
                out["xl/" + target] = z.read("xl/" + target)
                declare(target, kind if kind == "theme" else "spreadsheetml." + kind)
                sheetrels.append((kind, target))
        out["_rels/.rels"] = relation_set([("officeDocument", "xl/workbook.xml")])
        out["xl/_rels/workbook.xml.rels"] = relation_set(sheetrels)
        out["[Content_Types].xml"] = xml(types)
        if dest:
            with ZipFile(dest, "w", ZIP_DEFLATED) as dst:
                for key, b in out.items():
                    dst.writestr(key, b)
        values.update({k: as_key(v) for k, v in (updates or {}).items()})
        return page_stamp(values, out), count


def source_titles(data):
    if data[:4] == b"\xd0\xcf\x11\xe0":
        import xlrd

        w = xlrd.open_workbook(file_contents=data, on_demand=True)
        try:
            return w.sheet_names()
        finally:
            w.release_resources()
    return list(Source(data).tabs)


def export_page(data, title, stem=None, *, updates=None):
    if data[:4] == b"\xd0\xcf\x11\xe0":
        file = stem.with_suffix(".xml") if stem else None
        key = legacy(data, title, file, updates)
        return file, key, 0
    src = Source(data)
    file = stem.with_suffix(".xlsx") if stem else None
    key, images = src.project(title, file, updates)
    return file, key, images


def legacy(data, title, dest, updates=None):
    """旧版 .xls 只读解码为 Excel XML 数据页，绝不将原件交给 Excel 打开。"""
    import xlrd

    book = xlrd.open_workbook(file_contents=data, formatting_info=True)
    sh = book.sheet_by_name(title)
    ss = "urn:schemas-microsoft-com:office:spreadsheet"
    doc = ET.Element(q("Workbook", ss), nsmap={None: ss, "ss": ss})

    def add(node, tag, **attrs):
        return ET.SubElement(
            node, q(tag, ss), {q(k, ss): str(v) for k, v in attrs.items()}
        )

    styles = add(doc, "Styles")

    def color(index, default):
        rgb = book.colour_map.get(index)
        return "#%02X%02X%02X" % rgb if rgb else default

    used = set()

    def style(idx):
        sid = "s" + str(idx)
        if idx in used:
            return sid
        used.add(idx)
        xf = book.xf_list[idx]
        a, b, f, bg = (
            xf.alignment,
            xf.border,
            book.font_list[xf.font_index],
            xf.background,
        )
        st = add(styles, "Style", ID=sid)
        add(
            st,
            "Alignment",
            Horizontal={
                1: "Left",
                2: "Center",
                3: "Right",
                5: "Justify",
                6: "CenterAcrossSelection",
            }.get(a.hor_align, "Automatic"),
            Vertical={0: "Top", 1: "Center"}.get(a.vert_align, "Bottom"),
            WrapText=int(a.text_wrapped),
        )
        edges = add(st, "Borders")
        for side in ("top", "left", "bottom", "right"):
            line = getattr(b, side + "_line_style")
            if line:
                add(
                    edges,
                    "Border",
                    Position=side.title(),
                    LineStyle="Continuous",
                    Weight=2 if line in (2, 5) else 1,
                    Color=color(getattr(b, side + "_colour_index"), "#000000"),
                )
        add(
            st,
            "Font",
            FontName=f.name,
            Size=max(1, f.height / 20),
            Bold=int(f.bold),
            Italic=int(f.italic),
            Color=color(f.colour_index, "#000000"),
        )
        if bg.fill_pattern:
            add(
                st,
                "Interior",
                Pattern="Solid",
                Color=color(bg.pattern_colour_index, "#FFFFFF"),
            )
        fmt = book.format_map.get(xf.format_key)
        if fmt and fmt.format_str != "General":
            add(st, "NumberFormat", Format=fmt.format_str)
        return sid

    table = add(add(doc, "Worksheet", Name="ReportInput"), "Table")
    for i, ci in sorted(sh.colinfo_map.items()):
        if i < sh.ncols:
            add(
                table,
                "Column",
                Index=i + 1,
                Width=max(1, ci.width / 256 * 5.5),
                Hidden=int(ci.hidden),
            )
    dims = {}
    skip = set()
    for r, end, c, right in sh.merged_cells:
        dims[r, c] = {"MergeAcross": right - c - 1, "MergeDown": end - r - 1}
        skip.update(
            (j, k) for j in range(r, end) for k in range(c, right) if (j, k) != (r, c)
        )
    values = {}
    for r in range(sh.nrows):
        ri = sh.rowinfo_map.get(r)
        row = add(
            table,
            "Row",
            Index=r + 1,
            **(
                {"Height": ri.height / 20, "Hidden": int(ri.hidden)}
                if ri and ri.height
                else {}
            ),
        )
        for c in range(sh.ncols):
            cell = sh.cell(r, c)
            if (r, c) in skip:
                continue
            node = add(
                row,
                "Cell",
                Index=c + 1,
                StyleID=style(cell.xf_index or 0),
                **dims.get((r, c), {}),
            )
            if cell.ctype in (0, 6) or cell.value == "":
                continue
            val = cell.value
            if cell.ctype == 3 and book.datemode:
                val += 1462
            if cell.ctype == 5:
                val = xlrd.error_text_from_code.get(val, "#N/A")
            typ = {1: "String", 4: "Boolean", 5: "Error"}.get(cell.ctype, "Number")
            value = add(node, "Data", Type=typ)
            if typ == "String":
                value.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            value.text = str(val)
            values[get_column_letter(c + 1) + str(r + 1)] = as_key(val)
    if dest:
        dest.write_bytes(
            xml(doc).replace(b"\n", b"&#10;").replace(b"?>&#10;", b"?>\n", 1)
        )
    values.update({k: as_key(v) for k, v in (updates or {}).items()})
    return stamp(values)


def format_key(raw, name):
    """Comparison between submissions, independent of Excel's style remapping on paste."""
    if raw[:4] == b"\xd0\xcf\x11\xe0":
        return sha256(raw).hexdigest()
    src = Source(raw)
    sheet = src.sheet(name)
    pieces = []
    for kind in ("pane", "cols", "mergeCells", "autoFilter", "conditionalFormatting"):
        pieces.extend(xml(e) for e in sheet.iter(q(kind)))
    for cell in sheet.iter(q("c")):
        f = cell.find(q("f"))
        if f is not None:
            pieces.append(cell.get("r", "").encode() + xml(f))
        if cell.get("s"):
            pieces.append((cell.get("r", "") + "#" + cell.get("s")).encode())
    if "xl/styles.xml" in src.z.namelist():
        pieces.append(src.z.read("xl/styles.xml"))
    return sha256(b"\n".join(pieces)).hexdigest()
