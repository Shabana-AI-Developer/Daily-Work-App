"""Writes the Excel files by filling copies of the templates. Standard library only."""
import datetime, math, os, re, zipfile
from xml.sax.saxutils import escape

HERE = os.path.dirname(os.path.abspath(__file__))
SCHEDULE = os.path.join(HERE, "templates", "schedule.xlsx")
PROJECT = os.path.join(HERE, "templates", "project.xlsx")
ROW = r'<row r="%d"(?: [^>]*?)?(?:/>|>.*?</row>)'


def serial(iso):
    return (datetime.date.fromisoformat(iso) - datetime.date(1899, 12, 30)).days


def clean(text):
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(text))


def cell(ref, value, style):
    s = f' s="{style}"' if style is not None else ""
    if value is None or value == "":
        return f'<c r="{ref}"{s}/>'
    if isinstance(value, (int, float)):
        return f'<c r="{ref}"{s}><v>{value}</v></c>'
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(clean(value))}</t></is></c>'


def set_cell(xml, ref, value):
    pattern = rf'<c r="{ref}"(?: [^>]*?)?(?:/>|>.*?</c>)'
    found = re.search(pattern, xml, re.S)
    style = re.search(r' s="(\d+)"', found.group(0).split(">")[0])
    return xml[:found.start()] + cell(ref, value, style and style.group(1)) + xml[found.end():]


class Template:
    """A row of the template, reused for its cell styles and height."""

    def __init__(self, xml, number):
        row = re.search(ROW % number, xml, re.S).group(0)
        self.attrs = re.sub(r' (r|spans|hidden)="[^"]*"', "", row[4:row.index(">")].rstrip("/"))
        self.styles = dict((m.group(1), m.group(2)) for m in re.finditer(r'<c r="([A-Z]+)\d+"[^>]*? s="(\d+)"', row))

    def row(self, number, values, height=None):
        attrs = self.attrs
        if height:
            attrs = re.sub(r' (ht|customHeight)="[^"]*"', "", attrs) + f' ht="{height}" customHeight="1"'
        cols = sorted(set(self.styles) | set(values))
        cells = "".join(cell(f"{c}{number}", values.get(c), self.styles.get(c)) for c in cols)
        return f'<row r="{number}"{attrs}>{cells}</row>'


def red_lunch(parts, rows, columns):
    """Adds a red copy of each cell style used by the lunch cells in these rows."""
    styles = parts["xl/styles.xml"].decode()
    fills = int(re.search(r'<fills count="(\d+)"', styles).group(1))
    fill = '<fill><patternFill patternType="solid"><fgColor rgb="FFF4A6A6"/><bgColor indexed="64"/></patternFill></fill>'
    styles = styles.replace(f'<fills count="{fills}"', f'<fills count="{fills + 1}"').replace("</fills>", fill + "</fills>")
    block = re.search(r'<cellXfs count="\d+">(.*?)</cellXfs>', styles, re.S)
    xfs = re.findall(r"<xf [^>]*?/>|<xf [^>]*?>.*?</xf>", block.group(1), re.S)
    added = []

    def recolour(m):
        xf = re.sub(r' (fillId|applyFill)="\d+"', "", xfs[int(m.group(2))])
        added.append(xf.replace("<xf ", f'<xf fillId="{fills}" applyFill="1" ', 1))
        return f'{m.group(1)}{len(xfs) + len(added) - 1}"'

    rows = [re.sub(rf'(<c r="[{columns}]\d+" s=")(\d+)"', recolour, row) for row in rows]
    new = f'<cellXfs count="{len(xfs) + len(added)}">' + "".join(xfs + added) + "</cellXfs>"
    parts["xl/styles.xml"] = (styles[:styles.index("<cellXfs ")] + new + styles[styles.index("</cellXfs>") + 10:]).encode()
    return rows


def replace_rows(xml, start, rows):
    """Keeps the rows above `start` and replaces everything from there down."""
    begin = re.search(rf'<row r="{start}"[ />]', xml).start()
    return xml[:begin] + "".join(rows) + xml[xml.index("</sheetData>"):]


def height_for(texts_and_widths, line=14.4):
    lines = 1
    for text, width in texts_and_widths:
        lines = max(lines, sum(max(1, math.ceil(len(part) / max(width * 1.05, 1))) for part in str(text).split("\n")))
    return round(lines * line, 1) if lines > 1 else None


def save_zip(path, parts):
    temp = path + ".tmp"
    with zipfile.ZipFile(temp, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    try:
        os.replace(temp, path)
    except PermissionError:
        os.remove(temp)
        raise


def load(template):
    with zipfile.ZipFile(template) as z:
        return {n: z.read(n) for n in z.namelist()}


def drop_calc_chain(parts):
    # Formulas are replaced by values, so Excel's calculation list must go; it recalculates on open.
    parts.pop("xl/calcChain.xml", None)
    for name, pattern in (("[Content_Types].xml", r'<Override PartName="/xl/calcChain.xml"[^>]*/>'),
                          ("xl/_rels/workbook.xml.rels", r'<Relationship [^>]*Target="calcChain.xml"/>')):
        parts[name] = re.sub(pattern, "", parts[name].decode()).encode()
    book = parts["xl/workbook.xml"].decode()
    parts["xl/workbook.xml"] = re.sub(r"<calcPr ", '<calcPr fullCalcOnLoad="1" ', book).encode()


def add_pictures(parts, pictures):
    """A PICTURES page at the end of the workbook: each pasted picture under its label."""
    if not pictures:
        return
    ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    rows, anchors, links, row = [], [], [], 1
    for n, p in enumerate(pictures, 1):
        ext = p["name"].rsplit(".", 1)[1]
        scale = min(1, 700 / p["w"])
        width, height = round(p["w"] * scale), round(p["h"] * scale)
        rows.append(f'<row r="{row}">{cell(f"A{row}", p["label"], None)}</row>')
        anchors.append(
            f'<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
            f'<xdr:ext cx="{width * 9525}" cy="{height * 9525}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{n + 1}" name="Picture {n}"/><xdr:cNvPicPr/></xdr:nvPicPr>'
            f'<xdr:blipFill><a:blip r:embed="rId{n}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
            f'<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>')
        links.append(f'<Relationship Id="rId{n}" Type="{rel}/image" Target="../media/pasted{n}.{ext}"/>')
        parts[f"xl/media/pasted{n}.{ext}"] = p["data"]
        row += math.ceil(height / 20) + 3
    wrap = lambda body: f'{head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{body}</Relationships>'.encode()
    parts["xl/worksheets/sheet9.xml"] = (f'{head}<worksheet {ns} xmlns:r="{rel}"><cols><col min="1" max="1" width="100" customWidth="1"/></cols>'
                                         f'<sheetData>{"".join(rows)}</sheetData><drawing r:id="rId1"/></worksheet>').encode()
    parts["xl/worksheets/_rels/sheet9.xml.rels"] = wrap(f'<Relationship Id="rId1" Type="{rel}/drawing" Target="../drawings/drawing9.xml"/>')
    parts["xl/drawings/drawing9.xml"] = (f'{head}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
                                         f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{rel}">{"".join(anchors)}</xdr:wsDr>').encode()
    parts["xl/drawings/_rels/drawing9.xml.rels"] = wrap("".join(links))
    types = parts["[Content_Types].xml"].decode()
    for ext, kind in (("png", "image/png"), ("jpg", "image/jpeg")):
        if f'Extension="{ext}"' not in types:
            types = types.replace("</Types>", f'<Default Extension="{ext}" ContentType="{kind}"/></Types>')
    office = "application/vnd.openxmlformats-officedocument"
    types = types.replace("</Types>", f'<Override PartName="/xl/worksheets/sheet9.xml" ContentType="{office}.spreadsheetml.worksheet+xml"/>'
                                      f'<Override PartName="/xl/drawings/drawing9.xml" ContentType="{office}.drawing+xml"/></Types>')
    parts["[Content_Types].xml"] = types.encode()
    for name, end, new in (
            ("xl/workbook.xml", "</sheets>", f'<sheet name="PICTURES" sheetId="30" xmlns:r="{rel}" r:id="rId98"/>'),
            ("xl/_rels/workbook.xml.rels", "</Relationships>", f'<Relationship Id="rId98" Type="{rel}/worksheet" Target="worksheets/sheet9.xml"/>')):
        parts[name] = parts[name].decode().replace(end, new + end).encode()


def keep_sheets(parts, keep):
    """Removes every sheet of the template except these numbers, with whatever only they use."""
    text = lambda n: parts[n].decode()
    book, rels, types = text("xl/workbook.xml"), text("xl/_rels/workbook.xml.rels"), text("[Content_Types].xml")

    def drop(name):
        nonlocal types
        folder_, file = name.rsplit("/", 1)
        own = parts.pop(f"{folder_}/_rels/{file}.rels", None)
        for target in re.findall(r'Target="\.\./([^"]+)"', own.decode() if own else ""):
            drop("xl/" + target)
        parts.pop(name, None)
        types = re.sub(rf'<Override PartName="/{re.escape(name)}"[^>]*/>', "", types)

    def unlink(rid):
        nonlocal rels
        entry = re.search(rf'<Relationship Id="{rid}" [^>]*/>', rels).group(0)
        rels = rels.replace(entry, "")
        drop("xl/" + re.search(r'Target="([^"]+)"', entry).group(1))

    for entry, rid in re.findall(r'(<sheet [^>]*r:id="(rId\d+)"/>)', book):
        target = re.search(rf'<Relationship Id="{rid}" [^>]*Target="worksheets/sheet(\d+)\.xml"', rels)
        if int(target.group(1)) not in keep:
            book = book.replace(entry, "")
            unlink(rid)
    if 1 not in keep:  # the work log sheet owns the filter buttons
        for rid in re.findall(r'<x14:slicerCache r:id="(rId\d+)"/>', book):
            unlink(rid)
        book = re.sub(r'<ext [^>]*>(?:(?!</ext>).)*?slicerCaches(?:(?!</ext>).)*?</ext>', "", book, flags=re.S)
        book = re.sub(r"<definedNames>.*?</definedNames>", "", book, flags=re.S)
    book = re.sub(r' (activeTab|firstSheet)="\d+"', "", book)
    for name in [n for n in parts if n.startswith("xl/worksheets/sheet")]:
        parts[name] = text(name).replace(' tabSelected="1"', "").encode()
    parts.pop("docProps/app.xml", None)  # it lists the sheet names
    types = re.sub(r'<Override PartName="/docProps/app.xml"[^>]*/>', "", types)
    parts["_rels/.rels"] = re.sub(r'<Relationship [^>]*Target="docProps/app.xml"/>', "", text("_rels/.rels")).encode()
    parts["xl/workbook.xml"], parts["xl/_rels/workbook.xml.rels"] = book.encode(), rels.encode()
    parts["[Content_Types].xml"] = types.encode()


def add_week(parts, week, head, body):
    """A second sheet in the work log file: this week and next week, Monday to Friday."""
    rows = [f'<row r="1">{cell("A1", "Day", head)}{cell("B1", "Date", head)}{cell("C1", "Work log points", head)}</row>']
    for n, d in enumerate(week, 2):
        height = height_for([("\n".join(d["work"]), 80)]) or 18
        rows.append(f'<row r="{n}" ht="{height}" customHeight="1">{cell(f"A{n}", d["name"], body)}'
                    f'{cell(f"B{n}", d["date"], body)}{cell(f"C{n}", chr(10).join(d["work"]), body)}</row>')
    parts["xl/worksheets/sheet7.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<cols><col min="1" max="1" width="16" customWidth="1"/><col min="2" max="2" width="16" customWidth="1"/>'
        f'<col min="3" max="3" width="90" customWidth="1"/></cols><sheetData>{"".join(rows)}</sheetData></worksheet>').encode()
    kind = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
    for name, end, new in (
            ("xl/workbook.xml", "</sheets>", '<sheet name="WEEK PLAN" sheetId="20" r:id="rId99"/>'),
            ("xl/_rels/workbook.xml.rels", "</Relationships>", '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet7.xml"/>'),
            ("[Content_Types].xml", "</Types>", f'<Override PartName="/xl/worksheets/sheet7.xml" ContentType="{kind}"/>')):
        parts[name] = parts[name].decode().replace(end, new + end).encode()


def eod_styles(parts):
    """Boxed Bookman styles for the day end report. Returns the number of each."""
    styles = parts["xl/styles.xml"].decode()

    def add(tag, items):
        nonlocal styles
        count = int(re.search(rf'<{tag} count="(\d+)"', styles).group(1))
        styles = re.sub(rf'<{tag} count="\d+"', f'<{tag} count="{count + len(items)}"', styles, count=1)
        styles = styles.replace(f"</{tag}>", "".join(items) + f"</{tag}>", 1)
        return count

    font = lambda bold, size: f'<font>{"<b/>" if bold else ""}<sz val="{size}"/><name val="Bookman Old Style"/><family val="1"/></font>'
    plain = add("fonts", [font(False, 11), font(True, 11), font(True, 16)])
    bold, title = plain + 1, plain + 2
    box = add("borders", ['<border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/><diagonal/></border>'])
    looks = {"title": (title, "center"), "head": (bold, "center"), "mid": (plain, "center"), "text": (plain, "left"), "bold": (bold, "center")}
    first = add("cellXfs", [f'<xf numFmtId="0" fontId="{f}" fillId="0" borderId="{box}" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">'
                            f'<alignment horizontal="{h}" vertical="center" wrapText="1"/></xf>' for f, h in looks.values()])
    parts["xl/styles.xml"] = styles.encode()
    return {name: first + n for n, name in enumerate(looks)}


def day_end_sheet(parts, r):
    s = eod_styles(parts)
    rows = []

    def add(values, looks, height=None):
        n = len(rows) + 1
        ht = f' ht="{height}" customHeight="1"' if height else ""
        rows.append(f'<row r="{n}"{ht}>' + "".join(cell(f"{c}{n}", values.get(c), s[look]) for c, look in zip("ABCD", looks)) + "</row>")

    date = datetime.date.fromisoformat(r["date"]).strftime("%d/%m/%Y")
    add({"A": f"DAILY UPDATE {date}"}, ["title"] * 4, 27)
    add({"A": "SL.NO", "B": "Time", "C": "PARTICULARS", "D": "TIME TAKEN"}, ["head"] * 4, 20)
    for i, t in enumerate(r["eod"]):
        add({"A": i + 1, "B": t["time"], "C": t["work"], "D": t["taken"]}, ["mid", "mid", "text", "bold"],
            height_for([(t["work"], 62)], 16) or 19)
    if r["pending"]:
        rows.append(f'<row r="{len(rows) + 1}"/>')
        rows.append(f'<row r="{len(rows) + 1}">{cell(f"A{len(rows) + 1}", "Pending Works :-", None)}</row>')
        for i, work in enumerate(r["pending"]):
            add({"A": i + 1, "C": work}, ["mid", "mid", "text"], height_for([(work, 62)], 16) or 19)
    widths = "".join(f'<col min="{n}" max="{n}" width="{w}" customWidth="1"/>' for n, w in enumerate((9, 17, 66, 17), 1))
    xml = parts["xl/worksheets/sheet5.xml"].decode()
    xml = re.sub(r"<cols>.*?</cols>", f"<cols>{widths}</cols>", xml, flags=re.S)
    xml = re.sub(r"<mergeCells.*?</mergeCells>|<dimension [^>]*/>", "", xml, flags=re.S)
    xml = re.sub(r"<sheetData>.*?</sheetData>", lambda m: f'<sheetData>{"".join(rows)}</sheetData><mergeCells count="1"><mergeCell ref="A1:D1"/></mergeCells>', xml, flags=re.S)
    parts["xl/worksheets/sheet5.xml"] = xml.replace('orientation="portrait"', 'orientation="landscape"').encode()


def write_schedule(path, r):
    """One file for the day with three pages: daily schedule, updates and day end report."""
    parts = load(SCHEDULE)
    day = serial(r["date"])
    sheet = lambda n: parts[f"xl/worksheets/sheet{n}.xml"].decode()
    put = lambda n, xml: parts.__setitem__(f"xl/worksheets/sheet{n}.xml", xml.encode())
    slots = r["slots"]

    # Daily schedule
    x = set_cell(sheet(3), "B1", day)
    first, middle, last = Template(x, 6), Template(x, 7), Template(x, 15)
    rows = []
    for i, s in enumerate(slots):
        t = first if i == 0 else last if i == len(slots) - 1 else middle
        row = t.row(6 + i, {"A": i + 1, "B": s["time"], "C": s["work"], "D": s["remarks"]},
                    height_for([(s["work"], 55), (s["remarks"], 33)]))
        rows.append(red_lunch(parts, [row], "BC")[0] if s.get("lunch") else row)
    put(3, replace_rows(x, 6, rows))

    # Updates
    x = set_cell(sheet(4), "B1", day)
    first, middle, lunch, last = (Template(x, n) for n in (6, 7, 10, 15))
    rows = []
    for i, s in enumerate(slots):
        t = first if i == 0 else last if i == len(slots) - 1 else lunch if s.get("lunch") else middle
        off = s.get("lunch")
        row = t.row(6 + i, {"A": i + 1, "B": s["time"], "C": s["text"], "D": "" if off else s["st"],
                            "E": "" if off else s["pct"], "F": "" if off else s["reason"], "G": "" if off else s["lost"]},
                    height_for([(s["text"], 45), (s["reason"], 33)]))
        rows.append(red_lunch(parts, [row], "BC")[0] if off else row)
    put(4, replace_rows(x, 6, rows))

    day_end_sheet(parts, r)

    keep_sheets(parts, {3, 4, 5})
    add_pictures(parts, r.get("pics"))
    drop_calc_chain(parts)
    save_zip(path, parts)


def write_worklog(path, r):
    """The weekly work log in its own file, with the week's dates on a second page."""
    parts = load(SCHEDULE)
    day = serial(r["date"])
    sheet = lambda n: parts[f"xl/worksheets/sheet{n}.xml"].decode()
    put = lambda n, xml: parts.__setitem__(f"xl/worksheets/sheet{n}.xml", xml.encode())
    x = set_cell(sheet(1), "H1", day)
    data, blank, last = Template(x, 3), Template(x, 4), Template(x, 100)
    end = max(100, 2 + len(r["log"]))
    rows = []
    for n in range(3, end + 1):
        i = n - 3
        if i < len(r["log"]):
            w = r["log"][i]
            num = str(w.get("num") or i + 1)
            left = str(w.get("days", ""))
            values = {"A": int(num) if num.isdigit() else "   " + num, "B": "      \u21b3 " + w["p"] if "." in num else w["p"], "C": w["a"], "D": w["role"], "F": w["pri"],
                      "G": w["st"], "H": serial(w["due"]) if w["due"] else "TBD",
                      "I": int(left) if left.isdigit() else left, "J": w["rem"]}
            rows.append(data.row(n, values, height_for([(w["p"], 42), (w["a"], 34), (w["rem"], 28)])))
        else:
            rows.append((last if n == end else blank).row(n, {}))
    x = replace_rows(x, 3, rows).replace('sqref="I3:I22"', f'sqref="I3:I{end}"')
    # Status colours for sub-topics only (their Sl. No has a dot), with "Started" added
    styles = parts["xl/styles.xml"].decode()
    count = int(re.search(r'<dxfs count="(\d+)"', styles).group(1))
    blue = ('<dxf><fill><gradientFill degree="270"><stop position="0"><color theme="0"/></stop>'
            '<stop position="1"><color rgb="FF9DC3E6"/></stop></gradientFill></fill></dxf>')
    styles = styles.replace(f'<dxfs count="{count}"', f'<dxfs count="{count + 1}"').replace("</dxfs>", blue + "</dxfs>")
    parts["xl/styles.xml"] = styles.encode()
    rules = "".join(
        f'<cfRule type="expression" dxfId="{dxf}" priority="{n}"><formula>AND($G3="{st}",ISNUMBER(SEARCH(".",$A3)))</formula></cfRule>'
        for n, (st, dxf) in enumerate((("Completed", 2), ("Pending", 1), ("Started", count)), 1))
    x = re.sub(r'<conditionalFormatting sqref="B3:B100">.*?</conditionalFormatting>',
               lambda m: f'<conditionalFormatting sqref="B3:B{end}">{rules}</conditionalFormatting>', x, flags=re.S)
    x = x.replace('<formula>AND($G3="PENDING", $I3&lt;0)</formula>',
                  '<formula>AND($G3&lt;&gt;"Completed",ISNUMBER($H3),$H3&lt;$H$1)</formula>')
    x = x.replace('"Pending,Completed"', '"Pending,Started,Completed"')
    put(1, x)
    table = parts["xl/tables/table1.xml"].decode()
    table = re.sub(r"<filterColumn .*?</filterColumn>", "", table, flags=re.S)
    parts["xl/tables/table1.xml"] = table.replace('ref="A2:J100"', f'ref="A2:J{end}"').encode()

    # A DATE column after the template's own columns
    head, body = Template(x, 2).styles["A"], Template(x, 3).styles["B"]
    dated = Template(x, 3).styles["H"]
    x = re.sub(r'(<row r="2"[^>]*>.*?)</row>', lambda m: m.group(1) + cell("K2", "DATE", head) + "</row>", x, count=1, flags=re.S)
    x = x.replace('<col min="11" max="16384"', '<col min="11" max="11" width="16" customWidth="1"/><col min="12" max="16384"')
    for n, w in enumerate(r["log"], 3):
        if w.get("day"):
            x = x.replace(f'<c r="K{n}"/>', "")
            x = re.sub(rf'(<row r="{n}"[^>]*>.*?)</row>', lambda m: m.group(1) + cell(f"K{n}", serial(w["day"]), dated) + "</row>", x, count=1, flags=re.S)
    # Current Status is not used: hide that column of the template
    x = x.replace('<col min="5" max="5" ', '<col min="5" max="5" hidden="1" ')
    put(1, x)
    keep_sheets(parts, {1})
    add_week(parts, r["week"], head, body)
    add_pictures(parts, r.get("pics"))
    drop_calc_chain(parts)
    save_zip(path, parts)


def write_project(path, r):
    parts = load(PROJECT)
    # Progress is written as the app calculated it, so "Started counts as" no longer applies
    x = set_cell(set_cell(parts["xl/worksheets/sheet1.xml"].decode(), "H3", ""), "G3", "")
    template = Template(x, 7)
    projects = r["projects"]
    end = max(25, 5 + len(projects))
    rows = []
    for n in range(6, end + 1):
        p = projects[n - 6] if n - 6 < len(projects) else None
        values, height = {}, 18
        if p:
            values = {"B": p["n"], "C": p["name"], "D": p["desc"], "E": p["obj"],
                      "F": serial(p["date"]) if p["date"] else "", "G": p["status"]}
            height = height_for([(p["name"], 30), (p["desc"], 48), (p["obj"], 52)]) or 18
        row = template.row(n, values, height)
        result = f'<v>{p["pct"]}</v>' if p and p["pct"] != "" else ""
        row = re.sub(rf'<c r="H{n}"( s="\d+")?/>', lambda m: f'<c r="H{n}"{m.group(1) or ""}>{result}</c>', row)
        rows.append(row)
    x = replace_rows(x, 6, rows)
    for old in ("B6:F25 H6:H25", "G6:G25", "B6 B8:B25"):
        x = x.replace(f'sqref="{old}"', f'sqref="{old.replace("25", str(end))}"')
    x = x.replace("$B$25", f"$B${end}")
    parts["xl/worksheets/sheet1.xml"] = x.encode()
    table = parts["xl/tables/table1.xml"].decode()
    parts["xl/tables/table1.xml"] = table.replace('ref="B5:H25"', f'ref="B5:H{end}"').encode()
    add_pictures(parts, r.get("pics"))
    drop_calc_chain(parts)
    save_zip(path, parts)
