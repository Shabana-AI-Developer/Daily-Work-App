"""Writes the daily files by filling copies of the Excel templates. Standard library only."""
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


def write_schedule(path, r):
    """The four pages: daily schedule, updates, day end report and weekly work log."""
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

    # Day end report
    x = set_cell(sheet(5), "C1", day)
    first, middle, last = Template(x, 3), Template(x, 4), Template(x, 19)
    heading, item = Template(x, 21), Template(x, 22)
    end = max(19, 2 + len(r["tasks"]))
    rows = []
    for n in range(3, end + 1):
        t = first if n == 3 else last if n == end else middle
        i = n - 3
        values = {"A": i + 1, "B": r["tasks"][i]["work"], "C": r["tasks"][i]["taken"]} if i < len(r["tasks"]) else {}
        rows.append(t.row(n, values, height_for([(values.get("B", ""), 62)])))
    rows.append(heading.row(end + 2, {"A": "Pending Works :- "}))
    for i, work in enumerate(r["pending"]):
        rows.append(item.row(end + 3 + i, {"A": i + 1, "B": work}))
    put(5, replace_rows(x, 3, rows))

    # Weekly work log
    x = set_cell(sheet(1), "H1", day)
    data, blank, last = Template(x, 3), Template(x, 4), Template(x, 100)
    end = max(100, 2 + len(r["log"]))
    rows = []
    for n in range(3, end + 1):
        i = n - 3
        if i < len(r["log"]):
            w = r["log"][i]
            num = str(w.get("num") or i + 1)
            values = {"A": int(num) if num.isdigit() else "   " + num, "B": "      \u21b3 " + w["p"] if "." in num else w["p"], "C": w["a"], "D": w["role"], "E": w["cur"], "F": w["pri"],
                      "G": w["st"], "H": serial(w["due"]) if w["due"] else "TBD",
                      "I": serial(w["due"]) - day if w["due"] else w.get("days", ""), "J": w["rem"]}
            rows.append(data.row(n, values, height_for([(w["p"], 42), (w["a"], 34), (w["cur"], 34), (w["rem"], 28)])))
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
                  '<formula>AND($G3&lt;&gt;"Completed",ISNUMBER($I3),$I3&lt;0)</formula>')
    x = x.replace('"Pending,Completed"', '"Pending,Started,Completed"')
    put(1, x)
    table = parts["xl/tables/table1.xml"].decode()
    table = re.sub(r"<filterColumn .*?</filterColumn>", "", table, flags=re.S)
    parts["xl/tables/table1.xml"] = table.replace('ref="A2:J100"', f'ref="A2:J{end}"').encode()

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
    drop_calc_chain(parts)
    save_zip(path, parts)


def write_mom(path, r):
    """A new workbook laid out like the MOM picture."""
    widths = {"A": 9, "B": 28, "C": 62, "D": 18, "E": 18}
    rows, merges = [], []

    def add(values, styles, height=None):
        n = len(rows) + 1
        ht = f' ht="{height}" customHeight="1"' if height else ""
        rows.append(f'<row r="{n}"{ht}>' + "".join(cell(f"{c}{n}", values.get(c), styles.get(c, 3)) for c in widths) + "</row>")
        return n

    add({"A": r["title"]}, {"A": 1, "B": 1, "C": 1}, 30)
    merges.append("A1:C1")
    n = add({"A": "Attendees"}, {"A": 1, "B": 1}, 26)
    merges.append(f"A{n}:B{n}")
    for i, name in enumerate(r["attendees"]):
        add({"A": i + 1, "B": name}, {"A": 4}, 24)
    add(dict(zip(widths, ["Sl. No.", "Discussion Point", "Action to be Taken", "Due Date", "Responsible"])),
        {c: 2 for c in widths}, 30)
    for i, m in enumerate(r["mom"]):
        add({"A": i + 1, "B": m["p"], "C": m["a"], "D": m["due"], "E": m["r"]}, {"A": 4, "B": 5, "D": 4},
            height_for([(m["p"], 24), (m["a"], 58), (m["r"], 16)], 17) or 24)

    ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ct = "application/vnd.openxmlformats-officedocument.spreadsheetml"
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    xf = lambda font, fill, h, v="center": (f'<xf numFmtId="0" fontId="{font}" fillId="{fill}" borderId="1" xfId="0" applyFont="1" '
                                             f'applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="{h}" vertical="{v}" wrapText="1"/></xf>')
    styles = (f'{head}<styleSheet {ns}><fonts count="3"><font><sz val="12"/><name val="Times New Roman"/></font>'
              '<font><b/><sz val="14"/><name val="Times New Roman"/></font><font><b/><sz val="12"/><name val="Times New Roman"/></font></fonts>'
              '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
              '<fill><patternFill patternType="solid"><fgColor rgb="FFDCFBD3"/></patternFill></fill></fills>'
              '<borders count="2"><border/><border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border></borders>'
              '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="6"><xf/>'
              + xf(1, 0, "left") + xf(2, 2, "center") + xf(0, 0, "left") + xf(0, 0, "center") + xf(2, 0, "left")
              + "</cellXfs></styleSheet>")
    cols = "".join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i, w in enumerate(widths.values(), 1))
    sheet = (f'{head}<worksheet {ns}><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><cols>{cols}</cols><sheetData>{"".join(rows)}</sheetData>'
             f'<mergeCells count="{len(merges)}">' + "".join(f'<mergeCell ref="{m}"/>' for m in merges) +
             '</mergeCells><pageSetup orientation="landscape" fitToHeight="0"/></worksheet>')
    save_zip(path, {
        "[Content_Types].xml": f'{head}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{ct}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{ct}.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="{ct}.styles+xml"/></Types>',
        "_rels/.rels": f'{head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": f'{head}<workbook {ns} xmlns:r="{rel}"><sheets><sheet name="MOM" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": f'{head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{rel}/styles" Target="styles.xml"/></Relationships>',
        "xl/styles.xml": styles,
        "xl/worksheets/sheet1.xml": sheet,
    })
