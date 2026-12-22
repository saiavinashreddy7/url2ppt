"""Charts stored as embedded objects (common in old .ppt files and decks made with LibreOffice).

PowerPoint shows them as a picture, but the object carries the chart's own data. When it can be read,
the chart is rebuilt as a real, editable chart with the same numbers; otherwise it stays an exact picture.

Read here:
- LibreOffice / OpenOffice charts (ODF chart inside the object)
- Excel charts saved in the new format (an .xlsx package with a chart part inside the object)
- Excel 97-2003 and MS Graph charts (a BIFF "Workbook" stream: data with xlrd, chart type from its records)

read_chart(blob) returns the same dict as pptread._chart, or None when there is no readable chart.
"""
import io, re, struct, zipfile

from lxml import etree

NS = {
    "chart": "urn:oasis:names:tc:opendocument:xmlns:chart:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}


def _clean(t):
    return " ".join((t or "").split())


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _result(kind, categories, series, title="", unit="", category_label="", why=""):
    from .pptread import fmt_num
    info = {"ok": False, "why": why, "title": title, "unit": unit, "category_label": category_label,
            "categories": categories, "series": series}
    texts = [title, unit, category_label] + categories + [s["name"] for s in series] + \
        [fmt_num(v) for s in series for v in s["values"] if v is not None]
    info["texts"] = [t for t in texts if t]
    if why:
        return info
    if not kind:
        info["why"] = "embedded chart of a type the builder can't draw"
    elif len(categories) < 2 or not series:
        info["why"] = "embedded chart with fewer than 2 categories"
    elif any(v is None for s in series for v in s["values"]) or any(len(s["values"]) != len(categories)
                                                                  for s in series):
        info["why"] = "embedded chart with empty or uneven values"
    elif kind in ("pie", "doughnut") and len(series) > 1:
        info["why"] = "embedded pie chart with more than one series"
    else:
        info.update(ok=True, kind=kind)
    return info


# ---------- containers ----------
def _streams(blob):
    """The packages inside an OLE object: (name, bytes) for each stream, or the blob itself."""
    if blob[:4] == b"PK\x03\x04":
        return [("package", blob)]
    if blob[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return []
    import olefile
    out = []
    try:
        ole = olefile.OleFileIO(io.BytesIO(blob))
        for entry in ole.listdir(streams=True, storages=False):
            name = "/".join(entry)
            try:
                out.append((name, ole.openstream(entry).read()))
            except Exception:
                pass
        ole.close()
    except Exception:
        return []
    return out


def read_chart(blob):
    for name, data in _streams(blob):
        try:
            if data[:4] == b"PK\x03\x04":
                with zipfile.ZipFile(io.BytesIO(data)) as z:
                    names = z.namelist()
                    if "content.xml" in names and b"office:chart" in z.read("content.xml")[:200000]:
                        return _odf(z.read("content.xml"))
                    charts = sorted(n for n in names if re.match(r"xl/charts/chart\d+\.xml$", n))
                    if charts:
                        return _drawingml(z.read(charts[0]))
            elif name.lower().endswith("workbook") or name.lower() == "book":
                r = _biff(data)
                if r:
                    return r
        except Exception:
            continue
    return None


# ---------- LibreOffice / OpenOffice (ODF) ----------
def _col(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch.upper()) - 64
    return n - 1


def _cells(addr):
    """'local-table.$B$2:.$B$5' -> list of (row, col), 0-based."""
    parts = [p for p in re.findall(r"\$?([A-Z]+)\$?(\d+)", addr or "")]
    if not parts:
        return []
    (c0, r0), (c1, r1) = parts[0], parts[-1]
    out = []
    for r in range(int(r0) - 1, int(r1)):
        for c in range(_col(c0), _col(c1) + 1):
            out.append((r, c))
    return out


def _odf(xml):
    root = etree.fromstring(xml)
    ch = root.find(".//chart:chart", NS)
    if ch is None:
        return None
    cls = (ch.get(f"{{{NS['chart']}}}class") or "").split(":")[-1]
    # styles: horizontal bars, stacked, 100%
    props = {}
    for st in root.iter(f"{{{NS['style']}}}style"):
        cp = st.find("style:chart-properties", NS)
        if cp is not None:
            props[st.get(f"{{{NS['style']}}}name")] = {k.split("}")[-1]: v for k, v in cp.attrib.items()}
    plot = ch.find("chart:plot-area", NS)
    pp = props.get(plot.get(f"{{{NS['chart']}}}style-name"), {}) if plot is not None else {}
    vertical = pp.get("vertical") == "true"
    stacked, percent = pp.get("stacked") == "true", pp.get("percentage") == "true"
    three_d = pp.get("three-dimensional") == "true" or (plot is not None and plot.get(f"{{{NS['chart']}}}dr3d") is not None)

    def text_of(el):
        return _clean(" ".join("".join(p.itertext()) for p in el.findall(".//text:p", NS))) if el is not None else ""

    title = text_of(ch.find("chart:title", NS))
    unit = cat_label = ""
    for ax in ch.findall(".//chart:axis", NS):
        t = text_of(ax.find("chart:title", NS))
        if ax.get(f"{{{NS['chart']}}}dimension") == "y":
            unit = t
        elif ax.get(f"{{{NS['chart']}}}dimension") == "x":
            cat_label = t
    # the data table, with repeated rows and cells expanded
    grid = []
    tbl = ch.find(".//table:table", NS)
    if tbl is None:
        return None
    for row in tbl.iter(f"{{{NS['table']}}}table-row"):
        cells = []
        for c in row.findall("table:table-cell", NS):
            rep = int(c.get(f"{{{NS['table']}}}number-columns-repeated", "1"))
            v = c.get(f"{{{NS['office']}}}value")
            val = _num(v) if v is not None else _clean("".join(c.itertext()))
            cells += [val] * min(rep, 200)
        for _ in range(min(int(row.get(f"{{{NS['table']}}}number-rows-repeated", "1")), 1000)):
            grid.append(cells)

    def at(rc):
        r, c = rc
        return grid[r][c] if r < len(grid) and c < len(grid[r]) else None

    cats = []
    cat_el = ch.find(".//chart:categories", NS)
    if cat_el is not None:
        cats = [_clean(str(at(rc) if at(rc) is not None else "")) for rc in
                _cells(cat_el.get(f"{{{NS['table']}}}cell-range-address"))]
        cats = [c[:-2] if c.endswith(".0") and _num(c) is not None else c for c in cats]
    series = []
    for s in ch.findall(".//chart:series", NS):
        vals = [at(rc) for rc in _cells(s.get(f"{{{NS['chart']}}}values-cell-range-address"))]
        vals = [v if isinstance(v, float) else _num(v) for v in vals]
        name_rc = _cells(s.get(f"{{{NS['chart']}}}label-cell-address"))
        name = _clean(str(at(name_rc[0]))) if name_rc and at(name_rc[0]) is not None else ""
        series.append({"name": name, "values": vals})
    if not cats and series:
        cats = [str(i + 1) for i in range(len(series[0]["values"]))]
    kinds = {"bar": "bar" if vertical else "column", "line": "line", "area": "area", "circle": "pie",
             "ring": "doughnut"}
    kind = kinds.get(cls)
    if kind in ("bar", "column") and stacked:
        kind = ("stacked_" + kind) + ("_100" if percent else "")
    elif kind == "area" and (stacked or percent):
        kind = None  # stacked areas: no equal in the builder
    info = _result(kind, cats, series, title, unit, cat_label)
    info["three_d"] = three_d
    return info


# ---------- Excel (new format) ----------
def _drawingml(xml):
    root = etree.fromstring(xml)
    plot = root.find(".//c:plotArea", NS)
    if plot is None:
        return None
    types = [el for el in plot if el.tag.endswith("Chart")]
    if len(types) != 1:
        return _result(None, [], [], why="embedded combined chart" if types else "embedded chart without data")
    el = types[0]
    tag = el.tag.split("}")[-1]
    three_d = "3D" in tag
    base = tag.replace("3D", "")

    def val(path, node=el):
        x = node.find(path, NS)
        return x.get("val") if x is not None else None

    kind = None
    if base == "barChart":
        kind = "bar" if val("c:barDir") == "bar" else "column"
        g = val("c:grouping") or "clustered"
        if g == "stacked":
            kind = "stacked_" + kind
        elif g == "percentStacked":
            kind = "stacked_" + kind + "_100"
    elif base == "lineChart":
        kind = "line" if (val("c:grouping") or "standard") == "standard" else None
    elif base == "areaChart":
        kind = "area" if (val("c:grouping") or "standard") == "standard" else None
    elif base == "pieChart":
        kind = "pie"
    elif base == "doughnutChart":
        kind = "doughnut"

    def cache(node):
        pts = {}
        for pt in node.iter(f"{{{NS['c']}}}pt"):
            v = pt.find("c:v", NS)
            pts[int(pt.get("idx", "0"))] = v.text if v is not None else ""
        n = max(pts) + 1 if pts else 0
        return [pts.get(i) for i in range(n)]

    series, cats = [], []
    for s in el.findall("c:ser", NS):
        tx = s.find("c:tx", NS)
        name = _clean(" ".join(t.text or "" for t in tx.iter(f"{{{NS['c']}}}v"))) if tx is not None else ""
        cat = s.find("c:cat", NS)
        if cat is not None and not cats:
            cats = [_clean(x or "") for x in cache(cat)]
        v = s.find("c:val", NS)
        series.append({"name": name, "values": [_num(x) for x in cache(v)] if v is not None else []})

    def title_of(node):
        t = node.find("c:title", NS) if node is not None else None
        return _clean(" ".join(x.text or "" for x in t.iter(f"{{{NS['a']}}}t"))) if t is not None else ""

    chart = root.find(".//c:chart", NS)
    unit = cat_label = ""
    for ax in plot.findall("c:valAx", NS):
        unit = unit or title_of(ax)
    for ax in plot.findall("c:catAx", NS):
        cat_label = cat_label or title_of(ax)
    info = _result(kind, cats, series, title_of(chart), unit, cat_label)
    info["three_d"] = three_d
    return info


# ---------- Excel 97-2003 / MS Graph (BIFF) ----------
def _records(data):
    i = 0
    while i + 4 <= len(data):
        rid, size = struct.unpack_from("<HH", data, i)
        yield rid, data[i + 4: i + 4 + size]
        i += 4 + size


def _biff(data):
    import xlrd
    kind, n_series = None, 0
    for rid, body in _records(data):
        if rid == 0x1003:                      # SERIES
            n_series += 1
        elif kind is None and rid == 0x1017 and len(body) >= 6:   # BAR (bars and columns)
            flags = struct.unpack_from("<H", body, 4)[0]
            kind = "bar" if flags & 1 else "column"
            if flags & 2:
                kind = "stacked_" + kind + ("_100" if flags & 4 else "")
        elif kind is None and rid == 0x1018:   # LINE
            flags = struct.unpack_from("<H", body, 0)[0] if len(body) >= 2 else 0
            kind = "line" if not flags & 3 else None
        elif kind is None and rid == 0x101A:   # AREA
            flags = struct.unpack_from("<H", body, 0)[0] if len(body) >= 2 else 0
            kind = "area" if not flags & 3 else None
        elif kind is None and rid == 0x1019 and len(body) >= 4:   # PIE
            kind = "doughnut" if struct.unpack_from("<H", body, 2)[0] else "pie"
    try:
        book = xlrd.open_workbook(file_contents=data, on_demand=False)
    except Exception:
        return None
    sheet = next((s for s in book.sheets() if s.nrows >= 2 and s.ncols >= 2), None)
    if sheet is None:
        return None
    rows = [[sheet.cell_value(r, c) for c in range(sheet.ncols)] for r in range(sheet.nrows)]
    rows = [r for r in rows if any(str(x).strip() for x in r)]

    def label(v):
        return _clean(f"{v:g}" if isinstance(v, float) else str(v))

    by_col = {"categories": [label(r[0]) for r in rows[1:]],
              "series": [{"name": label(rows[0][c]), "values": [_num(r[c]) if r[c] != "" else None for r in rows[1:]]}
                         for c in range(1, len(rows[0]))]}
    by_row = {"categories": [label(x) for x in rows[0][1:]],
              "series": [{"name": label(r[0]), "values": [_num(x) if x != "" else None for x in r[1:]]}
                         for r in rows[1:]]}
    pick = by_row if n_series and n_series == len(by_row["series"]) and n_series != len(by_col["series"]) else by_col
    return _result(kind, pick["categories"], pick["series"])
