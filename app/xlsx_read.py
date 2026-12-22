"""Reading .xlsx workbooks with the standard library only: sheet names, and each sheet as header + rows.

Used by the car-log importers (carlog_import.py) and by the Excel export in server.py, which copies
the layout of an existing workbook.
"""
import html
import re
import zipfile


def attr(tag: str, name: str) -> str | None:
    """Value of one attribute in an XML start tag, or None."""
    m = re.search(r"\s" + re.escape(name) + r'="([^"]*)"', tag)
    return m.group(1) if m else None


def si_text(si: str) -> str:
    """Plain text of a shared-string or inline-string item (rich-text runs joined)."""
    return html.unescape("".join(re.findall(r"<t(?:\s[^>]*)?>(.*?)</t>", si, re.S)))


def col_index(letters: str) -> int:
    """Column letters to a 1-based number: A -> 1, AA -> 27."""
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


def number(v) -> float | None:
    """A cell's text as a number ("1,234.5" -> 1234.5), or None when empty or not a number."""
    if v is None or v == "":
        return None
    try:
        x = float(str(v).replace(",", ""))
    except ValueError:
        return None
    return x if x == x else None  # drop NaN


def sheet_parts(blobs: dict) -> dict:
    """Sheet name -> path of its XML part inside the workbook."""
    wb = blobs["xl/workbook.xml"].decode("utf-8")
    rels = blobs["xl/_rels/workbook.xml.rels"].decode("utf-8")
    targets = {}
    for m in re.finditer(r"<Relationship\b[^>]*>", rels):
        rid, tgt = attr(m.group(0), "Id"), attr(m.group(0), "Target")
        if rid and tgt:
            targets[rid] = tgt.lstrip("/") if tgt.startswith("/") else "xl/" + tgt
    parts = {}
    for m in re.finditer(r"<sheet\b[^>]*>", wb):
        name, rid = attr(m.group(0), "name"), attr(m.group(0), "r:id")
        if name is not None and rid in targets:
            parts[html.unescape(name)] = targets[rid]
    return parts


def sheet_names(path: str) -> set:
    """Names of the sheets in an .xlsx, read from the workbook part only; empty when the file
    is not a readable workbook."""
    try:
        with zipfile.ZipFile(path) as z:
            return set(sheet_parts({n: z.read(n) for n in ("xl/workbook.xml", "xl/_rels/workbook.xml.rels")}))
    except (zipfile.BadZipFile, KeyError, OSError):
        return set()


def read_sheets(path: str) -> dict:
    """Every sheet of an .xlsx as (headers, rows), each row a {header: text} dict. Standard library only."""
    with zipfile.ZipFile(path) as z:
        blobs = {n: z.read(n) for n in z.namelist() if n.endswith((".xml", ".rels"))}
    parts = sheet_parts(blobs)
    sst = re.findall(r"<si>.*?</si>|<si/>", blobs.get("xl/sharedStrings.xml", b"").decode("utf-8"), re.S)
    out = {}
    for name, part in parts.items():
        xml = blobs.get(part, b"").decode("utf-8")
        grid = []
        for r in re.finditer(r"<row\b[^>]*?(?:/>|>(.*?)</row>)", xml, re.S):
            cells = {}
            for c in re.finditer(r"<c\b([^>]*?)(?:/>|>(.*?)</c>)", r.group(1) or "", re.S):
                attrs, inner = " " + c.group(1), c.group(2) or ""
                ref = re.match(r"([A-Z]+)", attr(attrs, "r") or "")
                if not ref:
                    continue
                kind = attr(attrs, "t")
                v = re.search(r"<v>(.*?)</v>", inner, re.S)
                if kind == "s" and v:
                    i = int(v.group(1))
                    text = si_text(sst[i]) if i < len(sst) else ""
                elif kind == "inlineStr":
                    text = si_text(inner)
                else:
                    text = html.unescape(v.group(1)) if v else ""
                cells[col_index(ref.group(1))] = text
            grid.append(cells)
        if not grid:
            out[name] = ([], [])
            continue
        width = max((max(r) for r in grid if r), default=0)
        head = [grid[0].get(i, "").strip() for i in range(1, width + 1)]
        rows = [{head[i - 1]: r.get(i, "") for i in range(1, width + 1)} for r in grid[1:] if any(v.strip() for v in r.values())]
        out[name] = (head, rows)
    return out
