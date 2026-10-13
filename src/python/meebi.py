"""MeeBI scripting for Python: read tables and cells, write results back.

    import pandas as pd
    df = meebi.table("Transactions")
    summary = df.groupby("Category")["Revenue"].sum()
    meebi.set_table("Summary", summary)

Reads see the workbook as it was when the script started (plus anything the
script wrote itself). Every change is applied when the script finishes, as one
step that Ctrl+Z undoes.
"""

import datetime as _dt
import json as _json
import math as _math
import re as _re

_EPOCH = _dt.datetime(1899, 12, 30)
_snapshot = {"tables": [], "sheets": [], "active": "", "sheetNames": [], "tableNames": []}
_ops = []
_written = {}


def _reset(snapshot_json):
    global _snapshot, _ops, _written
    _snapshot = _json.loads(snapshot_json)
    _ops = []
    _written = {}


def _take_ops():
    return _json.dumps(_ops, allow_nan=False)


# ── values ───────────────────────────────────────────────────────────────

def _serial(d):
    if isinstance(d, _dt.datetime):
        if d.tzinfo is not None:
            d = d.replace(tzinfo=None)
        return (d - _EPOCH).total_seconds() / 86400
    return (_dt.datetime(d.year, d.month, d.day) - _EPOCH).days


def _cell(v):
    """A Python value as something a cell can hold."""
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    try:
        if v != v:  # NaN, NaT, pandas NA
            return None
    except Exception:
        pass
    if isinstance(v, (_dt.datetime, _dt.date)):
        return {"$date": _serial(v)}
    if isinstance(v, (int, float)):
        f = float(v)
        if _math.isnan(f) or _math.isinf(f):
            return None
        return int(v) if isinstance(v, int) else f
    if isinstance(v, str):
        return v
    t = type(v).__name__
    mod = type(v).__module__
    if mod.startswith("numpy"):
        if t.startswith("bool"):
            return bool(v)
        if t.startswith("datetime64"):
            try:
                import pandas as pd
                ts = pd.Timestamp(v)
                return None if pd.isna(ts) else {"$date": _serial(ts.to_pydatetime())}
            except Exception:
                return str(v)
        try:
            return _cell(v.item())
        except Exception:
            return str(v)
    if mod.startswith("pandas"):
        if t in ("NaTType", "NAType"):
            return None
        if t == "Timestamp":
            return {"$date": _serial(v.to_pydatetime())}
        if t == "Timedelta":
            return v.total_seconds() / 86400
        if t == "Period":
            return str(v)
    return str(v)


def _from_cell(v, kind=None):
    if isinstance(v, dict) and "$error" in v:
        return v["$error"]
    if kind == "date" and isinstance(v, (int, float)) and not isinstance(v, bool):
        return _EPOCH + _dt.timedelta(days=v)
    return v


# ── addresses ────────────────────────────────────────────────────────────

_A1 = _re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")


def _col_num(letters):
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _col_letters(c):
    s = ""
    c += 1
    while c:
        c, rem = divmod(c - 1, 26)
        s = chr(65 + rem) + s
    return s


def _addr(a1):
    m = _A1.match(a1.strip())
    if not m:
        raise ValueError(f'"{a1}" is not a cell address like "B2"')
    return int(m.group(2)) - 1, _col_num(m.group(1))


def _range(a1):
    parts = a1.split(":")
    r1, c1 = _addr(parts[0])
    r2, c2 = _addr(parts[1]) if len(parts) > 1 else (r1, c1)
    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


def _a1(r, c):
    return f"{_col_letters(c)}{r + 1}"


def _find(items, name, what):
    low = name.strip().lower()
    for it in items:
        if it["name"].lower() == low:
            return it
    known = ", ".join(x["name"] for x in items[:12]) or "none"
    raise KeyError(f'No {what} named "{name}". Known: {known}')


def _rows(data, header=True):
    """Rows of cells from a DataFrame, Series, dict, list of dicts or list of lists."""
    t = type(data).__name__
    if t == "Series":
        name = data.name if data.name is not None else "Value"
        data = data.to_frame(name=str(name))
        t = "DataFrame"
    if t == "DataFrame":
        idx = data.index
        plain_index = type(idx).__name__ == "RangeIndex" and idx.start == 0 and idx.step == 1
        if not plain_index:
            data = data.reset_index()
        cols = [str(c) if not isinstance(c, tuple) else " ".join(str(x) for x in c if str(x)) for c in data.columns]
        body = [[_cell(v) for v in row] for row in data.itertuples(index=False, name=None)]
        return ([cols] if header else []) + body
    if isinstance(data, dict):
        keys = list(data.keys())
        cols = [list(v) if isinstance(v, (list, tuple)) else [v] for v in data.values()]
        n = max((len(c) for c in cols), default=0)
        body = [[_cell(c[i] if i < len(c) else None) for c in cols] for i in range(n)]
        return ([[str(k) for k in keys]] if header else []) + body
    data = list(data)
    if data and isinstance(data[0], dict):
        keys = []
        for row in data:
            for k in row:
                if k not in keys:
                    keys.append(k)
        body = [[_cell(row.get(k)) for k in keys] for row in data]
        return ([[str(k) for k in keys]] if header else []) + body
    return [[_cell(v) for v in (row if isinstance(row, (list, tuple)) else [row])] for row in data]


def _op(**kw):
    _ops.append(kw)


# ── sheets ───────────────────────────────────────────────────────────────

class Sheet:
    """One sheet. Addresses are Excel style ("B2", "A1:C10"); rows and columns count from 1 / "A"."""

    def __init__(self, name):
        self._name = name

    def __repr__(self):
        return f"<Sheet {self._name!r}>"

    @property
    def name(self):
        return self._name

    def _data(self):
        for s in _snapshot["sheets"]:
            if s["name"].lower() == self._name.lower():
                return s
        return {"name": self._name, "values": [], "formulas": {}}

    def _do(self, fn, *args):
        _op(t="sheet", sheet=self._name, fn=fn, args=list(args))

    def _mine(self):
        return _written.setdefault(self._name.lower(), {})

    # reading
    def get_value(self, a1):
        """The value shown in a cell."""
        r, c = _addr(a1)
        mine = self._mine()
        if (r, c) in mine:
            return mine[(r, c)]
        vals = self._data()["values"]
        v = vals[r][c] if r < len(vals) and c < len(vals[r]) else None
        return _from_cell(v)

    value = get_value

    def get_values(self, a1=None):
        """A block of values as a list of rows; the whole used range when no address is given."""
        if a1 is None:
            a1 = self.used_range()
        r1, c1, r2, c2 = _range(a1)
        return [[self.get_value(_a1(r, c)) for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)]

    values = get_values

    def get_formula(self, a1):
        """The formula in a cell, or its value when it has none."""
        r, c = _addr(a1)
        f = self._data()["formulas"].get(f"{r}:{c}")
        return f if f is not None else self.get_value(a1)

    def used_range(self):
        vals = self._data()["values"]
        mine = self._mine()
        rows = max([len(vals)] + [r + 1 for r, _ in mine])
        cols = max([len(r) for r in vals] + [c + 1 for _, c in mine] + [1])
        return f"A1:{_a1(max(rows, 1) - 1, cols - 1)}"

    def last_row(self, col="A"):
        """Last filled row number in a column (0 when the column is empty)."""
        c = _col_num(col)
        vals = self._data()["values"]
        last = 0
        for r, row in enumerate(vals):
            if c < len(row) and row[c] not in (None, ""):
                last = r + 1
        for (r, cc), v in self._mine().items():
            if cc == c and v not in (None, ""):
                last = max(last, r + 1)
        return last

    def to_frame(self, a1=None, header=True):
        """The cells as a pandas DataFrame (first row as headings)."""
        import pandas as pd
        rows = self.get_values(a1)
        while rows and all(v in (None, "") for v in rows[-1]):
            rows.pop()
        if not rows:
            return pd.DataFrame()
        if header:
            cols = [str(h) if h not in (None, "") else _col_letters(i) for i, h in enumerate(rows[0])]
            return pd.DataFrame(rows[1:], columns=cols)
        return pd.DataFrame(rows)

    # writing
    def set_value(self, a1, value):
        """Write a value, or a formula when the text starts with "=". """
        r, c = _addr(a1)
        if isinstance(value, str) and value.startswith("="):
            self._do("setValue", a1, value)
            self._mine()[(r, c)] = None
        else:
            v = None if value == "" else _cell(value)
            self._do("setValues", a1, [[v]])
            self._mine()[(r, c)] = value

    def enter(self, a1, text):
        """Put text in a cell as if it was typed there: dates, percents, amounts and formulas are recognised."""
        r, c = _addr(a1)
        self._do("setValue", a1, str(text))
        self._mine()[(r, c)] = None

    def set_formula(self, a1, formula):
        self.set_value(a1, formula if formula.startswith("=") else "=" + formula)

    def set_values(self, a1, data, header=True):
        """Write a block starting at a cell: a DataFrame (with its headings), Series, dict or list of rows."""
        rows = _rows(data, header)
        r0, c0 = _addr(a1.split(":")[0])
        self._do("setValues", a1.split(":")[0], rows)
        mine = self._mine()
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                mine[(r0 + i, c0 + j)] = _from_cell(v["$date"], "date") if isinstance(v, dict) else v

    def clear(self, a1, what="contents"):
        """Clear "contents", "formats" or "all"."""
        self._do("clear", a1, what)
        if what != "formats":
            r1, c1, r2, c2 = _range(a1)
            mine = self._mine()
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    mine[(r, c)] = None

    def format(self, a1, bold=None, italic=None, underline=None, color=None, fill=None,
               number_format=None, align=None, font_size=None, wrap=None, **more):
        """Format cells, e.g. format("A1:C1", bold=True, fill="#dbeafe", number_format="#,##0.00")."""
        style = dict(more)
        if bold is not None: style["bold"] = bool(bold)
        if italic is not None: style["italic"] = bool(italic)
        if underline is not None: style["u"] = bool(underline)
        if color is not None: style["color"] = color
        if fill is not None: style["fill"] = fill
        if number_format is not None: style["numberFormat"] = number_format
        if align is not None: style["ha"] = align
        if font_size is not None: style["fs"] = font_size
        if wrap is not None: style["wrap"] = bool(wrap)
        self._do("format", a1, style)

    def sort(self, a1, keys, has_header=True):
        """Sort a block by columns, e.g. sort("A1:C20", [("B", False)]) for column B, largest first."""
        self._do("sort", a1, [{"column": c, "ascending": bool(asc)} for c, asc in keys], bool(has_header))

    def sort_by(self, column, ascending=True):
        """Sort the data on this sheet by a column heading."""
        self._do("sortBy", column, bool(ascending))

    def filter(self, column, op="eq", value="", value2=None):
        """Filter rows by a heading: op is eq, neq, gt, gte, lt, lte, between, contains, begins, ends, blank."""
        self._do("filter", column, op, _cell(value), *([] if value2 is None else [_cell(value2)]))

    def auto_filter(self):
        """Turn the filter buttons on the data on or off."""
        self._do("autoFilter")

    def rename(self, new_name):
        self._do("rename", new_name)
        self._name = new_name

    def clear_filter(self):
        self._do("clearFilter")

    def highlight_where(self, column, op="eq", value="", color="#fef08a"):
        self._do("highlightWhere", column, op, _cell(value), color)

    def freeze(self, rows, cols=0):
        self._do("freeze", int(rows), int(cols))

    def insert_rows(self, row, count=1):
        self._do("insertRows", int(row), int(count))

    def delete_rows(self, row, count=1):
        self._do("deleteRows", int(row), int(count))

    def insert_columns(self, col, count=1):
        self._do("insertColumns", col, int(count))

    def delete_columns(self, col, count=1):
        self._do("deleteColumns", col, int(count))

    def add_chart(self, a1, kind="column", title=None):
        """Add a chart over a block of cells (column, bar, line, area, pie, donut, scatter...)."""
        self._do("addChart", a1, kind, *([] if title is None else [title]))

    def select(self, a1):
        self._do("select", a1)

    def activate(self):
        self._do("activate")


# ── workbook ─────────────────────────────────────────────────────────────

def sheets():
    """Names of every sheet."""
    return list(_snapshot["sheetNames"])


def tables():
    """Names of every table."""
    return list(_snapshot["tableNames"])


def sheet(name):
    return Sheet(name)


def active_sheet():
    return Sheet(_snapshot["active"])


def add_sheet(name):
    """Add a new, empty sheet."""
    _op(t="wb", fn="addSheet", args=[name])
    return Sheet(name)


def table(name):
    """A table as a pandas DataFrame (dates become datetimes)."""
    t = _find(_snapshot["tables"], name, "table")
    data = {}
    for h, kind, col in zip(t["headers"], t["types"], t["cols"]):
        data[h] = [_from_cell(v, kind) for v in col]
    try:
        import pandas as pd
    except ImportError:
        keys = list(data.keys())
        n = len(t["cols"][0]) if t["cols"] else 0
        return [{k: data[k][i] for k in keys} for i in range(n)]
    df = pd.DataFrame(data)
    for h, kind in zip(t["headers"], t["types"]):
        if kind == "date":
            df[h] = pd.to_datetime(df[h], errors="coerce")
    return df


def set_table(name, data, index=True):
    """Put a result on its own new sheet as a table. Running the script again replaces that sheet.
    A DataFrame's index becomes columns (so groupby keys show); index=False drops it."""
    if index is False and type(data).__name__ == "DataFrame":
        data = data.reset_index(drop=True)
    rows = _rows(data, True)
    if len(rows) < 2:
        raise ValueError("set_table needs some rows")
    _op(t="setTable", name=str(name), rows=rows)
    return Sheet(str(name))


def alert(message):
    """Show a short message when the script finishes."""
    _op(t="alert", message=str(message))


# ── =PY() cells ──────────────────────────────────────────────────────────
# xl("A1:B10", headers=True) reads a range of the sheet. The formula engine reads
# every range the code names before it runs, so these are just looked up here.

_xl_inputs = {}


def _xl_key(ref):
    return str(ref).replace("$", "").strip().lower()


def _set_xl(inputs_json):
    global _xl_inputs
    _xl_inputs = {_xl_key(k): v for k, v in _json.loads(inputs_json).items()}


def xl(ref, headers=False):
    """A range, table or name of the workbook, as in Excel's Python in a cell:
    a pandas DataFrame when pandas is there (headers=True takes the first row as
    the column names), otherwise a list of rows. A single cell is its value."""
    key = _xl_key(ref)
    if key not in _xl_inputs:
        raise KeyError(f'xl("{ref}"): write the reference as text right in the code, e.g. xl("A1:B10")')
    rows = [[_from_cell(v) for v in row] for row in _xl_inputs[key]]
    if not headers and len(rows) == 1 and len(rows[0]) == 1:
        return rows[0][0]
    try:
        import pandas as pd
    except ImportError:
        return rows
    if headers:
        if not rows:
            return pd.DataFrame()
        cols = [str(h) if h is not None else f"Column{i + 1}" for i, h in enumerate(rows[0])]
        return pd.DataFrame(rows[1:], columns=cols)
    return pd.DataFrame(rows)


def _describe(v):
    t = type(v).__name__
    if t == "DataFrame":
        return f"DataFrame ({v.shape[0]} rows × {v.shape[1]} columns)"
    if t == "Series":
        return f"Series ({len(v)})"
    if t == "ndarray":
        return f"ndarray {tuple(v.shape)}"
    if isinstance(v, (list, tuple, dict, set)):
        return f"{t} ({len(v)})"
    text = repr(v)
    return text if len(text) <= 255 else text[:254] + "…"


def _cell_result(v, return_type=1):
    """A =PY() cell's result: one value, or rows that spill into the grid."""
    if v is None:
        return _json.dumps({"value": ""})
    t = type(v).__name__
    container = t in ("DataFrame", "Series", "ndarray", "Index") or isinstance(v, (list, tuple, dict, set, range))
    if return_type == 0 and container:
        return _json.dumps({"value": _describe(v)})
    if t == "ndarray" and getattr(v, "ndim", 1) == 0:
        return _json.dumps({"value": _cell(v.item())}, allow_nan=False)
    if container:
        if t in ("ndarray", "Index"):
            v = v.tolist()
        elif isinstance(v, (set, range)):
            v = list(v)
        if isinstance(v, (list, tuple)):
            v = [x.tolist() if type(x).__name__ == "ndarray" else x for x in v]
        return _json.dumps({"rows": _rows(v, True)}, allow_nan=False)
    if t == "Figure":
        return _json.dumps({"value": "Figure (use a Python visual in a report to see charts)"})
    return _json.dumps({"value": _cell(v)}, allow_nan=False)


# ── Python visuals in reports ─────────────────────────────────────────────

def _dataset(data_json):
    """The visual's fields as `dataset`: a pandas DataFrame when pandas is there,
    otherwise a dict of columns (dataset["Region"] works the same way)."""
    d = _json.loads(data_json)
    cols = {}
    for h, kind, col in zip(d["headers"], d["types"], d["cols"]):
        cols[h] = [_from_cell(v, kind) for v in col]
    try:
        import pandas as pd
    except ImportError:
        return cols
    df = pd.DataFrame(cols)
    for h, kind in zip(d["headers"], d["types"]):
        if kind == "date":
            df[h] = pd.to_datetime(df[h], errors="coerce")
    return df


def _figure_png(width_px, height_px, dpi=96):
    """The current matplotlib figure as a PNG (base64), or None when the script drew nothing."""
    import base64
    import io
    import matplotlib.pyplot as plt
    if not plt.get_fignums():
        return None
    fig = plt.gcf()
    try:
        fig.set_dpi(dpi)
        fig.set_size_inches(max(1.0, width_px / dpi), max(1.0, height_px / dpi))
        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=dpi)
        return base64.b64encode(buf.getvalue()).decode("ascii")
    finally:
        plt.close("all")
