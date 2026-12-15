"""Local Excel-tidying agent: a small LLM (via Ollama) reads a preview of a messy
sheet and returns a JSON plan; plain Python applies and checks the plan.
The model never touches the data itself.

usage: python agent.py file.xlsx [-m qwen3:4b] [-o out.csv]
"""
import argparse, json, re, urllib.request
from datetime import date, datetime
from openpyxl import load_workbook
import pandas as pd

OLLAMA = "http://localhost:11434/api/chat"
TYPES = ["text", "number", "date", "percent"]
PLAN_SCHEMA = {
    "type": "object",
    "properties": {
        "header_row": {"type": "integer"},
        "last_data_row": {"type": "integer"},
        "first_col": {"type": "integer"},
        "last_col": {"type": "integer"},
        "drop_keywords": {"type": "array", "items": {"type": "string"}},
        "skip_rows": {"type": "array", "items": {"type": "integer"}},
        "columns": {"type": "array", "items": {"type": "object", "properties": {
            "name": {"type": "string"}, "type": {"type": "string", "enum": TYPES}},
            "required": ["name", "type"]}},
    },
    "required": ["header_row", "last_data_row", "first_col", "last_col", "drop_keywords", "skip_rows", "columns"],
}
SYSTEM = """You turn a messy spreadsheet into one clean table. You see the sheet as
lines 'R<row>: C<col>=<value> | ...' (1-based, empty cells omitted).
Return JSON only:
- header_row: the row holding the column names (the lowest header row if there are two).
- last_data_row: the last row of real records (NOT totals, notes, sources, footnotes).
- first_col, last_col: the column span of the table.
- drop_keywords: words marking non-record rows inside the span, e.g. "TOPLAM".
- skip_rows: other rows between header_row and last_data_row that are not records
  (e.g. a units row like "(TL)"); [] if none.
- columns: one entry per column from first_col to last_col: its name as written in
  the header (join the words if the header is split over two rows) and its type: text, number (amounts, counts, '1.234,56 TL'),
  date, or percent ('%12,5')."""

AY = {m: i + 1 for i, m in enumerate(["ocak", "şubat", "mart", "nisan", "mayıs", "haziran", "temmuz",
                                       "ağustos", "eylül", "ekim", "kasım", "aralık"])}


def read_grid(path):
    ws = load_workbook(path, data_only=True).active
    return {(c.row, c.column): c.value for row in ws.iter_rows() for c in row if c.value not in (None, "")}


def preview(grid, max_rows=60):
    lines = {}
    for (r, c), v in sorted(grid.items()):
        if r <= max_rows:
            v = v.date().isoformat() if isinstance(v, datetime) else v
            lines.setdefault(r, []).append(f"C{c}={v}")
    return "\n".join(f"R{r}: " + " | ".join(cs) for r, cs in lines.items())


def to_number(v):
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[^\d,.\-]", "", str(v))
    if not s:
        return None
    # ponytail: Turkish format assumed when a comma is present ("1.234,56"); fine for TR sheets
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif s.count(".") > 1 or re.search(r"\.\d{3}$", s):
        s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return None


def to_date(v):
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    s = str(v).strip().lower()
    if m := re.fullmatch(r"(\d{1,2})[./-](\d{1,2})[./-](\d{4})", s):
        return date(int(m[3]), int(m[2]), int(m[1])).isoformat()
    if m := re.fullmatch(r"(\d{1,2})\s+(\w+)\s+(\d{4})", s):
        if m[2] in AY:
            return date(int(m[3]), AY[m[2]], int(m[1])).isoformat()
    if m := re.fullmatch(r"(\d{4})-(\d{2})-(\d{2}).*", s):
        return f"{m[1]}-{m[2]}-{m[3]}"
    return None


PARSE = {"number": to_number, "percent": to_number, "date": to_date, "text": lambda v: str(v).strip()}


def apply_plan(grid, p):
    """Returns (DataFrame, problems). Problems feed the retry prompt."""
    cols, problems = p["columns"], []
    span = range(p["first_col"], p["last_col"] + 1)
    if len(cols) != len(span):
        problems.append(f"columns has {len(cols)} entries but first_col..last_col spans {len(span)}")
        cols = (cols + [{"name": f"col{i}", "type": "text"} for i in range(len(span))])[:len(span)]
    kw = [k.lower() for k in p["drop_keywords"] if k.strip()]
    rows = []
    skip = set(p.get("skip_rows", []))
    for r in range(p["header_row"] + 1, p["last_data_row"] + 1):
        if r in skip:
            continue
        raw = [grid.get((r, c)) for c in span]
        if all(v is None for v in raw):
            continue
        if any(k in str(v).lower() for v in raw if v is not None for k in kw):
            continue
        rows.append(raw)
    out, bad = [], {}
    for raw in rows:
        rec = []
        for v, col in zip(raw, cols):
            blank = v is None or str(v).strip() in ("-", "—", "")
            x = None if blank else PARSE[col["type"]](v)
            if not blank and x is None:
                bad.setdefault(col["name"], []).append(str(v))
            rec.append(x)
        out.append(rec)
    for name, vals in bad.items():
        problems.append(f"column '{name}': {len(vals)} values did not parse, e.g. {vals[:3]}")
    header = [str(grid.get((p["header_row"], c), "")).strip() for c in span]
    for h, col in zip(header, cols):
        if not h or h not in col["name"]:
            problems.append(f"column name '{col['name']}' is not in header_row (found '{h}')")
    if not out:
        problems.append("no data rows between header_row and last_data_row")
    return pd.DataFrame(out, columns=[c["name"] for c in cols]), problems


def ask(model, messages):
    body = json.dumps({"model": model, "messages": messages, "format": PLAN_SCHEMA, "stream": False,
                       "think": False, "options": {"temperature": 0, "num_ctx": 8192}}).encode()
    req = urllib.request.Request(OLLAMA, body, {"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=600) as f:
        return json.loads(json.loads(f.read())["message"]["content"])


def tidy(path, model, retry=True):
    grid = read_grid(path)
    msgs = [{"role": "system", "content": SYSTEM}, {"role": "user", "content": preview(grid)}]
    plan = ask(model, msgs)
    df, problems = apply_plan(grid, plan)
    tries = 1
    if problems and retry:  # one self-correction round with concrete errors
        msgs += [{"role": "assistant", "content": json.dumps(plan, ensure_ascii=False)},
                 {"role": "user", "content": "Your plan has problems:\n- " + "\n- ".join(problems) + "\nReturn a corrected plan."}]
        plan2 = ask(model, msgs)
        df2, p2 = apply_plan(grid, plan2)
        tries = 2
        if len(p2) < len(problems):
            plan, df, problems = plan2, df2, p2
    return df, {"plan": plan, "problems": problems, "llm_calls": tries}


if __name__ == "__main__":
    a = argparse.ArgumentParser()
    a.add_argument("file"); a.add_argument("-m", "--model", default="qwen3:4b"); a.add_argument("-o", "--out")
    args = a.parse_args()
    df, info = tidy(args.file, args.model)
    print(json.dumps(info, ensure_ascii=False, indent=1))
    df.to_csv(args.out or args.file.rsplit(".", 1)[0] + ".clean.csv", index=False)
