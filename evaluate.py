"""Score tidying methods against gold CSVs.

usage: python evaluate.py --split dev --method heuristic|naive|oracle|llm [-m qwen3:4b] [--no-retry]
Writes results/<split>_<method>[_<model>].json
"""
import argparse, json, re, time
from pathlib import Path
import pandas as pd
from agent import read_grid, apply_plan, tidy, to_number, to_date


def same(a, b):
    if pd.isna(a) and pd.isna(b):
        return True
    fa, fb = to_number(a) if not pd.isna(a) else None, to_number(b) if not pd.isna(b) else None
    if isinstance(a, (int, float)) or isinstance(b, (int, float)):
        return fa is not None and fb is not None and abs(fa - fb) < 0.006
    return str(a).strip() == str(b).strip()


def score(df, gold):
    """cell accuracy over gold cells, aligned by position; exact = shape + names + all cells."""
    hit = sum(same(df.iat[i, j], gold.iat[i, j])
              for i in range(min(len(df), len(gold))) for j in range(min(df.shape[1], gold.shape[1])))
    names = list(map(str, df.columns)) == list(gold.columns)
    exact = df.shape == gold.shape and names and hit == gold.size
    return {"cell_acc": hit / gold.size, "names_ok": names, "exact": exact, "rows": len(df), "gold_rows": len(gold)}


def heuristic_plan(grid):
    """Rule baseline: header = first all-text row with the most cells; table ends before the last
    row that is less than half full; types guessed by trying the parsers."""
    rows = {}
    for (r, c), v in grid.items():
        rows.setdefault(r, {})[c] = v
    width = max(len(v) for v in rows.values())
    header_row = next(r for r in sorted(rows) if len(rows[r]) == width and all(isinstance(v, str) for v in rows[r].values()))
    cols = sorted(rows[header_row])
    last = max(r for r in rows if r > header_row and len(rows[r]) >= len(cols) / 2)
    types = []
    for c in cols:
        vals = [rows[r][c] for r in rows if header_row < r <= last and c in rows[r]]
        t = "text"
        if vals and all(isinstance(v, str) and not v.startswith("%") and to_date(v) or hasattr(v, "year") for v in vals):
            t = "date"
        elif vals and all(to_number(v) is not None for v in vals):
            t = "percent" if any(str(v).startswith("%") for v in vals) else "number"
        types.append(t)
    return {"header_row": header_row, "last_data_row": last, "first_col": cols[0], "last_col": cols[-1],
            "drop_keywords": ["toplam", "total"], "skip_rows": [],
            "columns": [{"name": str(rows[header_row][c]).strip(), "type": t} for c, t in zip(cols, types)]}


def oracle_plan(grid, gold):
    """Plan built from the answer: checks that the plan language + parsers can reach 100%."""
    names = list(gold.columns)
    last = names[-1].split(" ")[-1]
    for (r, c), v in sorted(grid.items()):
        if str(grid.get((r, c + len(names) - 1))) in (last, names[-1]) and str(v) in names[0]:
            break
    skip = [rr for (rr, cc), v in grid.items() if rr > r and str(v).startswith("(")]
    typ = lambda n: ("date" if "Tarih" in n or "Giriş" in n else
                     "percent" if n in ("İndirim", "Sapma") else
                     "text" if pd.api.types.is_string_dtype(gold[n]) else "number")
    data_rows = [rr for (rr, cc) in grid if cc == c and rr > r and not str(grid[(rr, cc)]).upper().startswith(("TOPLAM", "KAYNAK", "*", "NOT"))]
    return {"header_row": r, "last_data_row": max(data_rows), "first_col": c, "last_col": c + len(names) - 1,
            "drop_keywords": ["TOPLAM"], "skip_rows": skip, "columns": [{"name": n, "type": typ(n)} for n in names]}


def run(split, method, model=None, retry=True):
    res = {}
    for x in sorted(Path("bench", split).glob("*.xlsx")):
        gold = pd.read_csv(x.with_suffix(".gold.csv"))
        t0, info = time.time(), {}
        try:
            if method == "naive":
                df = pd.read_excel(x)
            elif method == "llm":
                df, info = tidy(str(x), model, retry=retry)
            else:
                grid = read_grid(x)
                plan = heuristic_plan(grid) if method == "heuristic" else oracle_plan(grid, gold)
                df, info["problems"] = apply_plan(grid, plan)
            s = score(df, gold)
        except Exception as e:  # a crash scores zero, it does not stop the run
            s = {"cell_acc": 0.0, "names_ok": False, "exact": False, "error": repr(e)[:200]}
        s["sec"] = round(time.time() - t0, 2)
        s.update({k: v for k, v in info.items() if k in ("llm_calls", "problems")})
        res[x.stem] = s
    n = len(res)
    summary = {"files": n, "exact": sum(r["exact"] for r in res.values()),
               "mean_cell_acc": round(sum(r["cell_acc"] for r in res.values()) / n, 4),
               "mean_sec": round(sum(r["sec"] for r in res.values()) / n, 2)}
    tag = f"{split}_{method}" + (f"_{model.replace(':', '-')}" if model else "") + ("" if retry else "_noretry")
    Path("results").mkdir(exist_ok=True)
    Path("results", tag + ".json").write_text(json.dumps({"summary": summary, "files": res}, indent=1, ensure_ascii=False))
    print(tag, summary)
    return summary, res


if __name__ == "__main__":
    a = argparse.ArgumentParser()
    a.add_argument("--split", default="dev"); a.add_argument("--method", default="heuristic")
    a.add_argument("-m", "--model"); a.add_argument("--no-retry", action="store_true")
    args = a.parse_args()
    run(args.split, args.method, args.model, not args.no_retry)
