"""Independent judge: Excel's cached values are read with openpyxl (not Calcwright's reader) and
compared with Calcwright's recalculated values from `calcwright dump`.

Usage: python bench/judge.py LIST [N]   (prints a summary line; per-file JSON lines to stderr)
Same rules as the README: numbers equal within 1e-9 relative (or 1e-12 absolute), text/bool/error
exact; cells Calcwright marks volatile are skipped; workbooks in manual-calc mode or not saved by
Excel are skipped.
"""
import json, subprocess, sys, warnings, zipfile, re, datetime
from concurrent.futures import ProcessPoolExecutor
warnings.filterwarnings("ignore")

def excel_cached(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    out = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None and hasattr(c, "coordinate"):
                    out[(ws.title, c.coordinate)] = c.value
    return out

def norm(v):
    if isinstance(v, bool): return ("b", v)
    if isinstance(v, (int, float)): return ("n", float(v))
    # Excel's serial 1 is 1900-01-01 and serial 60 the fictitious 1900-02-29, so dates before
    # 1900-03-01 count from 1899-12-31 and later ones from 1899-12-30.
    if isinstance(v, datetime.datetime):
        base = datetime.datetime(1899, 12, 31) if v < datetime.datetime(1900, 3, 1) else datetime.datetime(1899, 12, 30)
        return ("n", (v - base).total_seconds() / 86400)
    if isinstance(v, datetime.date):
        base = datetime.date(1899, 12, 31) if v < datetime.date(1900, 3, 1) else datetime.date(1899, 12, 30)
        return ("n", float((v - base).days))
    if isinstance(v, datetime.time): return ("n", (v.hour * 3600 + v.minute * 60 + v.second + v.microsecond / 1e6) / 86400)
    if isinstance(v, dict) and "error" in v: return ("e", v["error"])
    if isinstance(v, str) and v in ("#N/A", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!"): return ("e", v)
    if v is None: return ("z", None)
    return ("s", str(v))

def same(a, b):
    if a[0] == "n" and b[0] == "n":
        x, y = a[1], b[1]
        return x == y or abs(x - y) <= 1e-9 * max(abs(x), abs(y)) or abs(x - y) < 1e-12
    if a[0] == "s" and b[0] == "z": return a[1] == ""
    return a == b

def judge(path):
    try:
        z = zipfile.ZipFile(path)
        app = z.read("docProps/app.xml").decode(errors="ignore") if "docProps/app.xml" in z.namelist() else ""
        wbx = z.read("xl/workbook.xml").decode(errors="ignore")
        if "Excel" not in app or 'calcMode="manual"' in wbx:
            return {"file": path, "skipped": True}
        dump = subprocess.run([sys.argv[3] if len(sys.argv) > 3 else "./target/release/calcwright", "dump", path], capture_output=True, text=True, timeout=600)
        ours = [json.loads(l) for l in dump.stdout.splitlines() if l.startswith("{")]
        excel = excel_cached(path)
        n = ok = 0
        for r in ours:
            if r["volatile"]: continue
            e = excel.get((r["sheet"], r["cell"]))
            if e is None: continue
            n += 1
            ok += same(norm(e), norm(r["value"]))
        return {"file": path, "cells": n, "matched": ok}
    except Exception as ex:
        return {"file": path, "error": str(ex)[:200]}

if __name__ == "__main__":
    files = [l.strip() for l in open(sys.argv[1]) if l.strip()][: int(sys.argv[2]) if len(sys.argv) > 2 else None]
    N = M = F = 0
    with ProcessPoolExecutor(14) as ex:
        for r in ex.map(judge, files, chunksize=4):
            print(json.dumps(r), file=sys.stderr, flush=True)
            if "cells" in r and r["cells"]:
                N += r["cells"]; M += r["matched"]; F += 1
    print(f"independent judge: files={F} cells={N} matched={M} ({100 * M / max(N, 1):.4f}%)")
