#!/usr/bin/env python3
"""verify_with_pyarrow.py — independent check of test/roundtrip.js output.

Uses Apache Arrow (pyarrow) as a second, independent Parquet implementation:
  - from_csv.parquet: values and physical types must match the CSV fixture
    (codes stay strings, qty is int32, price is double, empty cell is null).
  - kashiwa_rewritten.parquet vs the original Kashiwa file: all cells equal.

Usage: python3 verify_with_pyarrow.py [original-kashiwa.parquet] [outdir]
Requires: pyarrow.
"""
import json
import sys

import pyarrow.parquet as pq

orig_path = sys.argv[1] if len(sys.argv) > 1 else \
    "/home/hatch/workspace/goals/goal-2/files/reader_test_kashiwa.parquet"
outdir = sys.argv[2] if len(sys.argv) > 2 else "/tmp/parquet-library-test"

failures = 0


def check(name, cond, detail=""):
    global failures
    print(("PASS  " if cond else "FAIL  ") + name + (f"  — {detail}" if detail else ""))
    if not cond:
        failures += 1


# --- from_csv.parquet -------------------------------------------------------
t = pq.read_table(f"{outdir}/from_csv.parquet")
check("csv parquet schema types",
      [str(f.type) for f in t.schema] == ["string", "string", "int32", "double", "string"],
      str([str(f.type) for f in t.schema]))
d = t.to_pylist()
check("csv parquet values",
      d[0] == {"code": "06", "name": "Widget, large", "qty": 12, "price": 1980.5, "note": "in stock"}
      and d[1] == {"code": "001", "name": "Gadget", "qty": 3, "price": 450.0, "note": None}
      and d[2] == {"code": "10", "name": "Gizmo", "qty": 0, "price": 99.99, "note": 'say "hi"'},
      json.dumps(d, ensure_ascii=False))

# --- Kashiwa ----------------------------------------------------------------
orig = pq.read_table(orig_path).to_pylist()
re = pq.read_table(f"{outdir}/kashiwa_rewritten.parquet").to_pylist()
check("kashiwa row count", len(orig) == len(re) == 565, f"{len(orig)} vs {len(re)}")

def norm(v):
    # JS round trip stringifies some physical types (timestamps, booleans);
    # compare on string form, with None preserved.
    return None if v is None else str(v)

mismatch = 0
for ro, rr in zip(orig, re):
    for k in ro:
        if norm(ro[k]) != norm(rr.get(k)):
            mismatch += 1
check("kashiwa all cells equal (string-normalized)", mismatch == 0,
      f"{mismatch} mismatches over {len(orig) * len(orig[0])} cells")

print("ALL PYARROW CHECKS PASSED" if failures == 0 else f"{failures} PYARROW CHECKS FAILED")
sys.exit(0 if failures == 0 else 1)
