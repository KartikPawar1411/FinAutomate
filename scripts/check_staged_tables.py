"""Rebuild the staged valuation tables from the committed source files and compare.

Python 3, standard library only. Copies valuation/filings, market.csv and fx.csv to a
temporary folder, runs the same pipeline as `python scripts/valuation_data.py` (new
SQLite ledger, ingest, point-in-time snapshot, LTM, comps staging) and checks that every
table in valuation/tables/ is reproduced cell for cell. In Record_Lineage, the random
batch ID and the import timestamp differ on every run by design and are not compared.
"""
from pathlib import Path
import csv
import shutil
import sys
import tempfile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from valuation_data import connect, ingest, generate, dt  # noqa: E402

VOLATILE = {"Record_Lineage.csv": {"Batch_ID", "Imported"}}


def rows(path, skip=()):
    with path.open(encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        return reader.fieldnames, [{k: v for k, v in r.items() if k not in skip} for r in reader]


def main():
    committed = ROOT / "valuation" / "tables"
    problems, total = [], 0
    with tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp)
        shutil.copytree(ROOT / "valuation" / "filings", work / "filings")
        for name in ("market.csv", "fx.csv"):
            shutil.copy(ROOT / "valuation" / name, work / name)
        db = connect(work / "valuation.sqlite")
        for file in sorted((work / "filings").glob("*.csv")):
            ingest(db, file)
        generate(db, work, work / "tables", dt("2024-03-31"), dt("2023-12-31"), "USD")
        db.close()
        built = sorted(p.name for p in (work / "tables").glob("*.csv"))
        shipped = sorted(p.name for p in committed.glob("*.csv"))
        if built != shipped:
            problems.append(f"table set differs: built {built}, committed {shipped}")
        for name in built:
            skip = VOLATILE.get(name, set())
            head_new, new = rows(work / "tables" / name, skip)
            head_old, old = rows(committed / name, skip)
            if head_new != head_old:
                problems.append(f"{name}: headers differ")
            elif new != old:
                bad = next(i for i, (a, b) in enumerate(zip(new + [None], old + [None])) if a != b)
                problems.append(f"{name}: row {bad + 2} differs ({len(new)} rebuilt rows vs {len(old)} committed)")
            total += len(new)
    for p in problems:
        print("FAIL:", p)
    if problems:
        return False
    print(f"PASS: {len(built)} staged valuation tables ({total:,} rows) rebuilt from the source filings match the committed copies.")
    return True


if __name__ == "__main__":
    sys.exit(not main())
