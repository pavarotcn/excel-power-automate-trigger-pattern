"""CLI:  python -m simulator demo | export | flow"""
import argparse
import logging
import os
import shutil
import sys
from collections import Counter

from .exporter import resolve_base, run_export
from .flow_sim import process_triggers

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MARKER = ".simulator-demo"


def _summary(label, res):
    counts = Counter(r["action"] for r in res)
    print("  %s: %s" % (label, dict(counts) if counts else "nothing to do"))


def demo(work):
    sample = os.path.join(ROOT, "samples", "open_claims_sample.xlsx")
    if not os.path.isfile(sample):
        sys.path.insert(0, os.path.join(ROOT, "samples"))
        import make_sample_workbook
        make_sample_workbook.build(sample)
    work = os.path.abspath(work or os.path.join(ROOT, "work", "demo"))
    if os.path.isdir(work):
        if os.path.exists(os.path.join(work, MARKER)):
            shutil.rmtree(work)  # only ever our own previous demo folder
        elif os.listdir(work):
            sys.exit("Refusing to use non-empty folder without demo marker: " + work)
    os.makedirs(work, exist_ok=True)
    open(os.path.join(work, MARKER), "w").close()
    wb = os.path.join(work, "open_claims.xlsx")
    shutil.copy(sample, wb)
    base = os.path.join(work, "shared")
    for n in (1, 2):
        print("Run %d" % n)
        ex = run_export(wb, base)
        print("  exporter: %s, %d vendor file(s), %d error row(s)" % (
            ex["batch_id"] if ex["trigger_path"] else "no new rows", len(ex["vendors"]), ex["errors"]))
        _summary("flow", process_triggers(base, wb))
    print("Work folder: " + work)


def main(argv=None):
    p = argparse.ArgumentParser(prog="simulator")
    sub = p.add_subparsers(dest="cmd", required=True)
    d = sub.add_parser("demo", help="run exporter + flow twice on the sample workbook")
    d.add_argument("--work", help="work folder (default: ./work/demo)")
    e = sub.add_parser("export", help="run the exporter only")
    e.add_argument("workbook")
    e.add_argument("--base")
    e.add_argument("--vendors", nargs="*", help="vendor IDs (default: all)")
    f = sub.add_parser("flow", help="run the flow simulator only")
    f.add_argument("workbook")
    f.add_argument("--base")
    a = p.parse_args(argv)
    logging.basicConfig(level=logging.WARNING, format="  [%(name)s] %(message)s")
    if a.cmd == "demo":
        demo(a.work)
    elif a.cmd == "export":
        import openpyxl
        base = a.base or resolve_base(openpyxl.load_workbook(a.workbook), a.workbook)
        print(run_export(a.workbook, base, a.vendors))
    else:
        import openpyxl
        base = a.base or resolve_base(openpyxl.load_workbook(a.workbook), a.workbook)
        _summary("flow", process_triggers(base, a.workbook))


if __name__ == "__main__":
    main()
