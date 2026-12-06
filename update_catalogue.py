"""Command-line entry point.

    python update_catalogue.py --products "input/Product Details XL.xls" \
                               --farmer   "input/Farmer Extract XL.xls"

Run with --help for all options.
"""
from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path

from catalogue_updater.io_excel import InputError
from catalogue_updater.report import write_report
from catalogue_updater.updater import REVIEW, UNMATCHED, UPDATED, run

HERE = Path(__file__).resolve().parent


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Update the product catalogue from a farmer delivery extract.")
    ap.add_argument("--products", required=True, help="Product catalogue workbook (.xlsx/.xls)")
    ap.add_argument("--farmer", required=True, help="Farmer extract workbook (.xlsx/.xls)")
    ap.add_argument("--out-dir", default=str(HERE / "output"), help="Folder for results (default: ./output)")
    ap.add_argument("--config", default=str(HERE / "config.json"), help="Settings file (default: ./config.json)")
    ap.add_argument("--mappings", default=str(HERE / "manual_mappings.csv"),
                    help="Reviewer-approved matches (default: ./manual_mappings.csv)")
    ap.add_argument("--stock-mode", choices=["packs", "delivered"],
                    help="Override config: add packs (Delivered/Pack Size) or raw Delivered Qnty")
    ap.add_argument("--dry-run", action="store_true", help="Match and report only; don't write the catalogue")
    args = ap.parse_args(argv)

    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    logging.basicConfig(level=logging.INFO, format="%(levelname)-7s %(message)s")

    try:
        res = run(args.products, args.farmer, args.out_dir, args.config, args.mappings,
                  dry_run=args.dry_run, stock_mode=args.stock_mode)
    except InputError as e:
        logging.error("%s", e)
        return 2

    report = write_report(res, Path(args.out_dir) / "Update Report.xlsx")

    print()
    for o in res.outcomes:
        tgt = f"-> row {o.target.row}: {o.target.label()}" if o.target else ""
        print(f"  [{o.status:<9}] {o.line.name:<22} {tgt} {o.note}".rstrip())
    n = lambda s: sum(o.status == s for o in res.outcomes)  # noqa: E731
    print(f"\nUpdated {n(UPDATED)} | Review {n(REVIEW)} | Unmatched {n(UNMATCHED)} "
          f"| {len(res.changes)} cells written")
    print(f"Integrity: {res.integrity_msg}")
    if res.output_file:
        print(f"Updated catalogue: {res.output_file}")
    print(f"Report:            {report}")
    return 1 if res.integrity_ok is False else 0


if __name__ == "__main__":
    sys.exit(main())
