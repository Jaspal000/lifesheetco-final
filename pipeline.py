"""
LifeSheetCo Pipeline Runner
Generates all 50 planner sheets, runs recalc verification on each,
reports zero-error status before any file is considered production-ready.
"""
import os, sys, json, subprocess, shutil
from pathlib import Path

# Add parent dir so engine imports work
sys.path.insert(0, str(Path(__file__).parent))

from engine.builder import build_sheet, REGISTRY
from engine.chart_builders import add_charts

PRODUCTS = [
    (1,  "money",        "Paycheck Budget Planner"),
    (2,  "money",        "Monthly Budget Planner"),
    (3,  "money",        "Debt Payoff Tracker"),
    (4,  "money",        "Emergency Fund Tracker"),
    (5,  "money",        "Savings Goals Tracker"),
    (6,  "money",        "Bill Payment Organizer"),
    (7,  "money",        "Investment Portfolio Tracker"),
    (8,  "money",        "Net Worth Tracker"),
    (9,  "money",        "Sinking Funds Planner"),
    (10, "money",        "Cash Envelope System"),
    (11, "money",        "Dave Ramsey Baby Steps Tracker"),
    (12, "money",        "No-Spend Challenge Tracker"),
    (13, "money",        "Grocery Budget Planner"),
    (14, "money",        "Annual Financial Goals Planner"),
    (15, "money",        "Side Hustle Income Tracker"),
    (16, "money",        "Subscription Tracker"),
    (17, "money",        "Tax Deduction Tracker"),
    (18, "money",        "Car Payment & Expenses Log"),
    (19, "money",        "Home Buying Budget Planner"),
    (20, "money",        "Student Loan Payoff Tracker"),
    (21, "health",       "Workout Log & Progress Tracker"),
    (22, "health",       "Weight Loss Tracker"),
    (23, "health",       "Meal Prep Planner"),
    (24, "health",       "Macro & Calorie Tracker"),
    (25, "health",       "Habit Tracker"),
    (26, "health",       "Sleep Log & Quality Tracker"),
    (27, "health",       "Water Intake Tracker"),
    (28, "health",       "Supplement & Medication Log"),
    (29, "health",       "Running & Cardio Log"),
    (30, "health",       "Mental Health Journal Tracker"),
    (31, "productivity", "Annual Goal Planner"),
    (32, "productivity", "Daily Planner & To-Do System"),
    (33, "productivity", "Study Planner & Grade Tracker"),
    (34, "productivity", "Content Creator Calendar"),
    (35, "productivity", "Book Reading Log & Tracker"),
    (36, "productivity", "Password & Account Manager"),
    (37, "productivity", "Vision Board & Life Goals Planner"),
    (38, "productivity", "Travel Planner & Packing List"),
    (39, "productivity", "Self-Care Routine Planner"),
    (40, "productivity", "Gratitude & Mindfulness Journal"),
    (41, "home",         "Wedding Planner & Budget"),
    (42, "home",         "Moving House Checklist"),
    (43, "home",         "Home Cleaning Schedule"),
    (44, "home",         "Garden Planner & Plant Tracker"),
    (45, "home",         "Pet Care & Vet Log"),
    (46, "business",     "Freelance Income & Invoice Tracker"),
    (47, "business",     "Inventory Management System"),
    (48, "business",     "Client CRM & Project Manager"),
    (49, "business",     "Project Planner & Timeline"),
    (50, "business",     "Sales & Revenue Dashboard"),
]

SCRIPT_DIR  = Path(__file__).parent
RECALC      = SCRIPT_DIR / "scripts" / "recalc.py"
OUT_DIR     = SCRIPT_DIR / "outputs"
RECALC_TIMEOUT = 90   # seconds per file


def recalc_verify(xlsx_path: Path) -> dict:
    """Run recalc.py and return parsed JSON result."""
    result = subprocess.run(
        [sys.executable, str(RECALC), str(xlsx_path), str(RECALC_TIMEOUT)],
        capture_output=True, text=True
    )
    try:
        return json.loads(result.stdout)
    except json.JSONDecodeError:
        return {"status": "parse_error", "total_errors": -1,
                "stderr": result.stderr[:500]}


def run_pipeline(product_ids=None, output_dir=None, verbose=True):
    """
    Generate + verify sheets.
    product_ids: list of ints, or None = all 50
    Returns summary dict.
    """
    out = Path(output_dir) if output_dir else OUT_DIR
    out.mkdir(parents=True, exist_ok=True)

    targets = [p for p in PRODUCTS
               if product_ids is None or p[0] in product_ids]

    results = []
    passed = 0
    failed = 0

    for pid, cat, pname in targets:
        safe_name = pname.replace(" ", "_").replace("&","and").replace("/","_")
        filename  = f"{pid:02d}_{safe_name}.xlsx"
        xlsx_path = out / filename

        if verbose:
            print(f"[{pid:02d}/{len(PRODUCTS)}] Building: {pname} ...", end=" ", flush=True)

        # ── 1. Build ──────────────────────────────────────────
        try:
            build_sheet(pid, pname, str(xlsx_path))
        except Exception as e:
            if verbose: print(f"❌ BUILD ERROR: {e}")
            results.append({"id":pid,"name":pname,"status":"build_error",
                            "error":str(e),"errors":0,"formulas":0})
            failed += 1
            continue

        # ── 2. Verify ─────────────────────────────────────────
        verify = recalc_verify(xlsx_path)
        n_err  = verify.get("total_errors", 0)
        n_fml  = verify.get("total_formulas", 0)
        status = verify.get("status", "unknown")

        if status == "success":
            if verbose: print(f"✅  {n_fml} formulas, 0 errors")
            results.append({"id":pid,"name":pname,"status":"pass",
                            "errors":0,"formulas":n_fml,"path":str(xlsx_path)})
            passed += 1
        else:
            locs = []
            for etype, info in verify.get("error_summary", {}).items():
                locs += [f"{etype}@{l}" for l in info.get("locations",[])]
            if verbose:
                print(f"❌  {n_err} errors — {', '.join(locs[:5])}")
            results.append({"id":pid,"name":pname,"status":"fail",
                            "errors":n_err,"formulas":n_fml,
                            "error_locs":locs,"path":str(xlsx_path)})
            failed += 1

    summary = {
        "total": len(targets),
        "passed": passed,
        "failed": failed,
        "pass_rate": f"{100*passed//max(len(targets),1)}%",
        "results": results,
    }

    if verbose:
        print("\n" + "="*60)
        print(f"PIPELINE COMPLETE: {passed}/{len(targets)} passed ({summary['pass_rate']})")
        if failed:
            print(f"  ❌ FAILED ({failed}):")
            for r in results:
                if r["status"] != "pass":
                    print(f"     #{r['id']} {r['name']}: {r.get('error_locs',r.get('error',''))}")
        print("="*60)

    return summary


if __name__ == "__main__":
    # Quick smoke test: run first 5 products
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument("--ids", nargs="*", type=int, help="Product IDs to generate")
    parser.add_argument("--all", action="store_true", help="Generate all 50")
    parser.add_argument("--out", type=str, default=None, help="Output directory")
    args = parser.parse_args()

    if args.all:
        ids = None
    elif args.ids:
        ids = args.ids
    else:
        ids = [1, 2, 3]   # default smoke test

    summary = run_pipeline(product_ids=ids, output_dir=args.out)
    sys.exit(0 if summary["failed"] == 0 else 1)
