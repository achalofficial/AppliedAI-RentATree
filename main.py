#!/usr/bin/env python3
"""
main.py
───────
RentATree Mango Health Analyzer – entry point.

Pipeline
────────
1. Fetch tree listings from the RentATree public API
2. Download the primary photo for each tree
3. Analyze each photo with Claude Vision (claude-sonnet-4-6)
4. Generate a colour-coded three-sheet Excel report

Usage
─────
    python main.py

Requirements
────────────
    pip install -r requirements.txt
    Copy .env.example → .env and set ANTHROPIC_API_KEY
"""

import json
import os
import sys
from pathlib import Path

from dotenv import load_dotenv

load_dotenv()

from src.api_client import fetch_trees
from src.health_analyzer import analyze_tree_health
from src.image_downloader import download_images
from src.report_generator import generate_excel_report


# ── Path layout ────────────────────────────────────────────────────────────────
BASE_DIR    = Path(__file__).parent
IMAGES_DIR  = BASE_DIR / "tree_images"
DATA_DIR    = BASE_DIR / "data"
OUTPUT_DIR  = BASE_DIR / "output"

TREES_FILE    = DATA_DIR / "trees_data.json"
ANALYSIS_FILE = DATA_DIR / "health_analysis.json"
REPORT_FILE   = OUTPUT_DIR / "RentATree_Mango_Health_Analysis.xlsx"


def _banner(msg: str) -> None:
    print(f"\n{'─' * 60}")
    print(f"  {msg}")
    print(f"{'─' * 60}")


def main() -> None:
    _banner("RentATree  |  AI Mango Health Analyzer  |  v1.0")

    # ── Ensure directories exist ───────────────────────────────────────────────
    for d in (IMAGES_DIR, DATA_DIR, OUTPUT_DIR):
        d.mkdir(parents=True, exist_ok=True)

    # ── Validate API key ───────────────────────────────────────────────────────
    api_key = os.getenv("ANTHROPIC_API_KEY", "").strip()
    if not api_key:
        print("\n[ERROR] ANTHROPIC_API_KEY is not set.")
        print("  1. Copy .env.example to .env")
        print("  2. Add your key: ANTHROPIC_API_KEY=sk-ant-…")
        sys.exit(1)

    # ══════════════════════════════════════════════════════════════════════════
    # STEP 1 – Fetch tree listings
    # ══════════════════════════════════════════════════════════════════════════
    if TREES_FILE.exists():
        print(f"\n[1/4] Loading cached tree data …  ({TREES_FILE})")
        with open(TREES_FILE, encoding="utf-8") as f:
            trees = json.load(f)
    else:
        print("\n[1/4] Fetching tree listings from RentATree API …")
        trees = fetch_trees()
        with open(TREES_FILE, "w", encoding="utf-8") as f:
            json.dump(trees, f, indent=2)

    print(f"      {len(trees)} trees found")

    # ══════════════════════════════════════════════════════════════════════════
    # STEP 2 – Download images
    # ══════════════════════════════════════════════════════════════════════════
    print("\n[2/4] Checking / downloading tree images …")
    download_images(trees, IMAGES_DIR)

    # ══════════════════════════════════════════════════════════════════════════
    # STEP 3 – AI health analysis
    # ══════════════════════════════════════════════════════════════════════════
    if ANALYSIS_FILE.exists():
        print(f"\n[3/4] Loading cached analysis …  ({ANALYSIS_FILE})")
        with open(ANALYSIS_FILE, encoding="utf-8") as f:
            analysis = json.load(f)

        # Analyse any trees that were added since the last run
        analysed_codes = {r["tree_code"] for r in analysis}
        missing = [t for t in trees if t["treeCode"] not in analysed_codes]
        if missing:
            print(f"      {len(missing)} new trees found – analysing …")
            new = analyze_tree_health(missing, IMAGES_DIR, api_key)
            analysis.extend(new)
            with open(ANALYSIS_FILE, "w", encoding="utf-8") as f:
                json.dump(analysis, f, indent=2)
    else:
        print(f"\n[3/4] Analysing {len(trees)} trees with Claude Vision …")
        print("      (This may take a few minutes – one API call per tree)")
        analysis = analyze_tree_health(trees, IMAGES_DIR, api_key)
        with open(ANALYSIS_FILE, "w", encoding="utf-8") as f:
            json.dump(analysis, f, indent=2)

    print(f"      {len(analysis)} trees analysed")

    # ══════════════════════════════════════════════════════════════════════════
    # STEP 4 – Generate Excel report
    # ══════════════════════════════════════════════════════════════════════════
    print("\n[4/4] Generating Excel report …")
    generate_excel_report(trees, analysis, REPORT_FILE)

    # ── Summary ────────────────────────────────────────────────────────────────
    high   = [r for r in analysis if r.get("investment_rating") == "HIGH"]
    low    = [r for r in analysis if r.get("investment_rating") == "LOW"]
    medium = [r for r in analysis if r.get("investment_rating") == "MEDIUM"]
    best   = max(analysis, key=lambda x: x.get("overall_health_score", 0))

    _banner("ANALYSIS COMPLETE")
    print(f"  Trees analysed    : {len(analysis)}")
    print(f"  HIGH investment   : {len(high)}")
    print(f"  MEDIUM investment : {len(medium)}")
    print(f"  LOW  investment   : {len(low)}")
    print(f"\n  TOP PICK  →  {best['tree_code']}  "
          f"(score {best['overall_health_score']}/10  |  {best['investment_rating']})")
    print(f"\n  Report saved to   : {REPORT_FILE}")
    print("─" * 60)


if __name__ == "__main__":
    main()
