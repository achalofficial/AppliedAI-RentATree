# RentATree – AI Mango Health Analyzer

> **Automatically evaluate every Alphonso mango tree listed on [rentatree.in](https://rentatree.in) using Claude AI Vision, and generate a colour-coded Excel investment report.**

---

## What This Project Does

[RentATree](https://rentatree.in) lets you lease a specific mango tree and receive fresh Alphonso mangoes at harvest. With 76+ trees available, choosing the healthiest one by hand is impractical.

This tool automates the entire workflow:

1. **Fetches** all tree listings from the RentATree public API
2. **Downloads** the primary photo for each tree
3. **Analyzes** every photo with **Claude claude-sonnet-4-6 Vision** — scoring 7 agronomic health factors per tree
4. **Recommends** the single best tree for investment
5. **Generates** a professional colour-coded Excel workbook with three sheets

---

## AI Health Factors Scored Per Tree

| # | Factor | What it Measures |
|---|---|---|
| 1 | Leaf Color | Nutritional status, photosynthetic capacity |
| 2 | Canopy Density | Terminal branch count → direct yield predictor |
| 3 | Disease Signs | Anthracnose, powdery mildew, sooty mold |
| 4 | Pest Damage | Hopper damage, borers, mealybugs |
| 5 | Trunk / Bark | Structural integrity, dieback risk |
| 6 | Branch Structure | Scaffold balance, fruiting wood availability |
| 7 | Overall Vigor | Active growth, systemic health |

Each factor scored **1–10** (10 = optimal). The **Overall Health Score** is the mean.

**Investment Ratings:**
- `HIGH` — score ≥ 7.5 — strong yield likely
- `MEDIUM` — score 5.5–7.4 — average return expected
- `LOW` — score < 5.5 — avoid

---

## Excel Output – Three Sheets

| Sheet | Contents |
|---|---|
| **Tree Health Analysis** | All trees with 7 factor scores, colour-coded green→yellow→red |
| **Top Investment Picks** | Full ranking by health score + best-pick summary box |
| **Mango Health Research** | 15 visual health factors sourced from UF/IFAS, PlantVillage, TNAU, CABI |

---

## Project Structure

```
RentATree/
├── main.py                  # Entry point – run this
├── requirements.txt         # Python dependencies
├── .env.example             # Environment variable template
├── .gitignore
├── src/
│   ├── __init__.py
│   ├── api_client.py        # Fetches tree listings from the RentATree API
│   ├── image_downloader.py  # Downloads tree photos from signed S3 URLs
│   ├── health_analyzer.py   # Claude Vision analysis – scores each tree
│   ├── report_generator.py  # Builds the Excel workbook
│   └── health_factors.py    # Research data on mango health indicators
├── data/                    # Auto-created: cached API data & analysis JSON
├── tree_images/             # Auto-created: downloaded tree photos
└── output/                  # Auto-created: Excel report saved here
```

---

## Quick Start

### 1. Clone / download the project

```bash
git clone <repo-url>
cd RentATree
```

### 2. Create a virtual environment (recommended)

```bash
python -m venv .venv

# Windows
.venv\Scripts\activate

# macOS / Linux
source .venv/bin/activate
```

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

### 4. Set your Anthropic API key

```bash
# Copy the template
cp .env.example .env
```

Open `.env` and replace the placeholder:

```
ANTHROPIC_API_KEY=sk-ant-your-key-here
```

Get your key at [console.anthropic.com](https://console.anthropic.com).

### 5. Run

```bash
python main.py
```

The first run downloads all images and calls the Claude API once per tree (~76 API calls). Results are cached in `data/` so subsequent runs are instant.

---

## Example Output

```
────────────────────────────────────────────────────────────
  RentATree  |  AI Mango Health Analyzer  |  v1.0
────────────────────────────────────────────────────────────

[1/4] Fetching tree listings from RentATree API …
      76 trees found

[2/4] Checking / downloading tree images …
      Downloading 76 new images …

[3/4] Analysing 76 trees with Claude Vision …
      (This may take a few minutes – one API call per tree)
  Analyzing: 100%|████████████| 76/76

[4/4] Generating Excel report …
      Saved: output/RentATree_Mango_Health_Analysis.xlsx

────────────────────────────────────────────────────────────
  ANALYSIS COMPLETE
────────────────────────────────────────────────────────────
  Trees analysed    : 76
  HIGH investment   : 5
  MEDIUM investment : 69
  LOW  investment   : 2

  TOP PICK  →  TREEMGAL0164  (score 8.0/10  |  HIGH)

  Report saved to   : output/RentATree_Mango_Health_Analysis.xlsx
────────────────────────────────────────────────────────────
```

---

## Caching & Incremental Runs

| File | Purpose |
|---|---|
| `data/trees_data.json` | Cached API response. Delete to re-fetch. |
| `data/health_analysis.json` | Cached AI analysis. Delete to re-analyse. |
| `tree_images/` | Cached photos. Images already present are skipped. |

If new trees are added to the RentATree platform, delete `data/trees_data.json` and re-run — only the new trees will be analysed (existing results are preserved).

---

## Technology Stack

| Component | Technology |
|---|---|
| AI Vision Model | [Claude claude-sonnet-4-6](https://www.anthropic.com/claude) via Anthropic Python SDK |
| Tree Data Source | RentATree public API (`rentatree.in/api/trees`) |
| Image Source | AWS S3 signed URLs from the API |
| Excel Generation | [openpyxl](https://openpyxl.readthedocs.io/) |
| Progress Display | [tqdm](https://tqdm.github.io/) |
| Config | [python-dotenv](https://pypi.org/project/python-dotenv/) |

---

## How the AI Analysis Works

For each tree, `health_analyzer.py`:

1. Finds the downloaded JPEG/PNG for that tree
2. Base64-encodes the image
3. Sends it to the **Claude claude-sonnet-4-6** multimodal API with a structured prompt
4. Receives a JSON response with all 7 factor scores
5. Validates and stores the result

The prompt instructs Claude to act as an agricultural analyst and score each factor using criteria derived from peer-reviewed research (UF/IFAS, Penn State PlantVillage, Frontiers in Microbiology, TNAU, CABI).

---

## Research Sources

The health factor scoring criteria (Sheet 3 of the Excel report) are based on:

- [Mango Diseases – UF/IFAS Extension](https://edis.ifas.ufl.edu/)
- [Mango Pests & Diseases – Penn State PlantVillage](https://plantvillage.psu.edu/topics/mango/infos)
- [Mango Anthracnose – Frontiers in Microbiology / PMC](https://pmc.ncbi.nlm.nih.gov/articles/PMC10484599/)
- [Canopy Management in Mango – Tamil Nadu Agricultural University](https://agritech.tnau.ac.in/horticulture/cm-mango-eng.pdf)
- [Mango Pests – UF/IFAS EDIS ENY-413](https://edis.ifas.ufl.edu/publication/IG073)
- [Terminal Branch Density & Yield – CABI](https://www.cabidigitallibrary.org/)

---

## Notes & Limitations

- Analysis is based on **one photo per tree** — additional angles would improve accuracy
- Signed S3 image URLs expire after 24 hours. If images fail to download, delete `data/trees_data.json` and re-run to get fresh URLs
- Claude's scores are AI estimates based on visual information only; on-site agronomic inspection would provide a definitive assessment
- API usage costs approximately **$0.003–$0.005 per tree** with Claude claude-sonnet-4-6 (vision)

---

## License

MIT — free to use, modify, and distribute.
