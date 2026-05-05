# 🚌 FlixBus Competitive Pricing Intelligence Engine

> **Automated price benchmarking system that identifies FlixBus routes priced significantly above or below the market — enabling data-driven pricing decisions at scale.**

---

## 📌 Project Overview

This project builds a full end-to-end **competitive pricing analysis pipeline** for FlixBus routes in India. Given a dataset of ~826,000 bus listings (FlixBus + competitors), the system automatically:

1. Segments competitors into **apples-to-apples similarity groups** (same route, bus type, and time slot)
2. Computes a **median competitor benchmark** per group
3. Flags FlixBus buses as `TOO HIGH`, `TOO LOW`, or `FAIR` using a ±15% threshold
4. Exports a **colour-coded Excel report** with per-flag summaries ready for pricing teams

The output is a business-ready artefact — not just raw numbers — with each flagged bus showing exactly which competitors drove the benchmark.

---

## 🎯 Problem Statement

FlixBus competes with dozens of operators on hundreds of intercity routes. Manually monitoring competitor prices across routes, bus types, and departure windows is impossible at scale.

**Questions this project answers:**
- Which of our buses are priced >15% above the market median? *(Risk: losing bookings)*
- Which are priced >15% below the market median? *(Risk: leaving revenue on the table)*
- How many comparable buses exist for each of our listings?
- What do competitors on the same route, same category, same time window actually charge?

---

## 📂 Repository Structure

```
flixbus-pricing-intelligence/
│
├── src/
│   └── pricing_analysis.py        # Main pipeline script (production-ready)
│
├── notebooks/
│   └── pricing_analysis.ipynb     # Interactive notebook with step-by-step walkthrough
│
├── data/
│   ├── raw/
│   │   └── dataset.xlsx           # Source data (826K rows, 32 columns) — not committed
│   └── processed/
│       ├── pricing_flags_full.csv         # All FlixBus buses with flags (full output)
│       └── pricing_flags_report.xlsx      # Colour-coded report (flagged buses only)
│
├── outputs/
│   └── output_100_rows_sample.xlsx        # Sample output (100 rows) for quick review
│
├── assets/
│   └── pipeline_diagram.png               # Architecture / workflow diagram
│
├── requirements.txt
├── .gitignore
└── README.md
```

---

## 📊 Dataset Description

| Field | Description |
|---|---|
| `Route Number` | Unique intercity route identifier |
| `Operator` | Bus operator (`Flixbus` = our buses; `Operator N` = anonymised competitors) |
| `Bus Type` | Vehicle model (e.g., Bharat Benz A/C Sleeper 2+1, Volvo Multi-Axle) |
| `Is AC / Is Seater / Is Sleeper` | Binary flags for bus amenity classification |
| `Departure Time` | Scheduled departure time |
| `Weighted Average Price (₹)` | Seat-count-weighted mean price — the primary pricing signal |
| `Fare List / Seat Prices` | Full seat-level price tiers |
| `Total Ratings / Number of Reviews` | Operator quality signals |
| `Available Seats / Total Seats` | Occupancy context |
| `SRP Rank` | Search result position (1/165 = top-ranked on that route) |

**Scale:** ~826,000 rows × 32 columns extracted from a live booking platform snapshot.

---

## ⚙️ Methodology & Pipeline

```
Raw Data (826K rows)
        │
        ▼
[STEP 1] Load & Identify FlixBus vs Competitors
        │  → df['Is Ours'] = (Operator == 'Flixbus')
        │
        ▼
[STEP 2] Feature Engineering
        │  → Bus Category: AC Sleeper / AC Seater / AC Seater-Sleeper / Non-AC
        │  → Time Bucket: Morning / Afternoon / Evening / Night
        │
        ▼
[STEP 3] Build Similarity Groups
        │  → Key: Route Number | Bus Category | Time Bucket
        │  → "Compare like with like" — prevents mixing premium sleepers with budget seaters
        │
        ▼
[STEP 4] Compute Competitor Benchmark (per group)
        │  → Uses MEDIAN (not mean) — robust to luxury outliers
        │  → Excludes FlixBus from benchmark to avoid circular pricing
        │  → Requires ≥ 3 comparables for statistical validity
        │
        ▼
[STEP 5] Price Difference Calculation
        │  → Price Diff (₹) = Our Price − Competitor Median
        │  → Price Diff (%) = Diff / Median × 100  ← normalised for cross-route comparison
        │
        ▼
[STEP 6] Flagging (Threshold = ±15%)
        │  → TOO HIGH  : Price Diff > +15%
        │  → TOO LOW   : Price Diff < −15%
        │  → FAIR      : Within ±15%
        │  → Insufficient Data : < 3 comparables
        │  → No Comparables   : Group not found in competitor data
        │
        ▼
[STEP 7] Export
           → pricing_flags_full.csv      (all FlixBus buses)
           → pricing_flags_report.xlsx   (flagged buses, colour-coded, auditable)
```

### Why Median Over Mean?

| Route 1 — AC Sleeper Night competitors | Price |
|---|---|
| Operator 3 (standard) | ₹734 |
| Operator 9 (standard) | ₹819 |
| Operator 12 (standard) | ₹756 |
| Operator 24 (Volvo luxury) | **₹1,190** ← outlier |

- **Mean** = ₹875 → inflated by the luxury Volvo
- **Median** = ₹788 → true mid-market price

Using median ensures FlixBus isn't benchmarked against premium products it doesn't compete with directly.

---

## 🛠️ Technologies Used

| Tool | Purpose |
|---|---|
| **Python 3.10+** | Core language |
| **pandas** | Data loading, transformation, groupby aggregations |
| **NumPy** | Vectorised calculations |
| **openpyxl** | Formatted Excel report generation (colours, borders, number formats) |
| **Jupyter Notebook** | Interactive exploration & documentation |

---

## 📈 Key Results & Insights

> *(Based on the sample output — full dataset results will vary)*

- **Flag Distribution:** A non-trivial share of FlixBus listings fall outside the ±15% fair-pricing window, pointing to actionable revenue optimisation opportunities
- **Similarity Group Coverage:** Thousands of unique route × category × time-bucket groups, each with independently computed benchmarks
- **Audit Trail:** Every flagged bus includes the specific competitor buses (operator, departure time, price, rating) that drove the benchmark — enabling pricing managers to validate or override flags with full context
- **Boundary Cases Handled:**
  - Routes with < 3 competitors → `Insufficient Data` (not falsely flagged)
  - FlixBus routes with no competitor equivalent → `No Comparables`

---

## 🚀 How to Run

### 1. Clone the repository
```bash
git clone https://github.com/your-username/flixbus-pricing-intelligence.git
cd flixbus-pricing-intelligence
```

### 2. Install dependencies
```bash
pip install -r requirements.txt
```

### 3. Add your data
Place your source `.xlsx` or `.csv` file in `data/raw/` and update the file path in `src/pricing_analysis.py`:
```python
df = pd.read_excel("data/raw/your_dataset.xlsx")
```

### 4. Run the pipeline
```bash
python src/pricing_analysis.py
```

Outputs will be saved to `data/processed/`:
- `pricing_flags_full.csv` — all FlixBus buses with flags
- `pricing_flags_report.xlsx` — colour-coded Excel report (flagged buses only)

### 5. Or explore interactively
```bash
jupyter notebook notebooks/pricing_analysis.ipynb
```

---

## 🔧 Configuration

Tunable parameters at the top of `src/pricing_analysis.py`:

```python
OUR_OPERATOR    = 'Flixbus'   # Change if operator name differs in your dataset
THRESHOLD       = 0.15        # ±15% → adjust for stricter/looser flagging
MIN_COMPARABLES = 3           # Minimum competitors needed to trust the benchmark
```

---

## 💡 Potential Extensions

- **Time-series tracking:** Run daily and track flag trends per route over time
- **Seat-level analysis:** Extend from weighted-average price to individual seat tier analysis
- **Elasticity modelling:** Combine with booking conversion data to estimate revenue impact of repricing
- **Dashboard:** Wrap outputs in a Streamlit or Power BI dashboard for pricing team self-serve

---

## 👤 Author

**Your Name**
Data Analyst | Python · pandas · Business Intelligence
[LinkedIn](https://linkedin.com/in/your-profile) · [GitHub](https://github.com/your-username)
