# Supply Chain Network Optimization

## Project Overview

This project solves a minimum-cost routing problem for a real, multi-plant, multi-carrier
FMCG supply chain network. Given customer demand by product and destination, it decides how
many units to ship from which plant, via which carrier, to minimize total cost — while
respecting plant production capacity and plant/product compatibility. It then extends the
base model to explore a cost-vs-transit-time trade-off, a capacity-expansion capital
diagnostic, and two real business-rule corrections (VMI plant restrictions, CRF freight
cost handling).

**Problem solved:** given ~9,200 historical orders across 772 SKUs, 19 candidate plants, and
1,540 freight lane quotes, find the routing plan that minimizes total logistics cost (or a
cost/speed blend), and quantify what levers (capacity, freight mode, business rules)
actually move that cost.

## Dataset

Source: [Supply Chain Logistics Problem — Kaggle](https://www.kaggle.com/datasets/anisseezzebdi/supply-chain-logistics-problem)

Not committed to this repo — see [`data/README.md`](data/README.md) for the download link
and required file placement.

Sheets used: `OrderList`, `FreightRates`, `WhCosts`, `WhCapacities`, `ProductsPerPlant`,
`VmiCustomers`, `PlantPorts`.

## Optimization Approach

- **Formulation:** continuous Linear Program (LP). Decision variable `x[p,k,c,d]` = units of
  product `k`, produced at plant `p`, shipped by carrier `c`, to destination `d`.
- **Objective:** minimize `Σ [(warehousing cost) + (freight rate × unit weight) + λ·(transit
  time)] · x`, where `λ` is a tunable time-penalty weight.
- **Constraints:** demand fulfillment (equality), plant capacity (upper bound), plant/product
  compatibility, and VMI customer restrictions.
- **Solver:** [SciPy](https://scipy.org/) `optimize.linprog` with the
  [HiGHS](https://highs.dev/) dual-revised-simplex method.
- **Implementation detail:** the decision space (35,569 candidate routes) is built as sparse
  `scipy.sparse` constraint matrices, not dense NumPy arrays — a dense build of the same
  problem exhausts available memory. The sparse formulation solves in ≈0.15 seconds.
- **Scope:** the full order book (~29.5M units) exceeds the plants' combined 150-day capacity
  (~865K units) by roughly 40×, so the model is solved on the 120 lowest-aggregate-demand
  SKUs (47,437 units) — a genuine, unmodified subset of the real order data, not synthetic
  data. See Section 2 of the report for the EDA that drives this decision.

## Key Scenarios

| # | Scenario | What it tests |
|---|---|---|
| 1 | Cost minimization (baseline) | Pure least-cost routing, λ = 0 |
| 2 | Capacity expansion | +50% capacity at the three largest plants — is it worth it? |
| 3 | Transit-time prioritization | λ = 5.0 — how much does speed cost? |
| 4 | Cost–time sensitivity (λ sweep) | Full Pareto frontier across 8 λ values |
| 5 | VMI/CRF correction | Re-solved with VMI plant restrictions and CRF freight-cost rules enforced |

## Key Results

| Scenario | λ | Capacity | Total cost | Avg. transit (days) |
|---|---|---|---|---|
| Baseline | 0 | Standard | $26,725.09 | 4.19 |
| Expanded capacity (+50% at 3 plants) | 0 | +50% | $26,725.09 (unchanged) | 4.19 |
| Time-prioritized | 5.0 | Standard | $28,300.81 | 1.00 |
| **VMI/CRF-corrected (business-valid) baseline** | 0 | Standard | **$26,833.13** | **3.89** |

- Capacity expansion at the three largest plants returns **zero** measurable benefit — max
  utilization across all active plants is 22.8%, so no capacity constraint is binding.
- Most of the achievable transit-time compression (4.19 → 1.01 days) is available for a
  **0.49%** cost premium; the final increment (→ 1.00 days) costs roughly ten times as much
  per day of speed gained. See `outputs/frontier.csv` for the full 8-point sweep.
- The VMI/CRF-corrected baseline ($26,833.13) is the business-valid figure — it accounts for
  real contractual routing restrictions the uncorrected model ignores. It differs from the
  uncorrected baseline by 0.40%. The report's Section 5 header note explains exactly where
  each figure is used and why.

## Repository Structure

```
Supply-Chain-Network-Optimization/
│
├── data/
│   └── README.md                    # dataset not committed — Kaggle link + required sheets
│
├── src/
│   ├── 01_raw_eda.py                # raw-table profiling: missing values, capacity vs.
│   │                                 # demand, unit-weight distribution, freight-rate
│   │                                 # scatter, network topology
│   ├── 02_lp_scenarios.py           # cleaning, 120-SKU scoping, baseline LP, capacity
│   │                                 # expansion, time-prioritized scenario, cost
│   │                                 # composition, full λ sweep
│   ├── 03_vmi_crf_correction.py     # VMI/CRF business-rule correction, re-solved at
│   │                                 # customer-level demand granularity
│   └── 04_build_report_docx.py      # generates the .docx report from the executed
│                                     # results and figures below
│
├── outputs/
│   ├── frontier.csv                 # λ sweep: total_cost / avg_transit_days per λ
│   └── utilization.csv              # per-plant capacity utilization, baseline scenario
│
├── figures/                         # all charts embedded in the report
│   ├── eda_missing_values.png
│   ├── eda_capacity_vs_demand.png
│   ├── eda_unit_weight_dist.png
│   ├── eda_rate_vs_weight_bracket.png
│   ├── network_topology.png
│   ├── cost_composition.png
│   └── pareto_frontier.png
│
├── report/
│   └── Supply_Chain_Optimization_Report.docx
│
├── requirements.txt
└── README.md
```

## Reproducing the Results

```bash
pip install -r requirements.txt
```

Download the source workbook first — see [`data/README.md`](data/README.md) — and place it
at `data/Supply_chain_logistics_problem.xlsx`.

```bash
cd src
python 01_raw_eda.py              # writes figures to the working directory
python 02_lp_scenarios.py         # writes remaining figures + frontier.csv, utilization.csv
python 03_vmi_crf_correction.py   # prints the VMI/CRF-corrected baseline to stdout
python 04_build_report_docx.py    # rebuilds the Word report from scratch
```

Each script reads `Supply_chain_logistics_problem.xlsx` from the working directory it's run
in — either run scripts from inside `src/` with the workbook copied alongside, or adjust the
`pd.ExcelFile(...)` path at the top of each script to point at `../data/`.

## Data Notes and Limitations

- `WhCapacities`' "Daily Capacity" units (unit throughput vs. order count) are not confirmed
  by the source data — flagged as an open limitation, not resolved.
- 2 of 9 carrier codes in `FreightRates` map to both AIR and GROUND `mode_dsc` values in
  different rows, so an AIR-vs-GROUND unit split is not claimed anywhere in this analysis.
- 28 of 1,540 `FreightRates` rows (null/zero rate or transit time) are dropped as
  data-integrity noise before the lane lookup table is built.
- Inventory holding costs over the 150-day horizon are not modeled — the LP's objective is a
  lower bound on true landed cost, not the full figure.

Full limitations, next-step extensions (MILP plant consolidation, LSTM demand forecasting,
ESG/carbon constraints), and every caveat behind the numbers above are in Sections 6 and 8
of the report.
