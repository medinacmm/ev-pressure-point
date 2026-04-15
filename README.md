# EV Pressure Point — BlastPoint EV Readiness Visualization

**Tagline:** "The tax credit is gone. The EVs aren't. Find your utility's pressure point."

**Page title:** `EV Pressure Point | BlastPoint`

An interactive, self-contained web page showing where US electric utilities rank on EV readiness pressure within their peer cohort. Designed as a standalone marketing and sales lead capture tool for BlastPoint — a companion to the original Pressure Point (affordability) tool.

---

## The Story That Anchors This Tool

> **"Electric-vehicle sales plunged after president ended $7,500 tax credit, but high gas prices just helped drive 12% jump in used-EV sales"**

Every utility faces a new pressure point:
- **New EV sales dropped** after the federal tax credit ended (Sept 30, 2025)
- **Used EV sales jumped** 12% nationally — driven by high gas prices and lower-income adoption
- **Load is growing** regardless of which segment drives it
- **Most utilities are unprepared** — no EV TOU rate, no make-ready program, no charger strategy

This tool shows each utility its specific pressure points.

---

## What This Is

Utility executives land on the page, find their utility, and see:
1. Where they rank on EV pressure (within their cohort)
2. How new/used EV sales shifted in their territory post tax credit
3. How much load growth they face from EVs
4. What pricing/program gaps they have vs peers
5. Real BlastPoint case studies matched to their profile

The UX follows the same flow as the original Pressure Point:
1. Visitor lands → sees ranked list of utilities in their cohort
2. Hovers/searches → lead capture form appears
3. Form submit → full EV Pressure Point profile + case studies
4. Lead written to HubSpot in real time

---

## File Structure

```
ev-pressure-point/
├── preprocess.py                   # Master build script → generates index.html
├── index.html                      # Generated output — never edit by hand
├── ev_pressure_data.xlsx           # Source data (utility-level EV metrics)
├── netlify.toml                    # Netlify deployment config
├── netlify/functions/              # Serverless functions (lead capture, magic link auth)
└── logos/                          # Utility logos (reused from Pressure Point)
```

---

## Source Data: `ev_pressure_data.xlsx`

Generated from the utility-scorecard database + external sources. One row per utility.

### Core identity columns
| Column | Description |
|---|---|
| `Utility_ID` | Canonical unique identifier (EIA utility_id) |
| `Utility_Name` | Raw utility name |
| `State` | Two-letter state abbreviation |
| `Ownership` | `"Investor Owned"` or `"Municipal"` |
| `Customers` | Residential customer count (for tier assignment) |
| `Domain` | Utility website domain (for favicon display) |

### EV adoption metrics (the headline data)
| Column | Description |
|---|---|
| `New_EV_Registrations_2024_Q3` | New EV registrations in territory in Q3 2024 (pre-tax-credit) |
| `New_EV_Registrations_2025_Q4` | New EV registrations in territory in Q4 2025 (post-tax-credit) |
| `New_EV_Change_Pct` | % change pre→post tax credit end |
| `Used_EV_Registrations_2024_Q3` | Used EV registrations pre |
| `Used_EV_Registrations_2025_Q4` | Used EV registrations post |
| `Used_EV_Change_Pct` | % change pre→post |
| `Total_EVs_In_Territory` | Current cumulative EV count |
| `EV_Adoption_Rate_Pct` | EVs / Residential Customers × 100 |

### Load & infrastructure metrics
| Column | Description |
|---|---|
| `Projected_2030_EV_Count` | NREL SLOPE projection |
| `Projected_2030_MWh_Added` | Added annual MWh from EV charging by 2030 |
| `Projected_Load_Pct_Of_Residential` | % of current residential sales |
| `Public_Chargers_Count` | Total chargers in territory (AFDC) |
| `L2_Chargers` | Level 2 charger count |
| `DCFC_Chargers` | DC Fast charger count |
| `Utility_Owned_Chargers` | Chargers operated by the utility |
| `Third_Party_Chargers` | Chargers operated by others (ChargePoint, Tesla, EVgo) |
| `Chargers_Per_1000_EVs` | Infrastructure density metric |

### Program metrics
| Column | Description |
|---|---|
| `Has_EV_TOU_Rate` | Y/N — does utility offer EV-specific TOU rate |
| `Has_Make_Ready_Program` | Y/N — utility pays for panel/wiring upgrades |
| `Has_Charger_Rebate` | Y/N — rebates for residential chargers |
| `EV_Programs_Count` | Sum of programs (0-3) |

### Pressure & provoke fields
| Column | Description |
|---|---|
| `EV_Pressure_Score` | Composite score (higher = more pressure) |
| `EV_Readiness_Score` | 0-100 readiness composite (higher = better) |
| `Provoke_Tax_Credit_Impact` | Human-readable: "New EV sales dropped 38%" |
| `Provoke_Used_EV_Momentum` | Human-readable: "Used EV registrations up 18%" |
| `Provoke_Load_Forecast` | Human-readable: "Projected +45 GWh/year by 2030" |
| `Full_Provoke` | Full narrative insight (EV-specific) |

---

## Pressure Score Formula

```
ev_pressure_score = (
    (100 - EV_Readiness_Score) * 0.5        # Low readiness drives pressure
    + abs(New_EV_Change_Pct) * 0.2           # Sales volatility
    + Projected_Load_Pct_Of_Residential * 0.3  # Infrastructure risk
)
```

Higher pressure score = more vulnerability = ranked #1 in the cohort list.

### Readiness Score Components (0-100)

| Component | Weight | Full Credit |
|---|---|---|
| EV TOU rate offered | 25 pts | Y |
| Make-ready program offered | 20 pts | Y |
| Charger rebate offered | 15 pts | Y |
| Charger density (per 1,000 EVs) | 20 pts | Top quartile in state |
| Utility-owned share of chargers | 10 pts | ≥20% utility-owned |
| Projected 2030 load as % of res sales | 10 pts | <10% (manageable) |

---

## Data Sources

| Source | What It Gives | URL |
|---|---|---|
| **NREL SLOPE** | County-level EV stock + projections + charger counts | `maps.nrel.gov/slope` |
| **DOE AFDC** | Station-level chargers with lat/lon | `afdc.energy.gov/data_download` |
| **WA DOL** | VIN-level new/used EV registrations | `data.wa.gov` |
| **CA ZEV** | Zip-level EV counts, quarterly | `data.ca.gov` |
| **EIA-861 Schedule 6G** | Utility-reported EV customers + programs | `eia.gov/electricity/data/eia861/` |
| **Atlas EV Hub** | State/county EV registrations | `atlasevhub.com` |
| **Utility Scorecard DB** | Service territory, customers, rates, cohorts | Local SQLite |

---

## Cohort Tiers (reused from Pressure Point)

| Type | Large | Mid | Small |
|---|---|---|---|
| Investor Owned (IOU) | ≥ 500K customers | 100K–499K | < 100K |
| Municipal (Muni) | ≥ 100K customers | 25K–99K | < 25K |

6 cohorts × ranked by EV pressure score.

---

## How To Build

```bash
# Install Python dependencies
pip install openpyxl pandas

# Build the data (requires utility-scorecard DB)
python3 build_ev_data.py

# Generate the self-contained HTML
python3 preprocess.py

# Open locally
open index.html
```

### Netlify deployment

```bash
# Push to GitHub
git add .
git commit -m "Initial EV Pressure Point build"
git push

# On Netlify:
# - Site: ev-pressure-point
# - Publish directory: .
# - Functions: netlify/functions
# - Environment vars: HUBSPOT_TOKEN, NETLIFY_BLOBS_TOKEN (same as Pressure Point)
```

---

## Next Steps

1. **Data Pipeline (Phase A from EV_TOOL_STATUS.md)**
   - Download NREL SLOPE county datasets
   - Download AFDC stations
   - Download WA DOL + CA ZEV monthly data
   - Derive utility-level metrics via service territory join
   - Output to `ev_pressure_data.xlsx`

2. **Preprocess + HTML generation**
   - Adapt `preprocess.py` logic from original Pressure Point
   - Replace affordability pressure with EV pressure narrative
   - Customize provoke fields with EV-specific language

3. **Deploy**
   - Push to `medinacmm/ev-pressure-point`
   - Configure Netlify with same pattern as Pressure Point

See `EV_TOOL_STATUS.md` in the utility-scorecard repo for complete build plan.
