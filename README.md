# 🏏 T20 Cricket Data Analytics — Best 11 Players Selection

An end-to-end **Sports Data Analytics & Business Intelligence** project analyzing player performances from the **2022 ICC Men's T20 World Cup** (sourced from **ESPNCricinfo**) to evaluate roles beyond basic averages and assemble an optimal **Playing XI ("Best 11")** using **JavaScript web scraping, Python (Pandas), Power Query, DAX, and Microsoft Power BI**.

---

## 🎯 Project Objectives

- 🔍 **Replace gut-feel scouting with data-driven selection** by evaluating context-aware T20 metrics such as Strike Rate, Boundary %, Dot Ball %, and Bowling Economy across match phases.
- 🔗 **Build a complete end-to-end analytics pipeline** spanning automated web data extraction, JSON-to-CSV ETL transformation, Star Schema dimensional modeling, and interactive Power BI reporting.
- 🏆 **Support dynamic Best 11 team building** through multi-parameter filtering across batting positions, playing roles, bowling styles, and impact metrics.

---

## 🏗️ Pipeline Architecture

```mermaid
flowchart LR
    A["🌐 ESPNCricinfo Web Pages"] -->|JavaScript Scrapers| B["📦 Raw JSON Files<br/>(t20_json_files)"]
    B -->|Python & Pandas ETL| C["📊 Cleaned CSV Tables<br/>(t20_csv_files)"]
    C -->|Power Query & Star Schema| D["🧩 Power BI Data Model"]
    D -->|DAX Measures & UI Mock-Up| E["📈 Interactive Dashboard<br/>(Codebasics-Cricket-Best-11.pbix)"]
    E -->|Dynamic Filtering| F["🏆 Optimal Best 11 Squad"]
```

---

## 🛠️ Tech Stack & Tools

| Layer | Tools & Technologies |
| :--- | :--- |
| **🕷️ Web Scraping** | JavaScript (ES6), DOM / Cheerio `$` Selectors (`navigate`, `collect`, `parse`) |
| **🐍 Data Wrangling & ETL** | Python, Pandas, Jupyter Notebook (`t20_data_preprocessing.ipynb`) |
| **🗄️ Data Modeling** | Microsoft Power Query, Star Schema (Fact & Dimension tables) |
| **📐 Analytics & Metrics** | DAX (Data Analysis Expressions) Measures & Calculated Columns |
| **📊 Visualization & Design** | Microsoft Power BI Desktop, PowerPoint (`Mock-Up.pptx`) |
| **📝 Reporting** | Markdown, Python (`python-docx`), Microsoft Word (`.docx`) |

---

## 🔄 End-to-End Workflow Breakdown

### 🕷️ 1. Data Sourcing & Web Scraping
Custom JavaScript scraper scripts extract tournament statistics directly from **ESPNCricinfo** (`id=14450`) and store the raw output as structured JSON files:
- [`t20_wc_match_results.js`](web_scrapping_codes/web_scrapping_codes/t20_wc_match_results.js) → [`t20_wc_match_results.json`](t20_json_files/t20_json_files/t20_wc_match_results.json)
- [`t20_wc_batting_summary.js`](web_scrapping_codes/web_scrapping_codes/t20_wc_batting_summary.js) → [`t20_wc_batting_summary.json`](t20_json_files/t20_json_files/t20_wc_batting_summary.json)
- [`t20_wc_bowling_summary.js`](web_scrapping_codes/web_scrapping_codes/t20_wc_bowling_summary.js) → [`t20_wc_bowling_summary.json`](t20_json_files/t20_json_files/t20_wc_bowling_summary.json)
- [`t20_wc_player_info.js`](web_scrapping_codes/web_scrapping_codes/t20_wc_player_info.js) → [`t20_wc_player_info.json`](t20_json_files/t20_json_files/t20_wc_player_info.json)

### 🧹 2. Data Preprocessing & ETL (`Python` & `Pandas`)
Implemented in [`t20_data_preprocessing.ipynb`](t20_data_preprocessing/t20_data_preprocessing.ipynb):
- Flattens nested JSON arrays across Match Results, Batting Summaries, Bowling Summaries, and Player Profiles.
- Cleans formatting inconsistencies and special/weird characters from player and scorecard strings.
- Builds a **`match_id` lookup dictionary** mapping team-pair combinations to scorecard IDs so all fact and dimension tables join cleanly.
- Exports 4 structured CSV tables into `t20_csv_files/t20_csv_files/` (plus a lightweight [`dim_players_no_images.csv`](dim_players_no_images.csv)).

### ⭐ 3. Star Schema Data Model
| Table | Type | Rows | Key Columns |
| :--- | :--- | :---: | :--- |
| **`dim_match_summary.csv`** | Dimension | 45 | `team1`, `team2`, `winner`, `margin`, `ground`, `matchDate`, `match_id` |
| **`dim_players.csv`** | Dimension | 229 | `name`, `team`, `image`, `battingStyle`, `bowlingStyle`, `playingRole`, `description` |
| **`fact_bating_summary.csv`** | Fact | 699 | `match`, `teamInnings`, `battingPos`, `batsmanName`, `runs`, `balls`, `4s`, `6s`, `SR`, `out/not_out`, `match_id` |
| **`fact_bowling_summary.csv`** | Fact | 500 | `match`, `bowlingTeam`, `bowlerName`, `overs`, `maiden`, `runs`, `wickets`, `economy`, `0s`, `4s`, `6s`, `wides`, `noBalls`, `match_id` |

### 📐 4. Key DAX Measures & Calculated Columns
Documented in [`DAX-Measures-and-Calculated-Columns.xlsx`](DAX-Measures-and-Calculated-Columns.xlsx):
- **🏏 Batting Metrics:** `Total Runs`, `Total Innings Batted`, `Total Innings Dismissed`, `Batting Avg`, `Total Balls Faced`, `Strike Rate`, `Batting Position`, `Boundary %`, `Avg. Balls Faced`, and calculated `boundary runs`.
- **🎯 Bowling Metrics:** `Wickets`, `Balls Bowled`, `Runs Conceded`, `Bowling Economy`, `Bowling Strike Rate`, `Bowling Average`, `Total Innings Bowled`, `Dot Ball %`, and `Boundary runs bowling`.
- **🎨 Interactive UI & Ordering:** `Player Selection`, `Display Text`, `Color Callout Value`, and `Custom Batting Order` (using `SWITCH(TRUE(), ...)` to order selected Best 11 candidates).

### 📊 5. Dashboard Design & Iterative Power BI Builds
- **Design & Scoping:** Guided by [`Paramaeter-Scoping.pdf`](Paramaeter-Scoping.pdf), [`Dashboarding-Tips.pdf`](Dashboarding-Tips.pdf), and [`Mock-Up.pptx`](Mock-Up.pptx).
- **Iterative `.pbix` Progression:**
  1. [`t20_cric_1_power_query.pbix`](t20_cric_1_power_query.pbix) — Initial Power Query ingestion & shaping
  2. [`Stage-2.pbix`](Stage-2.pbix) — Core data model & initial visuals
  3. [`Stage-3.pbix`](Stage-3.pbix) — Enhanced metrics, slicers & layout refinement
  4. [`Codebasics-Cricket-Best-11.pbix`](Codebasics-Cricket-Best-11.pbix) — Final interactive **Best 11** Power BI dashboard

---

## 📁 Repository Structure

```text
├── README.md
├── Project_Report.md
├── generate_report.py
├── Seminar_Report_Cricket_Analytics.docx
├── DAX-Measures-and-Calculated-Columns.xlsx
├── Dashboarding-Tips.pdf
├── Paramaeter-Scoping.pdf
├── Mock-Up.pptx
├── dim_players_no_images.csv
├── t20_cric_1_power_query.pbix
├── Stage-2.pbix
├── Stage-3.pbix
├── Codebasics-Cricket-Best-11.pbix
├── web_scrapping_codes/
│   └── web_scrapping_codes/
│       ├── t20_wc_match_results.js
│       ├── t20_wc_batting_summary.js
│       ├── t20_wc_bowling_summary.js
│       └── t20_wc_player_info.js
├── t20_json_files/
│   └── t20_json_files/
│       ├── t20_wc_match_results.json
│       ├── t20_wc_batting_summary.json
│       ├── t20_wc_bowling_summary.json
│       └── t20_wc_player_info.json
├── t20_data_preprocessing/
│   └── t20_data_preprocessing.ipynb
└── t20_csv_files/
    └── t20_csv_files/
        ├── dim_match_summary.csv
        ├── dim_players.csv
        ├── fact_bating_summary.csv
        └── fact_bowling_summary.csv
```

---

## 🚀 How to Explore & Run

1. **📊 View the Final Dashboard**
   - Open [`Codebasics-Cricket-Best-11.pbix`](Codebasics-Cricket-Best-11.pbix) in **Microsoft Power BI Desktop** to interact with player filters, role comparisons, and Best 11 squad selection.
2. **🐍 Re-run Data Preprocessing**
   - Open [`t20_data_preprocessing.ipynb`](t20_data_preprocessing/t20_data_preprocessing.ipynb) in Jupyter Notebook / VS Code (requires `pandas`) to inspect or re-export the JSON-to-CSV transformations.
3. **📄 Regenerate the Seminar Report**
   - Install `python-docx` and run:
     ```bash
     python generate_report.py
     ```
     to build [`Seminar_Report_Cricket_Analytics.docx`](Seminar_Report_Cricket_Analytics.docx).

---

## 📄 Documentation & Reports

- 📘 [`Project_Report.md`](Project_Report.md) — Concise project summary across all 4 stages
- 📑 [`Seminar_Report_Cricket_Analytics.docx`](Seminar_Report_Cricket_Analytics.docx) — Full formatted academic seminar report (generated via [`generate_report.py`](generate_report.py))
- 📐 [`DAX-Measures-and-Calculated-Columns.xlsx`](DAX-Measures-and-Calculated-Columns.xlsx) — Complete DAX formula reference

---

## 💡 Key Analytical Takeaways

- ⚡ **Context beats raw totals:** Players with moderate batting averages often deliver far greater T20 match impact when evaluated via **Strike Rate** and **Boundary %**.
- 🛡️ **Phase-aware bowling evaluation:** Combining **Bowling Economy** with **Dot Ball %** and **Bowling Strike Rate** distinguishes defensive powerplay bowlers from death-over wicket-takers.
- 🧩 **Balanced squad construction:** Multi-parameter scoping prevents role duplication and helps select complementary openers, middle-order anchors, power-hitters, all-rounders, and specialist bowlers.
