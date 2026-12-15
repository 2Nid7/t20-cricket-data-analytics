# T20 Cricket Data Analytics: Best 11 Players

## Project Overview & Objectives
The primary objective of this Data Analytics project is to evaluate the performance of T20 cricket players during the 2022 World Cup and assemble an optimal "Best 11" team. The project encompasses end-to-end data analytics stages: from data scraping and cleaning to modeling, calculating advanced metrics, and building an interactive Dashboard using Power BI. 

## 1. Data Sourcing & Web Scraping
To ensure high accuracy and real-world relevance, the dataset was obtained directly from ESPNCricinfo. 
* **Web Scraping:** Custom JavaScript scripts (`web_scrapping_codes`) were developed to scrape key statistics from the ESPNCricinfo tables. 
* **Data Extracted:** The scripts systematically navigated through tournament web pages to extract comprehensive details encompassing:
  * Match Results and Summaries (`t20_wc_match_results.js`)
  * Detailed Batting Summaries (`t20_wc_batting_summary.js`)
  * Detailed Bowling Summaries (`t20_wc_bowling_summary.js`)
  * Player Profile Information (`t20_wc_player_info.js`)
* The raw output from the web scraping phase was safely stored in JSON format within the `t20_json_files` directory.

## 2. Data Preprocessing & Transformation
The extracted raw JSON datasets were nested and not suitable for immediate analysis. A robust ETL process was implemented using Python.
* **Jupyter Notebook:** A specialized notebook (`t20_data_preprocessing.ipynb`) utilized the `Pandas` library to flatten the JSON objects and perform data wrangling.
* **Data Cleaning & Integration:** Steps included handling missing values, standardizing formats, and generating critical interconnecting keys like `match_id`. For example, a unique dictionary mapping team combinations to `match_id` was created to seamlessly link Match Summary lines with Batting and Bowling entries.
* **Generating Tables:** After cleaning, the processed data was exported into analytical CSV files (`t20_csv_files`):
  * `dim_match_summary.csv`
  * `dim_players.csv`
  * `fact_bating_summary.csv`
  * `fact_bowling_summary.csv`

## 3. Data Modeling & DAX Calculation
With structured CSV files generated, the data was imported into Power BI for analysis.
* **Power Query:** Power Query was initially leveraged (`t20_cric_1_power_query.pbix`) for final shaping and establishing relationships (Star Schema) between the Fact Tables (Batting and Bowling performances) and the Dimension Tables (Match info and Player details).
* **Advanced Calculations:** Numerous critical metrics for analyzing T20 cricket players were developed using DAX (Data Analysis Expressions) as documented in `DAX-Measures-and-Calculated-Columns.xlsx`. These DAX measures allowed for dynamic aggregation to calculate values such as Strike Rate, Economy, Batting Average, and Boundary Percentage.

## 4. Dashboard Design & Visualization
Before actual implementation, thorough scoping was considered.
* **Scope & Design Planning:** Conceptual directions were planned to guide the project. A visual blueprint (`Mock-Up.pptx`) guided the UI/UX, along with requirements from `Paramaeter-Scoping.pdf` and best practices noted in `Dashboarding-Tips.pdf`.
* **Iterative Visualization:** The creation of the Power BI dashboards progressed in stages (`Stage-2.pbix`, `Stage-3.pbix`), finalizing in the `Codebasics-Cricket-Best-11.pbix` dashboard. The construction of the dashboard UI was meticulously recorded as seen through multiple mp4 screen recordings (`dashboard_building_screenrecord`).

## Final Outcomes
The project successfully bridges raw web data points to actionable insights. The final interactive Power BI dashboard (`Codebasics-Cricket-Best-11.pbix`) equips users with powerful filters and visualizations to evaluate player performance based on multiple nuanced parameters, providing the ultimate toolkit deciding the optimal T20 cricket "Best 11" squad.
