# 📊 Excel Sales Data Analysis & Interactive Dashboard

## 📌 Project Overview
An interactive sales dashboard built in Microsoft Excel designed to analyze store performance, product sales, and customer demographics. This portfolio project demonstrates dynamic data manipulation using modern Excel dynamic array formulas, interactive visuals, dynamic filtering, and automated data cleaning using VBA.

---

## 🚀 Key Features & Highlights

* 🤖 **Automated Data Cleaning (VBA Macro):** Includes a custom macro (`DataPre`) triggered by an on-sheet action button to automate raw data ingestion:
  * Parses delimited raw text into structured columns (`TextToColumns`).
  * Enforces data formatting across columns (Currency `$`, Short Date `m/d/yyyy`, and Time).
  * Automatically detects and removes duplicate records across all fields.
  * Converts clean ranges into structured Excel Tables with customized styling.
* 🎯 **Dynamic Store Filtering:** Integrated **Data Validation** dropdown list allowing users to select any store instantly.
* ⚡ **Advanced Dynamic Formulas:**
  * `=FILTER()`: Dynamically extracts store-specific transactions from the `Data Base` sheet without manual copying.
  * `=SORT()`: Automatically orders the filtered dataset to keep records structured and readable.
* 📊 **Interactive Data Visualizations:**
  * *Sales by Product Category*
  * *Sales by Brand & Gender*
  * *Revenue by Store*
* 🎛️ **Interactive Slicers:** Quick time-range filters for granular period analysis.

---

## 🛠️ Tools & Technologies Used
* **Automation:** VBA (Visual Basic for Applications) for ETL & Data Cleaning.
* **Dynamic Formulas:** `FILTER`, `SORT`, PivotTables.
* **Interactivity:** Data Validation, UI Action Buttons, Slicers.
* **Structure:** Multi-tab architecture (`Data Base`, `Pivot_Data`, `Dashboard`).
