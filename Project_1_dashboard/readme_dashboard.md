# 📊 Data Science Salary Dashboard - Excel Project

## 🎯 Project Overview
This project is a capstone combining core Excel skills to build an **interactive Data Science Salary Dashboard**. Instead of just analyzing static data, this dashboard gives end-users the power to explore salary trends dynamically.

![GIF](/0_Resources/pics_and_gifs/dashboard_overView.gif)

## 🛠️ Skills & Techniques Demonstrated
This project transitions from foundational Excel knowledge to advanced dashboard engineering.

### 1. Dynamic Data Preparation
- **Dynamic Arrays for Drop-downs:** Used `SORT(UNIQUE())` functions to automatically create ordered lists for data validation. This ensures the dashboard updates automatically if the source data changes, avoiding manual list management.
- **Data Validation (In-cell Dropdowns):** Restricted user input to the lists created above, making the dashboard foolproof and user-friendly.

![GIF](/0_Resources/pics_and_gifs/data_validation.gif)

### 2. Advanced Filtering Logic (The Engine)
- **Array Multiplication for Multi-Criteria Filtering:** Instead of nested `IF` statements, boolean logic was used to filter data for the charts based on 3 conditions simultaneously (Title, Country, Type).
```
=COUNT(
  IF(
   (jobs[job_country]=country)*
   (jobs[job_title_short]=A2)*
   (ISNUMBER(SEARCH(type,jobs[job_schedule_type]))),
    jobs[salary_year_avg],
    "No Value"
  )
)
```
- **`ISNUMBER(SEARCH())` for Partial Matches:** A specific technique to handle inconsistent data. For example, searching for "part-time" will successfully match a cell containing "full-time, part-time, temp work", preventing data loss.

### 3. Chart Engineering & Formatting
- **Monochromatic "Spotlight" Charting:** A dual-series technique where one series shows all data in a light color, and the other series only plots the data point in a dark color. This creates a dynamic highlight that draws the eye immediately.
- **Map Charts:** Leveraged Excel's geographic data types to plot salary data by country.
- **Custom Number Formatting:** Cleaned up chart axes using custom format codes (e.g., `$#,##0,"k"`) to display large numbers ($150,000) succinctly ($150k).

![](/0_Resources/pics_and_gifs/number_format.png)

### 4. Custom KPI Card Construction
- **Excel Hack for KPI Cards:** Since Excel lacks native KPI visuals, text boxes were linked directly to cells.
- **Layered Shapes:** Rectangles were sent behind text boxes to create the "card" background, proving that formatting and layering shapes is as crucial as the formulas themselves.

### 5. Production & Deployment
- **Workbook Protection:** Applied worksheet protection to lock all formatting and formulas, keeping only the three dropdown cells unlocked. This prevents users from breaking the model.
- **UI/UX Cleaning:** Removed gridlines, headings, chart borders, and hidden helper sheets to give the final workbook a clean, app-like interface suitable for clients or colleagues.

## 🧠 Key Insights & Why It Matters
- **Formula Readability is Key:** Using `Alt+Enter` to break long formulas into multi-line indented blocks is a pro habit that makes debugging possible.
- **Always Check Performance:** Just because an array formula *works* doesn't mean it scales well. Running complex formulas over full columns (instead of specific ranges) or across hundreds of rows can grind a workbook to a halt. Knowing when to switch to `COUNTIFS` or `SUMPRODUCT` is critical.
- **Separate Logic from Presentation:** The "hidden sheets" methodology (calculation, data validation, chart builder) keeps the front-end dashboard light and prevents clutter.

## 📝 Build Steps Summary
1.  **Setup:** Created "Data Validation" sheet to hold all unique, sorted lists for drop-downs (`SORT(UNIQUE())`).
2.  **Calculation Engine:** Built hidden helper sheets (Title, Country, Type, Platform) containing the complex `FILTER` and `MEDIAN/COUNTIFS` formulas.
3.  **Charts:** Created charts based on helper sheet data and implemented the dual-series "spotlight" effect.
4.  **KPI Cards:** Inserted Text Boxes and linked them to `XLOOKUP` formulas pulling the single most relevant metric.
5.  **Final Polish:** Removed Excel chrome (gridlines/headings), locked the sheet, and hidden background data tabs.