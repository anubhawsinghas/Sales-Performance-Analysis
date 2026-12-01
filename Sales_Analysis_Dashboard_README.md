# Sales Analysis Dashboard -- Excel Project

## Project overview

**Tool:** Microsoft Excel\
**Dataset:** Sample Superstore\
**Project type:** Sales analysis and interactive reporting

This project turns transaction-level retail sales data into an
interactive dashboard. It helps users review Total Sales, Total Profit,
Total Quantity, and Profit Margin, and explore performance by Region,
Category, Segment, and Ship Mode.

The workbook tabs visible in the project are: - `Dashboard` -- KPI
cards, slicers, and charts. - `KPI_Data` -- helper values used by the
KPI cards. - `Sample-Superstore` -- source dataset. - `Sales_Summary` --
sales summary. - `Regional Analysis` -- regional analysis. -
`Category Analysis` -- category analysis. - `Sub-Category` --
sub-category analysis. - `Ship Mode Analysis` -- shipping-mode analysis.

> KPI figures are dynamic. They change with slicer selections. Confirm
> the unfiltered totals in the workbook before quoting final figures in
> an interview.

## 1. Business problem

A transaction-level dataset can contain many rows, making it difficult
for a manager to quickly understand sales performance. This dashboard
summarizes the data and provides interactive filters so users can
compare results without manually preparing separate reports.

## 2. Objectives

1.  Summarize sales, profit, and quantity.
2.  Track key performance indicators.
3.  Compare sales and profit by region and category.
4.  Filter the report by ship mode, category, customer segment, and
    region.
5.  Present the results in one easy-to-use dashboard.

## 3. Dataset fields used

The dashboard visibly uses these dimensions and measures:

  Field       Purpose
  ----------- ------------------------------
  Region      Compare regional performance
  Category    Compare product categories
  Segment     Filter customer segments
  Ship Mode   Filter shipping methods
  Sales       Revenue measure
  Profit      Profit measure
  Quantity    Units-sold measure

The exact source row count, date coverage, and cleaning steps must be
verified from the workbook. Do not invent these details in an interview.

## 4. KPIs and formulas

### Total Sales

Total sales value for the currently selected records.

``` excel
=SUM(SalesData[Sales])
```

### Total Profit

Total profit for the currently selected records.

``` excel
=SUM(SalesData[Profit])
```

### Total Quantity

Total units sold in the currently selected records.

``` excel
=SUM(SalesData[Quantity])
```

### Profit Margin

Profit as a percentage of sales.

``` excel
=IFERROR(Total_Profit/Total_Sales,0)
```

Format the result as Percentage. Use the selected total profit divided
by selected total sales; do not use a simple average of row-level
percentages unless that is specifically the intended metric.

## 5. How the project works

### Step 1 -- Source data

The `Sample-Superstore` sheet contains the source transactions. The
source table was identified during setup as `SalesData`. A structured
Excel Table makes it easier for formulas and PivotTable source ranges to
include added rows, provided the PivotTables are refreshed.

### Step 2 -- PivotTables

PivotTables summarize transaction records. For example, a regional
PivotTable groups records by Region and summarizes Sales and Profit.
Category analysis groups by Category. Other sheets support sales
summary, sub-category, and ship-mode analysis.

### Step 3 -- PivotCharts

The Dashboard includes: - Region-wise Sales and Profit Analysis -
Category-wise Sales and Profit Analysis

PivotCharts make comparisons easier to understand. A chart updates when
its underlying PivotTable is filtered.

### Step 4 -- Slicers

The dashboard has four slicers: - Ship Mode - Category - Segment -
Region

A slicer is a visual filter for a PivotTable. To make one slicer control
multiple PivotTables, select the slicer, open **Slicer \> Report
Connections**, and select the relevant PivotTables.

For a slicer to connect to multiple PivotTables, they generally need
compatible source/cache structures. If Excel reports that the filter
control cannot be connected, check whether the PivotTables share the
same source/cache and whether the correct PivotTables are selected.

### Step 5 -- KPI helper sheet and cards

The KPI values are maintained on `KPI_Data`. The Dashboard cards are
shapes linked to those cells. The mapping used in this workbook is:

  KPI              Cell link
  ---------------- ----------------
  Total Sales      `=KPI_Data!B1`
  Total Profit     `=KPI_Data!B2`
  Total Quantity   `=KPI_Data!B3`
  Profit Margin    `=KPI_Data!B4`

To link a shape to a cell, select the shape by its border (not by
placing the cursor inside its text), click the Formula Bar, type the
reference, and press Enter. The shape displays the cell value while
retaining its visual design. The helper cell must already contain the
correct calculation or PivotTable-linked value; the shape link itself
does not calculate the KPI.

### Step 6 -- GETPIVOTDATA

`GETPIVOTDATA` retrieves a value from a PivotTable using a value-field
caption and a reference to a cell inside that PivotTable.

General pattern:

``` excel
=GETPIVOTDATA("Data Field", PivotTable_Cell)
```

Example pattern:

``` excel
=GETPIVOTDATA("Sum of Sales",'Regional Analysis'!$A$3)
```

The field caption and anchor cell must match the actual PivotTable. A
`#REF!` error can occur when the anchor is not inside the intended
PivotTable, the caption is incorrect, the field is not in the Values
area, or the PivotTable has moved or changed.

## 6. How a user operates the dashboard

1.  Open the Dashboard sheet.
2.  Review the four KPI cards.
3.  Select a Region, Category, Segment, or Ship Mode in the slicers.
4.  Observe the KPI values and connected charts.
5.  Combine filters to narrow the analysis.
6.  Clear slicer filters to return to the broader view.

Test one slicer at a time first, then test combinations.

## 7. Excel skills demonstrated

-   Excel Tables and structured references
-   PivotTables and PivotCharts
-   Slicers and Report Connections
-   `SUM`, `IFERROR`, and `GETPIVOTDATA`
-   Cell-linked shapes for KPI cards
-   Number and percentage formatting
-   Dashboard layout and data presentation

## 8. Refresh process

When new rows are added: 1. Add them to the `SalesData` table or confirm
the table has expanded. 2. Choose **Data \> Refresh All**. 3. Check that
PivotTables have refreshed. 4. Test slicer connections. 5. Verify KPI
helper cells, cards, and charts. 6. Save the workbook.

## 9. Validation checklist

-   Sales, Profit, and Quantity totals agree with the source data for
    the same filter context.
-   Profit Margin equals Total Profit divided by Total Sales.
-   Each slicer filters the intended PivotTables.
-   Multiple slicers work together.
-   Clearing filters restores the broader view.
-   KPI cards link to the correct `KPI_Data` cells.
-   No helper formula shows `#REF!`, `#VALUE!`, or `#DIV/0!`.
-   PivotTables are refreshed before presenting the workbook.

## 10. Possible future improvements

-   Add sales trends by month or year if a date field is available.
-   Add top and bottom products or sub-categories by profit.
-   Add order count or average order value if an order identifier is
    available.
-   Highlight negative or low-profit areas.
-   Consider Power BI if the report needs scheduled refresh, larger
    datasets, or broader sharing.

------------------------------------------------------------------------

# Interview Preparation

## 11. 60-second project introduction

"I created an interactive Sales Analysis Dashboard in Microsoft Excel
using the Sample Superstore dataset. My objective was to convert raw
sales records into a report that helps users understand sales, profit,
quantity sold, and profit margin.

I used PivotTables to summarize the data and PivotCharts to compare
sales and profit by region and category. I added slicers for Ship Mode,
Category, Segment, and Region so users can interactively filter the
report.

I created KPI cards for Total Sales, Total Profit, Total Quantity, and
Profit Margin. The KPI values are maintained in a helper sheet and
linked to dashboard shapes, allowing the cards to display the filtered
results. This project helped me practice data summarization, Excel
formulas, interactive reporting, and dashboard presentation."

## 12. Detailed explanation to say in an interview

**Business problem:**\
"The raw file contains individual sales transactions. It is difficult to
get a quick performance overview by manually reviewing rows. I created a
single dashboard to summarize the important measures and allow users to
filter the results."

**Data preparation:**\
"I used the Sample-Superstore sheet as the source and an Excel Table
named SalesData. Before analysis, I would check column headings, blank
values, data types, and whether numeric fields are stored correctly. I
would only claim specific cleaning steps if I actually performed them."

**Analysis:**\
"I used PivotTables to group records by Region and Category and
summarize Sales and Profit. The other analysis sheets provide additional
summaries such as sub-category and ship mode."

**Visualization:**\
"I used PivotCharts to show region-wise and category-wise sales and
profit comparisons."

**Interactivity:**\
"I added slicers for Ship Mode, Category, Segment, and Region. Through
Report Connections, I connected each slicer to the relevant PivotTables
so the report can be explored interactively."

**KPIs:**\
"I included Total Sales, Total Profit, Total Quantity, and Profit
Margin. The KPI helper cells are on KPI_Data, and the dashboard shapes
link to those cells. Profit Margin is Total Profit divided by Total
Sales."

**Validation:**\
"I checked that the KPI values and charts respond to slicer selections,
and that the margin is consistent with profit divided by sales. I also
check the PivotTable connections and refresh the workbook before
presenting it."

## 13. Common interview questions and answers

### Q1. What was the objective of this project?

**Answer:** "To analyze retail sales data and create an interactive
Excel dashboard showing revenue, profit, quantity, and profit margin,
with filters for region, category, segment, and ship mode."

### Q2. Why did you use PivotTables?

**Answer:** "PivotTables summarize transaction-level data quickly. They
let me group records by a field such as Region or Category and calculate
totals without manually writing separate calculations for every group."

### Q3. What is the difference between a PivotTable and a PivotChart?

**Answer:** "A PivotTable summarizes data in rows and columns. A
PivotChart displays the summarized data visually. Both can respond to
connected slicers."

### Q4. What is a slicer?

**Answer:** "A slicer is a visual filter. Users can click values such as
East, West, Furniture, or Consumer to filter connected PivotTables."

### Q5. How did you connect one slicer to multiple PivotTables?

**Answer:** "I selected the slicer, opened the Slicer tab, clicked
Report Connections, and selected the PivotTables that should respond.
The PivotTables need compatible source/cache structures."

### Q6. What is GETPIVOTDATA?

**Answer:** "It is an Excel function that retrieves a specific
summarized value from a PivotTable using the data-field caption and a
reference inside that PivotTable."

### Q7. Why did you create a KPI_Data sheet?

**Answer:** "It acts as a helper layer. It keeps KPI values separate
from the dashboard design. The KPI cards can link to simple cells,
making the dashboard easier to maintain."

### Q8. How did you calculate Profit Margin?

**Answer:** "I divided the selected Total Profit by selected Total Sales
and formatted the result as a percentage."

### Q9. What is the difference between Sales and Profit?

**Answer:** "Sales represent the revenue value generated by
transactions. Profit represents earnings after the costs reflected in
the dataset. High sales do not always mean high profit."

### Q10. What is the difference between Quantity and Order Count?

**Answer:** "Quantity is the number of units sold. Order Count is the
number of distinct orders. One order can contain multiple units, so
these are different measures."

### Q11. What would you do if a KPI showed #REF!?

**Answer:** "I would check whether the GETPIVOTDATA anchor points inside
the correct PivotTable, verify the exact field caption, confirm the
field is in the Values area, and check whether the PivotTable was moved
or changed."

### Q12. What would you do when new sales records are added?

**Answer:** "I would add them to the source Excel Table, run Refresh
All, and verify the PivotTables, slicer connections, KPI values, and
charts."

### Q13. What business insights can this dashboard provide?

**Answer:** "It helps management compare sales and profit by region and
category, examine performance for different customer segments and
shipping methods, and use profit margin to understand profitability
alongside revenue."

Do not name a best-performing region or category unless you have checked
the unfiltered report and verified the figures.

### Q14. What challenges did you face?

**Answer:** "One challenge was ensuring the slicers controlled the
intended PivotTables. Another was retrieving the correct KPI values and
displaying them in the cards without disturbing their formatting. I
checked Report Connections, validated the helper cells, and linked the
shapes to those cells."

### Q15. What would you improve next?

**Answer:** "I would add time-based sales trends, top and bottom
products by profit, and more detailed profitability analysis. If the
reporting needs grow, I would consider Power BI."

## 14. Important terms to remember

  Term                 Meaning
  -------------------- ----------------------------------------------
  Dataset              Collection of source records
  KPI                  Key Performance Indicator
  PivotTable           Tool to group and summarize data
  PivotChart           Chart based on PivotTable results
  Slicer               Visual filter
  Report Connections   Links a slicer to PivotTables
  GETPIVOTDATA         Retrieves a value from a PivotTable
  Sales                Revenue value
  Profit               Earnings after costs represented in the data
  Profit Margin        Profit as a percentage of sales
  Refresh All          Updates PivotTables from the source

## 15. Before the interview -- verify these details

-   Exact source row count and date range.
-   What data cleaning was actually performed.
-   The final formulas in KPI_Data.
-   The unfiltered KPI totals.
-   That all four slicers update the intended KPI values and charts.
-   That Refresh All works after a safe test update.

Be clear about the work you personally completed. Do not claim SQL,
Power Query, Power BI, automation, or statistical analysis unless you
actually used them in this project.
