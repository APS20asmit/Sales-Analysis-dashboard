# Step-by-step analysis guide

This guide explains how the workbook was built and every Excel formula in it. Follow it to rebuild
the analysis by hand in Excel. The data is synthetic.

Source file: `data/supermarket_sales_raw.csv` (1,068 rows, 17 columns). In Excel open it with
Data > From Text/CSV, then load it into a sheet named `Raw_Data`.

---

## Part 1 - Understand and clean the data

Work on a copy of `Raw_Data` named `Cleaned_Data`. Never edit the raw sheet.

### Step 1: Inspect

| Question | Formula or tool | Result here |
|---|---|---|
| How many records? | `=COUNTA(A2:A1069)` | 1,068 |
| How many duplicate rows? | Data > Remove Duplicates (all columns) shows the count | 28 |
| Duplicate Order IDs? | `=SUMPRODUCT(--(COUNTIF(A2:A1069,A2:A1069)>1))` | 56 (28 pairs) |
| Blank cells per column | `=COUNTBLANK(D2:D1069)` | e.g. 12 blank names |
| Numbers stored as text | `=SUMPRODUCT(--ISTEXT(J2:J1069))` | 20 in Quantity |
| Dates stored as text | `=SUMPRODUCT(--ISTEXT(B2:B1069))` | 25 |
| Odd category spellings | Filter the column and read the drop-down list | Region, Category, Payment Mode, Gender |
| Impossible values | Filter Quantity `<= 0` | 4 rows |

Tip: text-typed numbers and dates are left-aligned by default.

### Step 2: Remove duplicates and invalid rows
1. Select the data, Data > Remove Duplicates, tick all 17 columns. 28 rows removed.
2. Filter Quantity `<= 0` (use a helper column if Quantity still contains text). Delete the 4 rows.

### Step 3: Fix data types
- Quantity: `=VALUE(J2)`, or select the column > Data > Text to Columns > Finish. Paste as values.
- Order Date: `=IF(ISTEXT(B2),DATEVALUE(B2),B2)`, then format as `dd-mmm-yyyy`. (`DATEVALUE` reads `2024-03-15` and `15-Mar-2024` in English locales.)

### Step 4: Standardise text
- Spaces and case: `=TRIM(PROPER(O2))` for Region.
- Payment Mode and Gender: build a small lookup table (for example `upi -> UPI`, `cc -> Credit Card`, `m -> Male`) and use `=IFERROR(VLOOKUP(TRIM(Q2),PayMap,2,FALSE),"Unknown")`. VLOOKUP ignores case, so one row per spelling is enough.
- Category and Sub-Category: look them up from a product master (one row per Product ID) with `=INDEX(Master[Category],MATCH(F2,Master[Product ID],0))`.

### Step 5: Handle missing values

| Column | Rule | Formula |
|---|---|---|
| Customer Name, Gender, State | Take the value from another order of the same customer | `=IF(D2="",IFERROR(INDEX(CustMaster[Name],MATCH(C2,CustMaster[ID],0)),"Unknown"),D2)` |
| Payment Mode | Cannot be recovered | `=IF(Q2="","Unknown",Q2)` |
| Unit Price | `Sales / Quantity` | `=IF(K2="",ROUND(L2/J2,2),K2)` |
| Sales | `Quantity x Unit Price` | `=ROUND(J2*K2,2)` |
| Cost | Estimate with the product's median cost ratio (an assumption) | `=ROUND(L2*MEDIAN(IF(G:G=G2,M:M/L:L)),2)` (array formula) |
| Profit | `Sales - Cost` | `=ROUND(L2-M2,2)` |

`CustMaster` is a list of Customer ID, Name, Gender, State taken from rows where those fields are filled (Data > Remove Duplicates on Customer ID).

### Step 6: Validate the calculations
Find wrong values before overwriting them. In helper columns on the raw copy:
- Sales check: `=ABS(J2*K2-L2)>0.01` (12 rows were wrong, for example a dropped or extra digit)
- Profit check: `=ABS(L2-M2-N2)>0.01` (18 rows were wrong)

Then paste the corrected values. The cleaned sheet keeps a permanent check column:

`=IF(AND(ABS(J2*K2-L2)<=0.01,ABS(L2-M2-N2)<=0.01,L2>0),"OK","Check")`

### Step 7: Make it a Table and add calculated columns
Select the data > Ctrl+T, name the table `SalesData`. Add these columns (the workbook uses plain cell
references; inside a Table you could use structured references such as `[@Sales]`):

| Column | Formula (row 2) | Purpose |
|---|---|---|
| Year | `=YEAR(B2)` | Year filter, yearly trend |
| Month No | `=MONTH(B2)` | Seasonality |
| Month | `=TEXT(B2,"yyyy-mm")` | Month grouping in PivotTables |
| Profit Margin % | `=IF(L2=0,0,N2/L2)` | Profitability |
| Customer Segment | `=IF(SUMIFS(d_Sales,d_Cust,C2)>=seg_High,"High Value",IF(SUMIFS(d_Sales,d_Cust,C2)>=seg_Mid,"Mid Value","Low Value"))` | Segment analysis (lifetime sales per customer) |
| Validation | formula in Step 6 | Data-quality check |
| First Order Flag | `=IF(COUNTIF($C$2:C2,C2)=1,1,0)` | Counts each customer once |
| Customer Orders | `=COUNTIF(d_Cust,C2)` | Repeat-customer analysis |

The segment thresholds are inputs on `Pivot_Analysis` (cells C14 and C15): High Value at or above about the 80th percentile of customer lifetime sales, Mid Value at or above the 40th.

### Step 8: Name the ranges
Formulas > Name Manager. Each name points at one column of `Cleaned_Data`, from row 2 to row 5000 so new rows are included automatically:

`d_Sales` = `Cleaned_Data!$L$2:$L$5000`, `d_Profit`, `d_Qty`, `d_Region`, `d_Category`, `d_Sub`, `d_Pay`, `d_Year`, `d_MonthNo`, `d_YM` (the Month text column), `d_Product`, `d_Gender`, `d_Segment`, `d_Cust`, `d_First`, `d_CustOrders`, and so on.

Names make formulas readable: `=SUMIFS(d_Sales,d_Region,"West")`.

---

## Part 2 - The filter system

The four dropdowns are on `Dashboard` (B5, F5, J5, N5, named `sel_Region`, `sel_Category`, `sel_Year`, `sel_Pay`).
Create each with Data > Data Validation > List (source `All,Central,East,North,South,West`, and so on).

Each selection is converted into a SUMIFS criterion on `Pivot_Analysis` (D6:D9):

| Filter | Formula | Meaning |
|---|---|---|
| Text filters | `=IF(sel_Region="All","*",sel_Region)` | `*` matches any text, so "All" keeps every row |
| Year | `=IF(sel_Year="All",">0","="&sel_Year)` | `>0` matches every year |

These cells are named `crit_Region`, `crit_Category`, `crit_Year`, `crit_Pay`. Every filtered formula then repeats the same four criteria:

`=SUMIFS(d_Sales, d_Category,$B20, d_Region,crit_Region, d_Category,crit_Category, d_Year,crit_Year, d_Pay,crit_Pay)`

The same range (`d_Category`) is allowed twice in SUMIFS, so the table row and the dropdown both apply.

---

## Part 3 - Analysis with formulas (sheet `Pivot_Analysis`)

| Block | Formulas | Answers |
|---|---|---|
| C. Monthly sales by year | `=IF(OR(sel_Year="All",sel_Year=D$19),SUMIFS(d_Sales,d_MonthNo,$C20,d_Year,D$19,d_Region,crit_Region,d_Category,crit_Category,d_Pay,crit_Pay),NA())` | Seasonality and year-on-year comparison. `NA()` hides a year from the line chart |
| D. Monthly detail | `SUMIFS` for sales, profit, quantity; `COUNTIFS` for orders; `=IFERROR(C/E,0)` for average order value | Monthly trend (24 months) |
| E. Yearly summary | same, keyed on Year; growth `=IFERROR(C21/C20-1,"")` | Yearly trend |
| F, G. Category, Region | `SUMIFS`, `COUNTIFS`, margin `=IFERROR(D/C,0)`, share `=IFERROR(C21/SUM(C$20:C$27),0)`, average quantity per order | Category and regional profitability |
| H, I. Payment mode, Gender | `SUMIFS`, `COUNTIFS`, share | Payment and gender mix |
| J. Customer segment | same, keyed on segment | Segment contribution |
| K. Sub-category | `SUMIFS` by `d_Sub` | Sub-category sales and margin |
| L. Customer patterns | `=SUMIFS(d_First,d_Segment,B)` customers per segment; orders per customer; repeat customers `=SUMIFS(d_First,d_CustOrders,">1")` | Purchasing patterns |
| M. Product performance | `SUMIFS` by `d_Product`; helper keys `=D+ROW()/1000000000` | Ranking inputs |
| N. Rankings | see below | Top 10 and low-margin products |

### Ranking without dynamic arrays
Ties would break `MATCH`, so each product gets a tiny unique tie-breaker (`+ROW()/1000000000`). Then:

```
Product name : =INDEX(ProductNames, MATCH(LARGE(SalesKey, rank), SalesKey, 0))
Sales        : =INDEX(Sales,        MATCH(LARGE(SalesKey, rank), SalesKey, 0))
```

The lowest-margin table uses `SMALL`, and the margin key is blank (`""`) for products with no sales, which `SMALL` ignores.
`IFERROR` and an `IF(...>0)` test leave blank rows when fewer than 10 products match the filters.

---

## Part 4 - PivotTables

Pivot tables answer the same questions without formulas (they show the full dataset and ignore the dropdowns).

1. Click inside `Cleaned_Data` > Insert > PivotTable > From Table/Range (`SalesData`) > existing worksheet `Pivot_Analysis`.
2. Drag **Category** to Rows, then **Sales** and **Profit** to Values (both Sum). Rename the value fields `Sales (₹)` and `Profit (₹)`; set Number Format to `#,##0`.
3. Repeat for Region, Payment Mode, Month (use the yyyy-mm column for a monthly trend) and Product Name.
4. Top 10 products: in the Product Name pivot, click the Row Labels drop-down > Value Filters > Top 10 > by `Sales (₹)`.
5. Refresh after data changes: Data > Refresh All.

The workbook contains five of these (PT_Category, PT_Region, PT_Payment, PT_Month, PT_Product). For slicers and PivotCharts see the README.

---

## Part 5 - Build the dashboard

1. **Layout.** Hide gridlines. Column A and T are narrow margins; columns B-S have equal width (10.7). Rows 1-2 hold a navy title bar.
2. **Filters.** Four merged yellow cells with Data Validation lists (Part 2).
3. **KPI cards.** Each card is two merged cells (label and value) with a coloured top border:

| KPI | Formula |
|---|---|
| Total Revenue (B10) | `=SUMIFS(d_Sales,d_Region,crit_Region,d_Category,crit_Category,d_Year,crit_Year,d_Pay,crit_Pay)` |
| Total Profit (E10) | same with `d_Profit` |
| Total Orders (H10) | `=COUNTIFS(d_Region,crit_Region,d_Category,crit_Category,d_Year,crit_Year,d_Pay,crit_Pay)` |
| Quantity Sold (K10) | same as revenue with `d_Qty` |
| Average Order Value (N10) | `=IFERROR(B10/H10,0)` |
| Profit Margin (Q10) | `=IFERROR(E10/B10,0)` |

   Orders are counted as rows because each row is one order line (one product per Order ID).
4. **Charts.** Insert each chart from the matching `Pivot_Analysis` block:

| Chart | Type | Source block |
|---|---|---|
| Monthly Sales Trend | Line, 2 series (one per year) | C |
| Sales by Category | Horizontal bar | F |
| Profit by Region | Column | G |
| Sales by Payment Mode | Doughnut | H |
| Top 10 Products by Revenue | Horizontal bar | N1 |
| Sales by Customer Gender | Pie | I |

   For horizontal bars, tick "Categories in reverse order" so the largest bar is on top.
5. **Status line.** `="Showing: Region = "&sel_Region&" | Category = "&sel_Category&" | Year = "&sel_Year&" | Payment = "&sel_Pay&IF(H10=0," - no orders match these filters","")`
6. **Print setup.** Landscape, fit to one page.

---

## Part 6 - Insights

`Business_Insights` lists 12 findings. Each one has a text finding, a supporting metric in a live formula
(for example `=SUMIFS(d_Profit,d_Category,"Staples & Grains")/SUMIFS(d_Sales,d_Category,"Staples & Grains")`)
and a recommendation. Themes: top products, most profitable category, revenue versus margin,
best and weakest regions, seasonality, year-on-year growth, payment preferences, low-margin products,
customer value concentration, repeat purchasing and basket size.

Method: rank with the Part 3 tables, compare share of sales with share of profit, then ask what a store manager could do about the gap.
Insights use the full dataset, so they do not change when you move the dropdowns.

## Part 7 - Check your work

Live checks at the bottom of `Business_Insights`:
- Records: `=COUNTA(Cleaned_Data!A2:A5000)` should be 1,036
- Duplicate Order IDs, blank cells and rows marked "Check" should all be 0
- `=ROUND(SUM(d_Sales)-SUMPRODUCT(d_Qty,d_Price),2)` and `=ROUND(SUM(d_Sales)-SUM(d_Cost)-SUM(d_Profit),2)` should be 0
- With all filters on "All", the dashboard revenue should equal `=SUM(Cleaned_Data!L:L)`
