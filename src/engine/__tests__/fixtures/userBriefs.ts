// Briefs pasted into Ask exactly as a user sent them: the column notes and data preparation of the
// Global Superstore exercise, its page-by-page visual spec with the required DAX, and an HR
// case study of business questions.

export const COLUMN_AND_PREP_BRIEF = `Each row is one order line: one product on one customer order.
•\tRow ID: Running row number (not a business value; never sum it).
•\tOrder ID: Order reference, e.g. CA-2024-123456. The same Order ID can appear for different customers in different markets.
•\tOrder Date / Ship Date / Delivery Date: Date the order was placed / shipped / delivered to the customer.
•\tShip Mode: Delivery service chosen: Same Day, First Class, Second Class or Standard Class.
•\tCustomer ID / Customer Name: Customer code / name.
•\tSegment: Customer type: Consumer, Corporate or Home Office.
•\tCity, State, Country: Delivery location.
•\tPostal Code: Postal code (filled only for United States orders).
•\tMarket: Sales market: APAC, EU, US, LATAM, EMEA, Africa or Canada.
•\tRegion: Region within the market (e.g. Central, South, Oceania). The same region name can appear in more than one market.
•\tProduct ID / Product Name: Product code / product description.
•\tCategory / Sub-Category: Furniture, Office Supplies or Technology / 17 sub-categories such as Tables, Phones, Binders.
•\tSales: Sales value of the order line after discount.
•\tQuantity: Units sold on the order line.
•\tDiscount: Discount given, as a decimal (0.2 = 20%).
•\tProfit: Profit on the order line (negative = loss).
•\tShipping Cost: Cost of shipping the order line.
•\tOrder Priority: Critical, High, Medium or Low.

Data Preparation (mandatory, before building visuals)
Complete these steps in Power Query and the Data view before building any visual, and mention them in your report.
1.\tLoad Sheet1 and rename the query to Orders. Check the data types: the three dates = Date; Sales, Discount, Profit and Shipping Cost = Decimal Number; Quantity = Whole Number.
2.\tRemove the Postal Code column (blank for about 80% of rows, and some codes have leading zeros). Set Row ID to Don't summarize.
3.\tTrim the Product Name column (Transform → Format → Trim): three product names end with an extra space.
4.\tOrder ID is not unique to one order: the same ID is reused for different customers. Count orders as distinct Order ID + Customer ID (measure below), not DISTINCTCOUNT of Order ID.
5.\tProduct ID maps to more than one product name, so use Product Name for product analysis.
6.\tRegion names repeat across markets (Central, North and South exist in EU, LATAM and US). Always use the Market → Region hierarchy, never Region on its own.
7.\tOrders run from Jan 2022 to Dec 2025; some ship and delivery dates fall in Jan 2026. Build the Calendar on the order dates and relate it to Order Date.
8.\tCreate the base measures and Calendar table below; build all other measures on top of them.

Total Sales = SUM ( Orders[Sales] )
Total Profit = SUM ( Orders[Profit] )
Profit Margin % = DIVIDE ( [Total Profit], [Total Sales] )
Order Count = COUNTROWS ( SUMMARIZE ( Orders, Orders[Order ID], Orders[Customer ID] ) )
Calendar = ADDCOLUMNS ( CALENDAR ( DATE ( 2022, 1, 1 ), DATE ( 2025, 12, 31 ) ),
    "Year", YEAR ( [Date] ), "Month No", MONTH ( [Date] ), "Month", FORMAT ( [Date],
        "MMM" ) )
    // mark as date table; relate Calendar[Date] to Orders[Order Date]; sort Month by
        Month No
`;

export const PAGES_AND_DAX_BRIEF = `Page 1 — Executive Performance Overview
•\tKPI Cards: Total Sales, Total Profit, Profit Margin %, Order Count, Sales YoY %
•\tFilled Map: Total Profit by Country (diverging colours: red = loss, green = profit)
•\tLine and Clustered Column: Total Sales (columns) and Profit Margin % (line) by Calendar Year
•\tSlicers: Calendar Year, Market, Segment, Category
Page 2 — Profitability & Discount Analysis
•\tMatrix heatmap: Market → Region (rows) × Category (columns) showing Profit Margin %
•\tScatter Plot: Profit Margin % (Y) vs Avg Discount (X), Size = Total Sales, Legend = Category, Details = Sub-Category
•\tColumn: Total Profit by Discount Band
•\tBar: Bottom 10 products by Total Profit (Top N filter)
Page 3 — Delivery Performance Drilldown
•\tClustered Column: Avg Days to Ship and Avg Days to Deliver by Ship Mode
•\tTable: Market, Ship Mode, Avg Days to Deliver, % Late Deliveries, Shipping Cost % of Sales (conditional formatting on % Late Deliveries)
•\tDrillthrough page on Country showing its sales, profit, discount and delivery KPIs
Required DAX
Build these on top of the base measures in the Data Preparation section.
Avg Order Value = DIVIDE ( [Total Sales], [Order Count] )
Sales LY = CALCULATE ( [Total Sales], SAMEPERIODLASTYEAR ( 'Calendar'[Date] ) )
Sales YoY % = DIVIDE ( [Total Sales] - [Sales LY], [Sales LY] )
Profit LY = CALCULATE ( [Total Profit], SAMEPERIODLASTYEAR ( 'Calendar'[Date] ) )
Profit YoY % = DIVIDE ( [Total Profit] - [Profit LY], [Profit LY] )
% of Global Sales = DIVIDE ( [Total Sales],
    CALCULATE ( [Total Sales], REMOVEFILTERS ( Orders[Market], Orders[Region],
        Orders[Country] ) ) )
Avg Discount = AVERAGE ( Orders[Discount] )
Loss-Making Sales % = DIVIDE ( CALCULATE ( [Total Sales], Orders[Profit] < 0 ),
    [Total Sales] )
Product Profit Rank = RANKX ( ALL ( Orders[Product Name] ), [Total Profit], ,
    ASC )   // 1 = biggest loss
Discount Band (calculated column) = SWITCH ( TRUE (),
    Orders[Discount] = 0, "No discount",
    Orders[Discount] <= 0.2, "1-20%",
    Orders[Discount] <= 0.4, "21-40%",
    "Over 40%" )
Days to Ship (calculated column) = DATEDIFF ( Orders[Order Date], Orders[Ship Date],
    DAY )
Days to Deliver (calculated column) = DATEDIFF ( Orders[Order Date],
    Orders[Delivery Date], DAY )
Target Days (calculated column) = SWITCH ( Orders[Ship Mode],
    "Same Day", 1, "First Class", 5, "Second Class", 9, "Standard Class", 15 )
Late Delivery (calculated column) = IF ( Orders[Days to Deliver] > Orders[Target Days],
    1, 0 )
Avg Days to Ship = AVERAGE ( Orders[Days to Ship] )
Avg Days to Deliver = AVERAGE ( Orders[Days to Deliver] )
% Late Deliveries = DIVIDE ( SUM ( Orders[Late Delivery] ), COUNTROWS ( Orders ) )
Shipping Cost % of Sales = DIVIDE ( SUM ( Orders[Shipping Cost] ), [Total Sales] )
`;

export const HR_CASE_BRIEF = `1. Employee Attrition Risk Modeling
•\tVisualise attrition counts and rate by year (derived from Dateofjoining/Dateofliving) — at least 5 years if the date range allows.
•\tSegment attrition by department, job role, tenure, performance rating, and salary slab.
•\tIdentify attrition risk segments: combinations of variables (e.g., low tenure + overtime + low satisfaction) associated with historically higher attrition.
•\tRecommend targeted interventions for each high-risk segment.
2. Employee Engagement & Productivity Index
•\tCreate a composite “Engagement Index” combining JobSatisfaction, EnvironmentSatisfaction, RelationshipSatisfaction, and WorkLifeBalance.
•\tCorrelate this index with current productivity measures (performance rating, overtime, stock option level).
•\tIdentify employees with high tenure but currently low engagement and performance (a “quiet quitting” proxy based on current values).
•\tRecommend strategies for early intervention.
3. Diversity, Inclusion & Pay Equity
•\tVisualise gender, education field, and marital status diversity by job level and department.
•\tCreate a pay equity heatmap comparing performance vs. salary across gender and job roles.
•\tTrack diversity composition across years (reconstructed from active headcount using Dateofjoining/Dateofliving), highlighting areas of stagnation.
•\tSuggest initiatives for inclusive growth and equitable compensation.
4. Performance, Career Progression & Compensation Alignment
•\tCompare performance ratings with salary hikes and stock option levels.
•\tVisualise the relationship between YearsSinceLastPromotion, Performance, and Compensation.
•\tIdentify departments/roles with the largest mismatch between performance and rewards.
•\tRecommend a data-driven career progression policy.
5. Training & Development ROI
•\tAnalyse the relationship between last year's training sessions (TrainingTimesLastYear) and current performance rating.
•\tBuild a department-level training summary dashboard linking training intensity, promotion recency, and current performance.
•\tIdentify employees with high training hours but currently below-average performance.
•\tPropose a training strategy aligned with the observed patterns.
6. What-If Scenario Calculator (Stretch Goal)
•\tBuild an interactive, assumption-driven calculator (e.g., “if attrition in Sales rises by 10%, what is the projected headcount and estimated cost impact?”) using current baseline figures and a clearly stated cost-per-departure assumption.
•\tShow the resulting impact on projected workforce composition.
•\tRecommend proactive HR policies based on the scenario, noting it is illustrative rather than a statistical forecast.
Deliverables
1. Interactive Dashboard
•\tMulti-layered dashboard with drill-downs, filters, and a labelled what-if calculator.
•\tUse at least 5 visualization types (heatmap, cohort/year-over-year view, scatter matrix, funnel, etc.).
•\tInclude a “What-If Calculator” section for HR scenarios, clearly marked as assumption-based.
2. Executive Visual Report 
•\tInclude before/after-by-year comparisons (using the reconstructed yearly headcount/attrition figures) and scenario illustrations.
•\tUse visuals that connect insights to business outcomes; where a cost figure is shown (e.g., cost of attrition), state the assumption used to calculate it, since no cost field exists in the data.
•\tProvide data-backed HR policies and recommendations.
Step 1: Data Preparation
•\tCheck for missing values, duplicates, and outliers (e.g., attrition dates missing for active employees).
•\tCreate derived fields:
Tenure = Dateofliving − Dateofjoining (for attrited employees) / CurrentDate − Dateofjoining (for active employees).
Engagement Index = average of JobSatisfaction + EnvironmentSatisfaction + RelationshipSatisfaction + WorkLifeBalance.
Attrition Risk Flag = based on combinations of current values (e.g., Tenure < 2 years, OverTime = Yes, low JobSatisfaction).
Salary Band = categorize MonthlyIncome into slabs (already partially given as SalarySlab).
`;
