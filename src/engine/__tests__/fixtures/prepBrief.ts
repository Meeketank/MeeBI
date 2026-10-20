// The data preparation brief of the Global Superstore exercise, as it is pasted into the app.

export const SUPERSTORE_BRIEF = `Complete these steps in Power Query and the Data view before building any visual, and mention them in your report.

Load Sheet1 and rename the query to Orders. Check the data types: the three dates = Date; Sales, Discount, Profit and Shipping Cost = Decimal Number; Quantity = Whole Number.

Remove the Postal Code column (blank for about 80% of rows, and some codes have leading zeros). Set Row ID to Don't summarize.

Trim the Product Name column (Transform → Format → Trim): three product names end with an extra space.

Order ID is not unique to one order: the same ID is reused for different customers. Count orders as distinct Order ID + Customer ID (measure below), not DISTINCTCOUNT of Order ID.

Product ID maps to more than one product name, so use Product Name for product analysis.

Region names repeat across markets (Central, North and South exist in EU, LATAM and US). Always use the Market → Region hierarchy, never Region on its own.

Orders run from Jan 2022 to Dec 2025; some ship and delivery dates fall in Jan 2026. Build the Calendar on the order dates and relate it to Order Date.

Create the base measures and Calendar table below; build all other measures on top of them.

Total Sales = SUM ( Orders[Sales] )

Total Profit = SUM ( Orders[Profit] )

Profit Margin % = DIVIDE ( [Total Profit], [Total Sales] )

Order Count = COUNTROWS ( SUMMARIZE ( Orders, Orders[Order ID], Orders[Customer ID] ) )

Calendar = ADDCOLUMNS ( CALENDAR ( DATE ( 2022, 1, 1 ), DATE ( 2025, 12, 31 ) ),

    "Year", YEAR ( [Date] ), "Month No", MONTH ( [Date] ), "Month", FORMAT ( [Date],

        "MMM" ) )

    // mark as date table; relate Calendar[Date] to Orders[Order Date]; sort Month by

        Month No`;
