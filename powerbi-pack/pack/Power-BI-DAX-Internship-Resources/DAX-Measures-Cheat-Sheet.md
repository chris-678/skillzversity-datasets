# DAX Measures Cheat-Sheet

```
DAX Measures Cheat-Sheet - Power BI DAX & Projects Internship
==============================================================
Model first: FactOrders[OrderDate] -> DimCalendar[Date] (mark DimCalendar as date
table), CustomerID -> DimCustomers, ProductID -> DimProducts. Hide key columns.

BASIC AGGREGATES
Total Sales   = SUM(FactOrders[Sales])
Total Profit  = SUM(FactOrders[Profit])
Total Orders  = COUNTROWS(FactOrders)
Total Qty     = SUM(FactOrders[Quantity])
Avg Order     = AVERAGE(FactOrders[Sales])        -- or DIVIDE([Total Sales],[Total Orders])
Customers     = DISTINCTCOUNT(FactOrders[CustomerID])
Profit Margin = DIVIDE([Total Profit],[Total Sales])

CALCULATED COLUMNS vs MEASURES: columns compute row-by-row and are stored;
measures compute in filter context. Prefer measures for anything you aggregate.
Line Profit (column) = FactOrders[Sales] - FactOrders[Cost]

LOGICAL
IF([Profit Margin] > 0.2, "High", "Review")
SWITCH(TRUE(), [Total Sales] > 100000, "Large", [Total Sales] > 50000, "Medium", "Small")
IFERROR(DIVIDE([Total Profit],[Total Sales]), 0)
AND / OR:  IF(AND([Total Sales]>0,[Total Profit]>0),"Healthy","Check")

DATE FUNCTIONS (calculated columns on DimCalendar or FactOrders)
Year = YEAR(FactOrders[OrderDate])      Month = MONTH(...)   Day = DAY(...)
Quarter = "Q" & INT((MONTH(FactOrders[OrderDate])-1)/3)+1
Ship Days = DATEDIFF(FactOrders[OrderDate], FactOrders[ShipDate], DAY)
EDATE(date, months)  EOMONTH(date, 0)  TODAY()  NOW()  WEEKDAY(date,2)

CALCULATE - change the filter context
Sales 2024        = CALCULATE([Total Sales], DimCalendar[Year] = 2024)
Sales Q1          = CALCULATE([Total Sales], DimCalendar[QuarterLabel] = "Q1")
Sales Not Q1      = CALCULATE([Total Sales], DimCalendar[QuarterLabel] <> "Q1")
Orders Consumer   = CALCULATE([Total Orders], DimCustomers[Segment] = "Consumer")
Share of Total    = DIVIDE([Total Sales], CALCULATE([Total Sales], ALL(DimProducts)))
ALL removes filters; ALLEXCEPT keeps named ones; KEEPFILTERS intersects instead
of replacing. FILTER(table, condition) for row-by-row conditions.

TIME INTELLIGENCE (needs a marked date table, contiguous dates)
Sales MTD = TOTALMTD([Total Sales], DimCalendar[Date])
Sales QTD = TOTALQTD([Total Sales], DimCalendar[Date])
Sales YTD = TOTALYTD([Total Sales], DimCalendar[Date])
Sales LY  = CALCULATE([Total Sales], SAMEPERIODLASTYEAR(DimCalendar[Date]))
YoY %     = DIVIDE([Total Sales] - [Sales LY], [Sales LY])
Between   = CALCULATE([Total Sales], DATESBETWEEN(DimCalendar[Date], DATE(2024,6,1), DATE(2024,8,31)))
Rolling 3M= CALCULATE([Total Sales], DATESINPERIOD(DimCalendar[Date], MAX(DimCalendar[Date]), -3, MONTH))
DATEADD(DimCalendar[Date], -1, YEAR) shifts any period back a year.

ITERATORS
Revenue Check = SUMX(FactOrders, FactOrders[Quantity] * FactOrders[UnitPrice] * (1 - FactOrders[Discount]))
Top Customer Sales = MAXX(VALUES(DimCustomers[CustomerName]), [Total Sales])
Rank = RANKX(ALL(DimCustomers[CustomerName]), [Total Sales])

TEXT / CLEANING (Power Query first, DAX when needed)
Full Name = DimCustomers[CustomerName]  |  UPPER / LOWER / PROPER / TRIM / LEN
Email Domain = RIGHT([Email], LEN([Email]) - FIND("@", [Email]))
```
