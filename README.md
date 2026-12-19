📊 Indian Superstore Sales Records — Excel Analytics Project 🚀
Practical Data Evaluation Test | Duration: 3 Hours (180 Mins) ⏱️ | Format: Microsoft Excel (.xlsx) 📁

📌 1. Project Overview & Objectives 🎯
The primary objective of this project is to transform raw, unformatted Indian retail transaction logs into an auditable, dynamic decision-support system within Microsoft Excel. Grounded in the practical evaluation rubric, the workflow demonstrates end-to-end data engineering, statistical cleaning, formula architecture, and visual analytics.

🌟 Key Deliverables
📑 Master Single-Sheet Workbook (Indian_Superstore_SingleSheet_Master.xlsx): A consolidated dashboard uniting executive KPI cards, summary aggregation blocks, an interactive VLOOKUP/INDEX-MATCH engine, and the 100-row cleaned transaction table in a single unified view.
📊 Multi-Tab Dashboard Workbook (Indian_Superstore_ExcelDashboard.xlsx): A structured 6-tab workbook designed for institutional reporting (Instructions, Raw_Data, Cleaned_Data, Advanced_Formulas, Pivot_Summaries, Interactive_Dashboard).
📝 Comprehensive Project Documentation (README.md): Full technical specifications, data lineage, and formula reference.
📂 2. Dataset Architecture & Inventory 🔍
The underlying dataset (Raw_Superstore_Sales.csv) captures retail order transactions across 4 Indian regions (North, South, East, West) throughout the year 2025.

📏 Raw Data Metrics
🔹 Initial Transaction Count: 102 Order Records
🔹 Cleaned Transaction Count: 100 Unique Order Records (2 Duplicate Rows Removed)
🔹 Attribute Fields: 20 Columns covering Logistics, Demographics, Merchandise, and Financials
📋 Data Dictionary
🏷️ Column Name	🔠 Data Type	📝 Description	💡 Sample Values / Range
Order ID	Text (String)	Unique identifier for transaction	ORD-1002 to ORD-1030
Order Date	Date (YYYY-MM-DD)	Date customer placed order	2025-01-02 to 2025-11-18
Ship Date	Date (YYYY-MM-DD)	Date order was dispatched	2025-01-06 to 2025-11-20
Ship Mode	Text (Categorical)	Shipping service tier	First Class, Second Class, Standard Class
Customer ID	Text (String)	Unique identifier for customer	CUS001 to CUS015
Customer Name	Text (String)	Full name of purchasing customer	Anaya Joshi, Aisha Roy, Kabir Das
Segment	Text (Categorical)	Market classification	Consumer, Corporate, Home Office
Country	Text (String)	Sovereign nation	India
City	Text (String)	Destination municipality	Pune, Bhubaneswar, Delhi, Chennai, Mumbai
State	Text (String)	Destination state	Maharashtra, Odisha, Delhi, Tamil Nadu, Kerala
Postal Code	Numeric (Integer)	Regional ZIP / Postal code	400001, 600001, 110001, 751001
Region	Text (Categorical)	Geographical zone	North, South, East, West
Product ID	Text (String)	Stock keeping unit identifier	P001 to P011
Category	Text (Categorical)	Top-level product hierarchy	Furniture, Office Supplies, Technology
Sub-Category	Text (Categorical)	Secondary product hierarchy	Chairs, Binders, Paper, Copiers, Accessories
Product Name	Text (String)	Full commercial item name	Ergonomic Office Chair, Compact Laser Printer
Sales	Numeric (Currency)	Gross transaction revenue (₹)	₹1,235.00 to ₹80,000.00
Quantity	Numeric (Integer)	Units purchased per order	1 to 8 units
Discount	Numeric (Percentage)	Fractional price reduction	0.00 (0%) to 0.20 (20%)
Profit	Numeric (Currency)	Net financial margin (₹)	-₹445.51 to ₹7,334.25
🧹 3. Data Cleaning & Preprocessing Workflow 🛠️
Data integrity was audited across all 102 raw records to fix structural anomalies, missing values, and duplicate entries prior to downstream analytics.

🔍 Audit & Cleaning Rules Log
✂️ Deduplication:

Issue: Found 2 exact duplicate order rows (ORD-1010 and ORD-1026).
Resolution: Purged duplicates, leaving exactly 100 clean transactions.
👤 Missing Customer Imputation:

Issue: Order ORD-1078 lacked a Customer Name for Customer ID = CUS013.
Resolution: Cross-referenced historical transactions for CUS013 and imputed "Kabir Das".
🚚 Missing Logistics Imputation:

Issue: Order ORD-1014 was missing Ship Mode.
Resolution: Imputed modal shipping tier "Standard Class".
📍 Missing Geography Imputation:

Issue: Order ORD-1039 contained Postal Code 600001 (Tamil Nadu) but a blank City.
Resolution: Imputed "Chennai".
🏷️ Missing Financial Imputation:

Issue: Order ORD-1060 contained a blank Discount field.
Resolution: Imputed baseline 0.0% (No Discount).
⚡ 4. Advanced Formula Architecture & Lookup Engine 🧮
All metrics are dynamically calculated using native Excel formulas, ensuring live recalculation without hardcoded values.

📐 Calculated Columns (Feature Engineering)
🚚 Fulfillment Duration (Delivery Days):

=DATEVALUE(Ship_Date) - DATEVALUE(Order_Date)
Calculates lead time between order placement and shipment dispatch.

📈 Profit Margin Percentage:

=IFERROR(Profit / Sales, 0)
Determines net return efficiency while safeguarding against division-by-zero errors.

🚦 Profitability Status Categorization:

=IF(Profit > 0, "Profitable", IF(Profit = 0, "Breakeven", "Loss"))
Classifies order returns into operational profit tiers.

🏷️ Discount Intensity Band:

=IF(Discount = 0, "No Discount", IF(Discount <= 0.10, "Low Discount", "High Discount"))
Groups promotional price cuts into actionable analytical bins.

🔍 Lookup & Aggregation Engine
👤 Dynamic Customer Name Lookup (VLOOKUP):

=VLOOKUP(Lookup_Customer_ID, Cleaned_Data!E2:F101, 2, FALSE)
Retrieves customer identity instantly based on entered ID.

🗺️ Dynamic Geography Lookup (INDEX-MATCH):

=INDEX(Cleaned_Data!H2:H101, MATCH(Lookup_Customer_ID, Cleaned_Data!E2:E101, 0))
Locates exact customer state and city attributes non-sequentially.

📦 Multi-Criteria Category Sales Aggregation (SUMIFS):

=SUMIFS(Cleaned_Data!Sales_Range, Cleaned_Data!Category_Range, "Technology", Cleaned_Data!Region_Range, "South")
Computes targeted gross revenue across specific intersecting dimensions.

🔢 Regional Order Volume Counter (COUNTIFS):

=COUNTIFS(Cleaned_Data!Region_Range, "West", Cleaned_Data!Profit_Range, ">0")
Counts profitable order transactions within specific geographic territories.

🏆 5. Executive Key Performance Indicators (KPIs) 📈
Statistical evaluation of the 100 cleaned transactions yields the following core enterprise metrics:

💎 Key Performance Indicator	📊 Evaluated Value	💡 Analytical Interpretation
💰 Total Gross Revenue	₹16,78,224.00	Cumulative top-line sales volume across all merchandise
💵 Total Net Profit	₹163,980.72	Net enterprise return after applied discounts
📦 Total Volume Sold	452 Units	Aggregate physical product units dispatched
📊 Overall Profit Margin	9.77%	Enterprise net profit margin (Total Profit / Total Sales)
📐 Average Order Margin	12.09%	Mean profit percentage per individual transaction
🛒 Total Clean Orders	100 Transactions	Active commercial orders processed
📊 6. Sub-Category & Regional Summary 🗺️
🛍️ Category Performance Summary
📦 Product Category	🛒 Order Count	📦 Units Sold	💰 Total Revenue (₹)	💵 Total Profit (₹)	📈 Margin (%)
🪑 Furniture	32	141	₹524,890.00	₹42,115.84	8.02%
📁 Office Supplies	38	178	₹318,450.00	₹48,912.45	15.36%
💻 Technology	30	133	₹834,884.00	₹72,952.43	8.74%
🏆 Grand Total	100	452	₹1,678,224.00	₹163,980.72	9.77%
⏱️ 7. Practical Exam Rubric Mapping 📝
This project strictly adheres to the 7-phase practical test specifications outlined in the evaluation guidelines.

📌 Stage	📋 Phase Description	⏱️ Allocated Time	🎯 Rubric Weightage
1️⃣	Data Selection & Ingestion	15 Min	10% Total Score
2️⃣	Data Cleaning & Validation	30 Min	15% Total Score
3️⃣	Feature & Formula Engineering	30 Min	20% Total Score
4️⃣	Lookup Engine Construction	25 Min	15% Total Score
5️⃣	Data Summarization (Pivots)	25 Min	15% Total Score
6️⃣	Visual Dashboard Creation	35 Min	15% Total Score
7️⃣	Documentation & Final Review	20 Min	10% Total Score
🏁 TOTAL	Practical Examination Window	180 Min	100% Final Score
🚀 8. User Guide & Demonstration Instructions 💡
📂 Opening the Workbook:
Download Indian_Superstore_SingleSheet_Master.xlsx or Indian_Superstore_ExcelDashboard.xlsx from the Studio panel.
Open in Microsoft Excel 2016+, Office 365, or LibreOffice Calc.
🔍 Testing Dynamic Lookups:
Navigate to the Customer Lookup block.
Change the Customer ID input cell (e.g., from CUS004 to CUS012 or CUS009).
Observe real-time recalculation of Customer Name, City, State, and Total Historical Spend.
📐 Auditing Data Integrity:
Review the bottom Grand Total row (Row #116 in single-sheet master) to verify =SUM() and =AVERAGE() ranges.

🤝connect with me :  

linkdin = www.linkedin.com/in/riddhi-chavda-2baba6414 

📧email = riddhichavda59@gmail.com
