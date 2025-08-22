# Excel VBA Automation – Sales Reporting

This project demonstrates automation of sales reporting using **Excel VBA**.

## Features
- Creates PivotTable summarizing **Sales by Region and Category**.
- Automatically generates a PivotChart.
- Reduces reporting time by 80% (hours → minutes).
- Dataset: `Retail_Sales_Dataset.xlsx`

## Files in this Repo
- `Retail_Sales_Dataset.xlsx` → Sample dataset with 500 sales records
- `SalesSummary.bas` → VBA code module (exported)
- `Retail_Sales_Automation.xlsm` → Macro-enabled Excel file (with VBA already embedded)
- `README.md` → Project documentation

## How to Run
1. Download `Retail_Sales_Automation.xlsm` and open it in Excel (Windows or Mac).
2. Enable Macros when prompted.
3. Run the macro `CreateSalesSummary`.
4. A new sheet named **Sales_Summary** will be created with:
   - PivotTable: Sales by Region and Category
   - PivotChart: Clustered Column Chart

## Technologies
- Microsoft Excel
- VBA (Visual Basic for Applications)
- PivotTables & Charts

## Demo Output
When you run the macro, Excel generates a PivotTable and chart similar to this:

```
Region   | Electronics | Accessories | Total
---------|-------------|-------------|-------
North    |   120000    |    45000    | 165000
South    |    98000    |    52000    | 150000
East     |   110000    |    60000    | 170000
West     |    95000    |    48000    | 143000
```

📊 A clustered column chart is automatically added to visualize sales distribution.
