# 📊 Excel Functions for Sales Data Analysis

## 📌 Project Overview

This project focuses on analyzing sales data using important Excel functions to answer 12 real-world business questions.

The objective is to improve practical Excel skills by applying logical functions, conditional calculations, lookup functions, text functions and date functions to a sales dataset.

All 12 questions and their formula-based answers are organized within a single worksheet.

## 🎯 Project Objectives

- Practice important Excel formulas.
- Analyze sales performance using conditional calculations.
- Count and summarize sales records.
- Retrieve information using lookup functions.
- Extract useful information from dates.
- Answer business questions using Excel formulas.

## 🛠️ Tools Used

- Microsoft Excel
- Excel formulas and functions
- Sample Sales Dataset

## 📂 Dataset Structure

The sales dataset contains the following columns:

| Column | Description |
|---|---|
| Order_ID | Unique order number |
| Order_Date | Date of the order |
| Customer | Customer name |
| Region | Sales region |
| Product | Product name |
| Category | Product category |
| Quantity | Number of units sold |
| Sales | Total sales amount |

## 📝 12 Business Questions and Excel Functions

### 1. IF Function
**Question:** Identify whether each order is a High Sale or Low Sale.

Formula:
```excel
=IF(H2>=5000,"High Sale","Low Sale")
```

### 2. SUMIFS Function
**Question:** Calculate total sales for a particular region.

Formula:
```excel
=SUMIFS(H2:H1000,D2:D1000,"South")
```

### 3. COUNTIFS Function
**Question:** Count the number of orders from a particular region.

Formula:
```excel
=COUNTIFS(D2:D1000,"North")
```

### 4. SUMIFS Function
**Question:** Calculate total sales for a particular product category.

Formula:
```excel
=SUMIFS(H2:H1000,F2:F1000,"Electronics")
```

### 5. COUNTIFS Function
**Question:** Count orders with sales greater than ₹5,000.

Formula:
```excel
=COUNTIFS(H2:H1000,">5000")
```

### 6. INDEX-MATCH Function
**Question:** Find the sales amount for a specific Order ID.

Formula:
```excel
=INDEX(H2:H1000,MATCH("ORD1001",A2:A1000,0))
```

### 7. TEXT Function
**Question:** Display the order date in a readable month and year format.

Formula:
```excel
=TEXT(B2,"MMM YYYY")
```

### 8. YEAR Function
**Question:** Extract the year from each order date.

Formula:
```excel
=YEAR(B2)
```

### 9. MONTH Function
**Question:** Extract the month number from each order date.

Formula:
```excel
=MONTH(B2)
```

### 10. TODAY Function
**Question:** Calculate the number of days since an order was placed.

Formula:
```excel
=TODAY()-B2
```

### 11. EOMONTH Function
**Question:** Find the last date of the month for each order.

Formula:
```excel
=EOMONTH(B2,0)
```

### 12. SUMIFS Function
**Question:** Calculate total sales for a particular region and category together.

Formula:
```excel
=SUMIFS(H2:H1000,D2:D1000,"South",F2:F1000,"Electronics")
```

## 📈 Key Skills Practiced

- Logical functions: IF
- Conditional calculations: SUMIFS
- Conditional counting: COUNTIFS
- Lookup functions: INDEX and MATCH
- Text functions: TEXT
- Date functions: YEAR, MONTH, TODAY and EOMONTH
- Business data analysis
- Formula-based reporting

## 📊 Expected Outcome

After completing this project, you will be able to:

- Analyze sales performance by region.
- Identify high-value orders.
- Compare product category sales.
- Count orders based on business conditions.
- Retrieve specific order information.
- Extract and analyze date-related information.
- Answer business questions without manually calculating results.

## 📁 Repository Structure

```text
Excel-Functions-Sales-Analysis/
│
├── README.md
├── dataset/
│   └── sales_data.xlsx
├── screenshots/
│   └── sales_analysis.png
└── report/
    └── analysis_summary.md
```

## 🏁 Conclusion

This project demonstrates how Excel functions can turn raw sales data into useful business information.

By practicing these 12 questions, I developed practical skills in logical formulas, conditional calculations, lookup operations and date-based analysis.

**Key Takeaway:** Excel is more than a spreadsheet tool. It is a powerful tool for data analysis and business decision-making.

---

**Project Category:** Data Analytics | Microsoft Excel  
**Project Level:** Beginner to Intermediate  
**Status:** In Progress  
**Author:** Your Name
