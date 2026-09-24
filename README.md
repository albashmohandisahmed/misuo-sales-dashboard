# 📊 Misuo Sales & Delivery Performance Dashboard

![Excel](https://img.shields.io/badge/Excel-107C41?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Power Query](https://img.shields.io/badge/Power_Query-ETL-green?style=for-the-badge)
![Pivot Tables](https://img.shields.io/badge/Pivot_Tables-Data_Analysis-blue?style=for-the-badge)
![Author](https://img.shields.io/badge/Author-Ahmed_Mohamed-cyan?style=for-the-badge)
![License](https://img.shields.io/badge/License-MIT-purple?style=for-the-badge)

---

## 📌 Executive Summary

The **Misuo Sales & Delivery Performance Dashboard** is an advanced business analytics workbook created entirely in **Microsoft Excel** using **Power Query**, **Pivot Tables**, and **Dynamic Excel Formulas**. 

Designed to track order execution and customer fulfillment, this solution processes sales orders, pricing structures, delivery status logs, customer segments, and regional trends. The analysis highlights **$1,100,228 in Total Revenue**, **109 Total Completed Orders**, an **Average Selling Price (ASP) of $10,478**, and a **69.72% On-Time Delivery Rate**.

---

## 🖼️ Visual Preview & Media Assets

### 📊 Interactive Excel Dashboard Snapshot
![Misuo Sales Dashboard](dashboard.png)

---

## 🎯 Business Problem & Core Analytics Goals

Logistics and sales teams needed a lightweight, accessible tool to answer critical operational questions:
1. **Sales Performance**: What is the overall revenue generation and average order value across product lines?
2. **Delivery Reliability**: What percentage of orders are delivered on time vs. delayed, and which regions experience logistics bottlenecks?
3. **Customer Segmentation**: How does order volume split between retail consumers and commercial enterprise clients?

---

## 🏗️ Excel Power Query Data Pipeline

Data was ingested and cleansed via **Power Query (M Script)** before feeding into Excel Pivot Models:

```
┌─────────────────────┐      ┌──────────────────────┐      ┌─────────────────────┐
│  Raw Order Excel    ├─────►│  Power Query (ETL)   ├─────►│ Pivot Tables & DAX  │
│  Data File          │      │  Clean & Transform   │      │ Dynamic Charts      │
└─────────────────────┘      └──────────────────────┘      └─────────────────────┘
```

### Applied Power Query Steps:
- Cleansed missing value headers and standardized date formats.
- Created calculated custom columns for Order Duration (`Delivery Date - Order Date`).
- Classified delivery SLA compliance (`On-Time` if duration <= threshold else `Delayed`).

---

## 📐 Key Excel Formulas & Measures

```excel
' 1. Total Revenue
=SUM(Table_Sales[Sales_Amount])

' 2. Total Orders
=COUNTA(Table_Sales[Order_ID])

' 3. Average Selling Price (ASP)
=AVERAGE(Table_Sales[Unit_Price])

' 4. On-Time Delivery Rate %
=COUNTIF(Table_Sales[Delivery_Status], "On Time") / COUNTA(Table_Sales[Delivery_Status])

' 5. Dynamic Slicer Metric KPI
=GETPIVOTDATA("Sales_Amount", $A$3, "Region", "Central")
```

---

## 📈 Dashboard Layout & Visual Key Features

1. **KPI Executive Summary Block**:
   - Total Sales Revenue: **$1,100,228**
   - Total Orders: **109 Orders**
   - Average Selling Price: **$10,478**
   - On-Time Delivery %: **69.72%**

2. **Regional & Product Analytics**:
   - Bar charts comparing revenue generation across key sales territories.
   - Breakdown of top-performing products by unit volume and gross revenue.

3. **Logistics & Delivery SLA Monitor**:
   - Donut chart depicting On-Time vs. Delayed order fulfillment.
   - Regional delivery delay tracking chart.

---

## 💡 Operational Recommendations

- **Logistics SLA Improvement**: Address regional courier delays in lagging territories to improve the 69.72% on-time delivery rate to > 85%.
- **Price Point Optimization**: Capitalize on products sold near the $10,478 ASP threshold through targeted bundle promotions.
- **Enterprise Expansion**: Focus direct sales outreach on high-volume commercial client accounts.

---

## 🛠️ How to Open & Explore

1. Clone this repository:
   ```bash
   git clone https://github.com/albashmohandisahmed/misuo-sales-dashboard.git
   ```
2. Open `dashboard.png` to preview the Excel dashboard layout.

---

## 👨‍💻 Author & Contact

**Ahmed Mohamed Abd El Hamid**  
*Data Analyst | Business Intelligence Analyst*  
📍 Cairo, Egypt  
📧 **Email**: [albashmohandisahmed@gmail.com](mailto:albashmohandisahmed@gmail.com)  
🔗 **LinkedIn**: [linkedin.com/in/ahmed-mohamed-abd-el-hamid-ali](https://linkedin.com/in/ahmed-mohamed-abd-el-hamid-ali)  
🐙 **GitHub**: [github.com/albashmohandisahmed](https://github.com/albashmohandisahmed)
