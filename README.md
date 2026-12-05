
# 🏥 Shastho Care Hospital Dashboard

### Healthcare Performance and Patient Insights | 2024–2025

An interactive Excel dashboard developed to analyze hospital admissions, disease patterns, patient outcomes, healthcare performance, and financial indicators.



## 📌 Project Overview

This project focuses on analyzing hospital admission data from 2024 to 2025 to understand healthcare performance and patient-related trends across different regions and disease categories.

The dashboard combines healthcare indicators with financial performance metrics to provide an overview of hospital operations, patient admissions, disease distribution, case fatality rates, length of stay, revenue, costs, and profitability.

![Shastho Care Hospital Dashboard](hospital_dashboard.png)



## 🛠️ Tools & Technologies

- Microsoft Excel
- Power Pivot
- Data Analysis Expressions (DAX)
- Excel Data Model
- PivotTables and PivotCharts
- Excel Slicers
- Excel Macros



## 🎯 Project Objectives

- Analyze hospital admission patterns across different diseases and regions.
- Examine monthly admission trends.
- Evaluate case fatality rates across different age groups.
- Analyze average patient length of stay.
- Monitor hospital revenue, costs, and profitability.
- Present key healthcare and financial insights through an interactive dashboard.



## 🧮 Data Model & DAX Calculations

Used Power Pivot and DAX to create calculated measures for healthcare and financial performance analysis.

### Key DAX Measures

**1. Total Admissions**

```dax
Total Admissions =
DISTINCTCOUNT(Admissions[Admission ID])
```

Counts unique hospital admission records.

**2. Total Deaths**

```dax
Total Deaths =
CALCULATE(
    [Total Admissions],
    Admissions[Outcome] = "Died"
)
```

Calculates the number of admissions with a recorded outcome of death.

**3. Case Fatality Rate**

```dax
Case Fatality Rate =
[Total Deaths] / [Total Admissions]
```

Calculates the percentage of admissions resulting in death.

**4. Average Length of Stay**

```dax
Average Length of Stay =
AVERAGE(Admissions[Days Admitted])
```

Measures the average number of days patients stayed in the hospital.

**5. Total Revenue**

```dax
Total Revenue =
SUM(Admissions[Bill Amount])
```

Calculates total revenue from patient bills.

**6. Total Cost**

```dax
Total Cost =
SUMX(
    Admissions,
    Admissions[Days Admitted] *
    RELATED(Treatments[Unit Cost (Per Day)])
)
```

Calculates total treatment cost based on patient length of stay and the related treatment cost per day.

**7. Total Profit**

```dax
Total Profit =
[Revenue] - [Total Cost]
```

Calculates the difference between total revenue and total cost.

**8. Profit Percentage**

```dax
Profit Percentage =
[Profit] / [Revenue]
```

Calculates profitability as a percentage of revenue.



## 📊 Key Performance Indicators (KPIs)

The dashboard presents the following performance indicators:

| KPI | Result |
|:---|---:|
| Total Admissions | 3,479 |
| Total Deaths | 105 |
| Case Fatality Rate | 3% |
| Average Length of Stay | 5.6 days |
| Total Revenue | 91.8M |
| Total Cost | 66.6M |
| Total Profit | 25.1M |
| Profit Percentage | 27% |



## 📈 Dashboard Features & Analysis

### 1. Healthcare Overview

- Monitored total admissions and deaths.
- Evaluated overall case fatality rate.
- Analyzed average patient length of stay.

### 2. Disease-wise Admission Analysis

- Compared admission counts across different disease categories.
- Identified diseases contributing to the highest number of admissions.

### 3. Monthly Admission Trends

- Analyzed monthly admission patterns throughout 2024 and 2025.
- Identified changes in admission volume across months.

### 4. Case Fatality by Age Group

- Compared case fatality rates across different patient age groups.
- Identified age groups with higher case fatality rates.

### 5. Regional Revenue Analysis

- Compared revenue performance across hospital regions.
- Identified the highest revenue-generating region.

### 6. Business Performance

- Monitored total revenue, treatment costs, total profit, and profit percentage.



## 🔍 Key Findings

- Recorded a total of 3,479 hospital admissions during 2024–2025.
- Dengue accounted for the highest number of admissions, with 840 cases.
- Dhaka was the highest revenue-generating region, contributing 30.6M.
- The 60+ age group recorded the highest case fatality rate at 8%.
- Total revenue reached 91.8M, with total costs of 66.6M and total profit of 25.1M.
- The overall profit percentage was 27%.



## ⚙️ Interactivity & Automation

- Used slicers to filter the dashboard by region, disease category, and year.
- Developed DAX measures to calculate dynamic healthcare and financial KPIs.
- Implemented Excel macros to automate dashboard refresh.



## 🚀 How to Use the Dashboard

1. Download the Excel workbook from this repository.
2. Open it using Microsoft Excel Desktop.
3. Enable macros if you trust the workbook and want to use its refresh functionality.
4. Use the slicers to explore data by region, disease category, and year.
5. Analyze the KPI cards and visualizations to understand healthcare and financial performance.



## 📁 Project Files

- `Shastho_Care_Hospital_Dashboard.xlsm` – Interactive Excel dashboard and DAX-based analysis.
- `images/hospital-dashboard.png` – Dashboard preview.



## 📚 Dataset Source

**Dataset:** Hospital Admissions and Treatment Records.

**Source:** [Add the original dataset source link here.]



**Project Type:** Healthcare Analytics | Financial Analysis | Dashboard Development | Data Analytics
