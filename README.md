# 🏥 HEALTH CARE & HOSPITAL OPERATIONS MANAGEMENT

### 📊 Data Analytics Project Using Microsoft Excel

**Course:** Data Analytics
**Project Type:** Healthcare Data Analysis
**Submitted By:**

1. **Dhameliya Neel**
2. **Agrawal Vinit**

**Submitted To:** Utsav Lankapati
**Institute:** Omni Carrers
**Academic Year:** 2026–2027

---

# 📑 Table of Contents

| No. | Section                                                                               | Description                          |
| --: | ------------------------------------------------------------------------------------- | ------------------------------------ |
|  1. | [Introduction](#1️⃣-introduction)                                                     | Overview of the project              |
|  2. | [Project Objectives](#2️⃣-project-objectives)                                         | Goals of the project                 |
|  3. | [Dataset Description](#3️⃣-dataset-description)                                       | Hospital dataset and fields          |
|  4. | [Project Workflow](#4️⃣-project-workflow)                                             | Complete analysis process            |
|  5. | [Task 1 – Advanced Excel Functions](#5️⃣-task-1--advanced-excel-functions)            | XLOOKUP, IF, COUNTIF, AVERAGEIF      |
|  6. | [Task 2 – Data Cleaning](#6️⃣-task-2--data-cleaning)                                  | Preparing raw data                   |
|  7. | [Task 3 – Descriptive Statistics](#7️⃣-task-3--descriptive-statistics)                | Mean, Median, Standard Deviation     |
|  8. | [Task 4 – Hospital Admission Analysis](#8️⃣-task-4--hospital-admission-analysis)      | Patient flow and hospital operations |
|  9. | [Task 5 – Hypothesis Testing](#9️⃣-task-5--hypothesis-testing-t-test)                 | Medication effectiveness             |
| 10. | [Task 6 – Probability Distribution](#🔟-task-6--probability-distribution-poissondist) | Emergency patient arrivals           |
| 11. | [Dashboard Creation](#1️⃣1️⃣-dashboard-creation)                                      | Interactive Excel dashboard          |
| 12. | [Key Findings](#1️⃣2️⃣-key-findings)                                                  | Major analytical results             |
| 13. | [Project Summary](#1️⃣3️⃣-project-summary)                                            | Overall project summary              |
| 14. | [Conclusion](#1️⃣4️⃣-conclusion)                                                      | Final conclusion                     |
| 15. | [References](#1️⃣5️⃣-references)                                                      | Sources used                         |

---

# Final Dashboard View 
<img src="https://github.com/neeldhameliya77-create/hospital-management-/blob/main/Hospital%20Data%20Analysis%20Dashboard.png?raw=true" alt="Dashboard Image">

---

# 1️⃣ Introduction

Healthcare organizations generate large amounts of data every day, including patient records, hospital admissions, treatment information, billing details, insurance information, and medication records.

Analyzing this information helps healthcare organizations understand patient trends, evaluate treatment outcomes, monitor hospital operations, and support data-driven decision-making.

This project, **“Health Care & Hospital Operations Management,”** focuses on analyzing hospital-related data using **Microsoft Excel**.

Various Excel functions and statistical techniques were applied to transform raw healthcare data into meaningful information. The project includes data cleaning, advanced Excel formulas, descriptive statistics, hypothesis testing, probability distribution analysis, and interactive dashboard creation.

The project uses functions such as **XLOOKUP, IF, COUNTIF, AVERAGEIF, T.TEST, and POISSON.DIST**. Pivot Tables, Pivot Charts, Slicers, and KPIs were also used to create an interactive dashboard.

---

# 2️⃣ Project Objectives

The main objectives of this project are:

* 🎯 Develop practical skills in Microsoft Excel.
* 🧹 Clean and prepare raw hospital data for analysis.
* 🔎 Apply advanced Excel functions for data retrieval and calculations.
* 📊 Calculate descriptive statistics such as Mean, Median, and Standard Deviation.
* 💊 Compare the effectiveness of standard and new medication.
* 📈 Perform hypothesis testing using the T-Test.
* 🚑 Analyze emergency patient arrivals using the Poisson distribution.
* 📋 Create an interactive dashboard using Pivot Tables and Pivot Charts.
* 🎛️ Use Slicers and KPIs for interactive data exploration.
* 💡 Identify useful trends and patterns from healthcare data.
* 🧠 Improve analytical thinking and problem-solving skills.
* 💼 Gain practical experience relevant to Data Analytics and Healthcare Analytics.

These objectives are aligned with the original project objectives in the submitted documentation.

---

# 3️⃣ Dataset Description

The dataset contains hospital-related information used for healthcare data analysis.

It includes information related to:

| Field                       | Description                                 |
| --------------------------- | ------------------------------------------- |
| 🆔 Patient ID               | Unique identification number of the patient |
| 👤 Patient Name             | Name of the patient                         |
| 🎂 Age                      | Age of the patient                          |
| ⚧️ Gender                   | Gender of the patient                       |
| 🏥 Department               | Department where treatment was provided     |
| 📅 Admission Date           | Date of hospital admission                  |
| 📅 Discharge Date           | Date of patient discharge                   |
| ⏱️ Length of Stay           | Total number of days spent in hospital      |
| 🩺 Diagnosis                | Medical condition diagnosed                 |
| 💊 Medication Type          | Standard or new medication                  |
| ❤️ Blood Pressure Reduction | Reduction in blood pressure after treatment |
| 💰 Treatment Cost           | Total treatment cost                        |
| 🛡️ Insurance Provider      | Insurance company covering the patient      |
| 💵 Amount Due               | Remaining amount payable                    |

Before analysis, the data was cleaned by handling missing values, correcting formatting issues, and removing inconsistencies.

---

# 4️⃣ Project Workflow

The complete project follows a structured data analytics process:

```mermaid
flowchart TD

    A["🏥 Hospital Dataset"] --> B["🧹 Data Cleaning"]

    B --> B1["Remove Errors"]
    B --> B2["Handle Missing Values"]
    B --> B3["Standardize Formatting"]

    B --> C["📊 Excel Data Analysis"]

    C --> C1["🔎 XLOOKUP"]
    C --> C2["🔀 IF"]
    C --> C3["🔢 COUNTIF"]
    C --> C4["📈 AVERAGEIF"]

    C --> D["📐 Descriptive Statistics"]

    D --> D1["Mean"]
    D --> D2["Median"]
    D --> D3["Standard Deviation"]

    D --> E["💊 Hypothesis Testing"]

    E --> E1["T-Test"]
    E1 --> E2["Compare Medications"]

    D --> F["🚑 Probability Analysis"]

    F --> F1["POISSON.DIST"]
    F1 --> F2["Emergency Patient Arrivals"]

    E2 --> G["📊 Dashboard"]
    F2 --> G

    G --> G1["Pivot Tables"]
    G --> G2["Pivot Charts"]
    G --> G3["Slicers"]
    G --> G4["KPIs"]

    G --> H["💡 Final Insights"]
    H --> I["✅ Conclusion"]
```

### 🔄 Workflow Explanation

The project begins with the **hospital dataset**, followed by data cleaning and preparation. After the data is cleaned, Excel functions are applied to retrieve and analyze information.

Statistical analysis is then performed using descriptive statistics, hypothesis testing, and probability distribution techniques.

Finally, the results are presented through an interactive dashboard, which helps communicate important findings clearly.

---

# 5️⃣ Task 1 – Advanced Excel Functions

## 🔎 XLOOKUP

**XLOOKUP** was used to search for a Patient ID and retrieve related information from another worksheet.

### Example

```excel
=XLOOKUP(A2,Patient_Records!A:A,Patient_Records!C:C)
```

### Purpose

* Retrieve patient information.
* Connect information between worksheets.
* Reduce manual searching.
* Improve accuracy.

---

## 🔀 IF Function

The **IF** function was used for conditional calculations and categorization.

### Example

```excel
=IF(E2>=10,"High","Low")
```

This formula checks a condition and returns different results depending on whether the condition is TRUE or FALSE.

---

## 🔢 COUNTIF

**COUNTIF** was used to count records that satisfy a specific condition.

### Example

```excel
=COUNTIF(D:D,"Cardiology")
```

This calculates the number of patients belonging to the Cardiology department.

---

## 📈 AVERAGEIF

**AVERAGEIF** was used to calculate the average value based on a specific condition.

### Example

```excel
=AVERAGEIF(D:D,"Cardiology",E:E)
```

This calculates the average value for records belonging to a selected department.

These functions helped automate calculations, reduce manual work, and improve data analysis efficiency.

---

# 6️⃣ Task 2 – Data Cleaning

Data cleaning was performed before analysis to improve the quality and reliability of the dataset.

### 🧹 Major Data Cleaning Activities

1. Remove duplicate or inconsistent records.
2. Identify missing values.
3. Replace missing values where appropriate.
4. Remove unnecessary spaces using `TRIM`.
5. Standardize inconsistent entries.
6. Correct formatting problems.
7. Ensure dates and numerical fields are properly formatted.

### Example

```excel
=TRIM(A2)
```

The `TRIM` function removes unnecessary spaces from text.

### 🎯 Objective

The purpose of data cleaning was to make the dataset:

* Accurate
* Consistent
* Complete
* Reliable
* Ready for statistical analysis

The submitted project specifically identifies missing values, inconsistent formatting, extra spaces, and standardized entries as key cleaning activities.

---

# 7️⃣ Task 3 – Descriptive Statistics

Descriptive statistics were used to summarize and understand the characteristics of the healthcare dataset.

### 📊 Measures Used

| Measure               | Purpose                      |
| --------------------- | ---------------------------- |
| 📌 Mean               | Calculates the average value |
| 📌 Median             | Identifies the middle value  |
| 📌 Standard Deviation | Measures data variation      |

### Excel Functions

```excel
=AVERAGE(range)
```

```excel
=MEDIAN(range)
```

```excel
=STDEV.S(range)
```

### 🎯 Importance

These measures help identify:

* Average patient-related values.
* Central tendency of the dataset.
* Variation in treatment outcomes.
* General patterns within hospital data.

The original project states that Mean, Median, and Standard Deviation were used to understand the distribution and variation of the data.

---

# 8️⃣ Task 4 – Hospital Admission Analysis

Hospital admission analysis was performed to understand patient flow and hospital performance.

### 📊 Metrics Analyzed

* 👥 Total patient admissions
* ⏱️ Average length of stay
* 🏥 Department-wise admissions
* 💰 Treatment costs
* 📈 Patient trends

### Tools Used

* Excel formulas
* Pivot Tables
* Pivot Charts
* Filters

### 🎯 Purpose

This analysis helps understand:

* Patient flow
* Resource utilization
* Department performance
* Patient management
* Operational efficiency

The project documentation identifies admissions, average length of stay, treatment costs, and department-wise admissions as key areas of analysis.

---

# 9️⃣ Task 5 – Hypothesis Testing (T-Test)

## 💊 Problem Statement

**Does the new medication cause a statistically significant greater reduction in blood pressure?**

An independent T-Test was performed to compare the effectiveness of the standard medication and the new medication.

### 📌 Hypotheses

**Null Hypothesis (H₀):**

> The new medication does not provide a significantly greater reduction in blood pressure.

**Alternative Hypothesis (H₁):**

> The new medication provides a significantly greater reduction in blood pressure.

### 📊 Significance Level

```text
α = 0.05
```

### 📐 Excel Formula

```excel
=T.TEST(range1,range2,2,2)
```

### 📌 Result

The calculated p-value was:

```text
5.0813 × 10⁻¹⁵
```

Since:

```text
p-value < 0.05
```

the **null hypothesis was rejected**.

### ✅ Interpretation

Based on the project analysis, the result indicates that the **new medication produced a statistically significant greater reduction in blood pressure compared with the standard medication**.

---

# 🔟 Task 6 – Probability Distribution (POISSON.DIST)

The **Poisson Distribution** was used to analyze emergency-room patient arrivals.

Poisson distribution is useful when analyzing the probability of a certain number of events occurring during a specific period.

### 📐 Excel Function

```excel
=POISSON.DIST(x,mean,cumulative)
```

Where:

* `x` = number of events
* `mean` = average number of events
* `cumulative` = TRUE or FALSE

### 🏥 Healthcare Application

The analysis can help understand:

* 🚑 Emergency patient arrivals
* 👨‍⚕️ Staffing requirements
* 🏥 Resource allocation
* ⏱️ Emergency department planning
* 📊 Operational decision-making

The project used the average arrival rate to calculate the probability of observing a specific number of emergency patient arrivals.

---

# 1️⃣1️⃣ Dashboard Creation

An interactive Excel dashboard was created to present important hospital information in a clear and visual format.

### 🧩 Dashboard Components

| Component       | Purpose                                  |
| --------------- | ---------------------------------------- |
| 📊 Pivot Tables | Summarize hospital data                  |
| 📈 Pivot Charts | Visualize important metrics              |
| 🎛️ Slicers     | Filter data interactively                |
| 🎯 KPIs         | Display important performance indicators |

### 📌 Dashboard Metrics

The dashboard presents information such as:

* Total patient admissions
* Treatment costs
* Medication analysis
* Statistical summaries
* Department-wise information
* Hospital performance indicators

### 🎯 Dashboard Objective

The main purpose of the dashboard is to convert complex hospital data into an easy-to-understand visual format.

Interactive filters allow users to explore different aspects of the dataset quickly.

---

# 1️⃣2️⃣ Key Findings

The project produced the following major findings:

### 🧹 Data Quality

The hospital dataset was cleaned successfully by handling inconsistencies, formatting problems, and missing values.

### ⚡ Excel Automation

Functions such as **XLOOKUP, IF, COUNTIF, and AVERAGEIF** simplified data retrieval and calculations.

### 📐 Statistical Analysis

Mean, Median, and Standard Deviation provided an understanding of data distribution and variation.

### 💊 Medication Effectiveness

The T-Test produced a very small p-value:

```text
5.0813 × 10⁻¹⁵
```

This is substantially below the significance level of `0.05`, supporting the project's conclusion that the new medication was statistically more effective.

### 🚑 Emergency Analysis

Poisson Distribution demonstrated how probability analysis can be applied to emergency patient arrivals and hospital planning.

### 📊 Dashboard

The interactive dashboard made hospital information easier to understand through Pivot Tables, Pivot Charts, Slicers, and KPIs.

These findings are based on the submitted project's documented results.

---

# 1️⃣3️⃣ Project Summary

The **Health Care & Hospital Operations Management** project demonstrates the practical application of Microsoft Excel in healthcare data analytics.

The project followed a complete analytical process:

```text
Raw Hospital Data
       ↓
Data Cleaning
       ↓
Excel Functions
       ↓
Descriptive Statistics
       ↓
Hospital Admission Analysis
       ↓
Hypothesis Testing
       ↓
Probability Distribution
       ↓
Interactive Dashboard
       ↓
Key Findings
       ↓
Final Conclusion
```

The project combines **data preparation, Excel functions, statistics, probability analysis, and visualization** into one practical healthcare analytics project.

The analysis demonstrates how raw healthcare data can be transformed into meaningful information that supports better understanding and decision-making.

---

# 1️⃣4️⃣ Conclusion

The **Health Care & Hospital Operations Management** project successfully demonstrated how Microsoft Excel can be used to clean, organize, analyze, and visualize healthcare data.

Throughout the project, different Excel techniques were applied, including:

* 🧹 Data Cleaning
* 🔎 XLOOKUP
* 🔀 IF
* 🔢 COUNTIF
* 📈 AVERAGEIF
* 📐 Descriptive Statistics
* 💊 T-Test
* 🚑 POISSON.DIST
* 📊 Pivot Tables
* 📈 Pivot Charts
* 🎛️ Slicers
* 🎯 KPIs

The statistical analysis helped understand the characteristics of the dataset, while hypothesis testing indicated that the new medication was significantly more effective than the standard medication based on the project's analysis.

The Poisson distribution demonstrated the practical use of probability analysis in emergency department planning.

Finally, the interactive dashboard provided a clear visual representation of important hospital metrics and analytical results.

Overall, this project provided practical experience in **data cleaning, Excel analytics, statistical analysis, probability, dashboard development, and data visualization**, creating a strong foundation for further learning in Data Analytics.

---

# 1️⃣5️⃣ References

1. **Microsoft Excel Documentation**
   Microsoft Support – Excel

2. **Microsoft Excel Functions Reference**
   Excel Functions by Category

3. **Microsoft Learn – Excel Training**

4. **Course Notes and Classroom Lectures**
   Data Analytics / Microsoft Excel course material

The original project also acknowledges the guidance and support provided by **Utsav Lankapati** during the project.

---

# 🙏 Thank You

## **Thank You for Your Attention!**

### 🏥 Health Care & Hospital Operations Management

### 📊 Data Analytics Project

**Presented by:**
**Neel & Vinit**

---
