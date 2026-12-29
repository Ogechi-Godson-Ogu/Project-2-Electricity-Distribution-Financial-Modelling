# Project 2: Electricity Distribution Financial Modelling and Revenue Analysis

## Project Overview

This project involves the development of an Excel-based financial model to analyse annual import fixed charges, customer distribution, revenue contributions and year-on-year changes across four electricity distribution network areas in the United Kingdom.

The analysis covers the following Distribution Network Operator (DNO) areas:

- **EMEB:** National Grid Electricity Distribution (East Midlands) plc
- **MIDE:** National Grid Electricity Distribution (West Midlands) plc
- **SWAE:** National Grid Electricity Distribution (South Wales) plc
- **SWEB:** National Grid Electricity Distribution (South West) plc

The model examines six financial years, from 2021 to 2026, and classifies customers according to Residual Charging Groups (RCG) Bands 1–4.

The project demonstrates the application of advanced Microsoft Excel techniques to financial modelling, data retrieval, calculation, aggregation, reconciliation and business analysis.

## 1. Project Objectives

The main objectives were to:

- Retrieve and organise customer names, residual charging bands and annual import fixed charges.
- Calculate annual import fixed charges from daily rates.
- Aggregate annual fixed charges by residual charging band.
- Analyse annual changes in fixed-charge values across the reporting period.
- Calculate the proportion of annual fixed charges contributed by each customer band.
- Analyse customer distribution and growth across the four network areas.
- Validate calculations using alternative aggregation methods, including PivotTables.
- Present the results in structured analytical outputs suitable for comparison and interpretation.

## 2. Scope of Analysis

The project covers four electricity distribution network areas:

| Network area | DNO |
|---|---|
| EMEB | National Grid Electricity Distribution (East Midlands) plc |
| MIDE | National Grid Electricity Distribution (West Midlands) plc |
| SWAE | National Grid Electricity Distribution (South Wales) plc |
| SWEB | National Grid Electricity Distribution (South West) plc |

**Reporting period:** 2021–2026

**Customer classification:** Residual Charging Groups (RCG) Bands 1–4

**Financial year:** 1 April of the preceding calendar year to 31 March of the named financial year.

## 3. Tools and Technologies

- Microsoft Excel
- Advanced Excel formulas and functions
- Excel PivotTables
- Data validation and reconciliation
- Financial calculations and percentage analysis
- Charts and analytical reporting

## 4. Excel Skills and Functions Applied

The project involved the use of the following Excel functions and analytical techniques:

| Function / Technique | Application |
|---|---|
| XLOOKUP | Retrieving customer and charging information |
| INDEX and MATCH | Extracting information from source data |
| VALUE | Converting values into appropriate numerical formats |
| IFERROR | Managing formula errors |
| ROUND | Controlling numerical precision |
| SUMIF / SUMIFS | Aggregating annual fixed charges by customer band |
| COUNTIFS | Counting customers within charging bands using defined conditions |
| DATEDIF | Calculating the number of days within each financial year, including leap-year adjustments|
| PivotTables | Independently summarising annual fixed charges by band |
| Charts | Presenting financial analysis and comparisons |

## 5. Methodology

The analysis was completed through a structured modelling process.

### 5.1 Customer Data Retrieval and Classification

Customer names and residual charging band classifications were linked to the relevant source information.

The retrieved information was checked to ensure that customer records were associated with the appropriate charging bands.

### 5.2 Import Fixed Charge Retrieval

Daily import fixed-charge rates were retrieved for each reporting year from 2021 to 2026.

The model used lookup functions, including XLOOKUP and INDEX/MATCH, to retrieve the required values.

### 5.3 Annual Fixed Charge Calculation

The DATEDIF function was used to determine the number of days in each financial year, ensuring that annual fixed-charge calculations reflected the correct reporting-period duration.

The daily import fixed charge was converted into an annual monetary amount using the number of days in the relevant financial year.

**Formula:**

Annual Fixed Charge (£) = Daily Import Fixed Charge (pence) × Number of Days in Financial Year ÷ 100

The model accounted for the number of days in each financial year, including the leap-year adjustment in 2024.

### 5.4 Annual Fixed-Charge Aggregation by Charging Band

SUMIF and SUMIFS were used to aggregate annual import fixed charges for customers within each Residual Charging Group (RCG) band.

The aggregation was performed separately for Bands 1, 2, 3 and 4 across all six financial years, providing a basis for comparing fixed-charge values across customer categories.

### 5.5 PivotTable Validation

PivotTables were used as an alternative aggregation method to independently summarise the annual fixed charges by charging band.

The PivotTable outputs provided a second approach for checking the SUMIFS calculations.

### 5.6 Year-on-Year Percentage Change

The percentage changes in annual fixed charges were calculated to identify increases and decreases between consecutive financial years.

**Formula:**

Percentage Change (%) = (Current Year Value − Previous Year Value) ÷ Previous Year Value × 100

### 5.7 Fixed-Charge Contribution Analysis

The contribution of each residual charging band to the total annual import fixed charges was calculated.

**Formula:**

Fixed-Charge Contribution (%) = Annual Fixed Charges for a Charging Band ÷ Total Annual Fixed Charges × 100

This analysis shows the proportion of total annual fixed charges attributable to each customer band.

### 5.8 Customer Growth Analysis

COUNTIFS was used to count customers within each residual charging band for the reporting years.

The analysis tracked changes in customer distribution from 2022 to 2026, using the relevant band classification and positive annual fixed-charge values.

## 6. Key Analytical Outputs

Three principal analytical outputs were developed for each of the four network areas.

### Output 1: Customer-Level Financial Modelling

The customer-level model contains:

- Customer names and residual charging band classifications.
- Daily import fixed-charge rates for 2021–2026.
- Annual import fixed-charge calculations for 2021–2026.
- Financial-year day-count adjustments.

### Output 2: Revenue Output

This output presents:

- Annual fixed-charge aggregation by charging band.
- Band-level financial summaries for 2021–2026.
- Year-on-year percentage changes.
- PivotTable-based aggregation for validation.
- Comparative financial analysis across the reporting period.
  
### Output 3: Customer Distribution and Fixed-Charge Analysis
This output presents:

- Annual fixed-charge aggregation by charging band.
- Revenue contribution percentages by band.
- Total annual fixed charges.
- Customer distribution by charging band.
- Customer growth and changes in band-level customer counts.

## 7. Financial Analysis Highlights

The following figures represent the total annual import fixed charges calculated for each network area.

### 7.1 Annual Fixed Charges by Network Area

| Financial Year | EMEB (£) | MIDE (£) | SWAE (£) | SWEB (£) |
|---|---:|---:|---:|---:|
| 2021 | 452,458.12 | 169,763.33 | 217,780.86 | 123,950.13 |
| 2022 | 4,799,368.25 | 1,852,277.18 | 5,666,863.38 | 1,401,940.36 |
| 2023 | 3,056,284.25 | 1,065,418.21 | 3,675,166.46 | 1,187,842.20 |
| 2024 | 4,101,068.28 | 2,421,510.31 | 8,759,855.49 | 2,571,807.15 |
| 2025 | 688,522.50 | 2,116,674.57 | 4,811,345.06 | 1,450,495.00 |
| 2026 | 2,677,821.99 | 1,948,129.28 | 5,504,463.02 | 1,279,293.06 |

### 7.2 Key Findings

**EMEB**
- Annual fixed charges increased substantially between 2021 and 2022.
- The highest annual total in the reporting period was recorded in 2022, at approximately £4.80 million.
- The total declined in 2023 and 2025, before increasing to approximately £2.68 million in 2026.
- Band 4 was the largest contributor in 2021–2024 and 2026, while Band 2 had the largest contribution in 2025.

**MIDE**
- Annual fixed charges reached their highest level in 2024, at approximately £2.42 million.
- Band 4 had no recorded annual fixed charges in 2021, but contributed substantially from 2022 onward.
- Band 3 was the largest contributor in 2026, accounting for approximately 36.50% of total annual fixed charges.
- Band 2 and Band 3 remained significant contributors throughout the later reporting years.

**SWAE**
- SWAE recorded the highest annual fixed-charge total among the four network areas in 2022, 2024, 2025 and 2026.
- Its highest annual total occurred in 2024, at approximately £8.76 million.
- Band 4 was the largest contributor throughout the reporting period from 2022 to 2026.
- In 2026, Band 4 accounted for approximately 54.92% of total annual fixed charges.

**SWEB**
- Annual fixed charges reached their highest level in 2024, at approximately £2.57 million.
- Band 2 was the largest contributor from 2022 through 2026.
- In 2026, Band 2 accounted for approximately 42.85% of total annual fixed charges.
- The total annual fixed charges declined between 2024 and 2026.
  
## 8. Customer Distribution and Year-on-Year Changes

Customer counts were analysed across Residual Charging Groups Bands 1–4 for 2022–2026.

The analysis identified changes in the number of customers within each charging band and provided a basis for comparing customer distribution across the four network areas.

Examples from the customer growth outputs include:

- **EMEB:** Band 1 customer count decreased from 47 in 2022 to 45 in 2026, while Band 4 decreased from 10 to 9.
- **MIDE:** Band 1 increased from 17 customers in 2022 to 19 in 2023, before settling at 18 in 2026. Band 4 increased from 2 to 3.
- **SWAE:** Band 1 decreased from 40 customers in 2022 to 37 in 2024, then returned to 40 in 2026. Band 4 increased from 8 to 9.
- **SWEB:** Band 1 increased from 45 customers in 2022 to 46 in 2023 and remained at 46 through 2026. Band 2 increased from 17 to 19.

These results demonstrate how customer distribution varied across network areas and charging bands over the reporting period.

## 9. Data Validation and Reconciliation

Data accuracy was an important part of the modelling process.

The following checks and validation approaches were applied:

- Verification of customer names and residual charging band classifications.
- Review of retrieved daily import fixed-charge values.
- Checks on annual fixed-charge calculations.
- Comparison of SUMIFS aggregation results with PivotTable summaries.
- Review of band-level totals against overall annual totals.
- Cross-checking the model outputs across the four network areas.

Using alternative aggregation methods helped strengthen the reliability and consistency of the financial analysis.

## 10. Key Skills Demonstrated

- Advanced Microsoft Excel modelling
- Financial data analysis
- Data retrieval and transformation
- Customer classification and segmentation
- Annual fixed-charge calculations
- Revenue aggregation and analysis
- Year-on-year percentage analysis
- Customer growth analysis
- PivotTable reporting and reconciliation
- Data validation and quality control
- Analytical interpretation and reporting

## 11. Project Deliverables

The project was developed as a separate financial modelling exercise covering four electricity distribution network areas.

**Main Excel Workbook:** [Download Financial_Modelling_Project_2.xlsx](Financial_Modelling_Project_2.xlsx)

The workbook contains the customer-level financial models, annual fixed-charge outputs and customer distribution analyses for all four network areas.

The workbook contains 12 principal analytical worksheets:

| No. | Exact worksheet name |
|---:|---|
| 1 | `EMEB` |
| 2 | `Revenue_Output` |
| 3 | `Customer_Revenue_Growth_Output` |
| 4 | `MIDE` |
| 5 | `MIDE_Revenue_Output` |
| 6 | `MCustomer_Revenue_Growth_Output` |
| 7 | `SWAE` |
| 8 | `SWAE_Revenue_Output` |
| 9 | `SCustomer_Revenue_Growth_Output` |
| 10 | `SWEB` |
| 11 | `SWEB_Revenue_Output` |
| 12 | `SWCustomer_Revenue_Growth_Output` |

The workbook also contains supporting instruction and administrative worksheets.

## Supporting Documentation

The following PDF reports provide detailed revenue outputs and customer revenue growth analysis for each electricity distribution network.

### EMEB
- [Download EMEB – Customer Revenue Growth Report](https://raw.githubusercontent.com/Ogechi-Godson-Ogu/Project-2-Electricity-Distribution-Financial-Modelling/main/Project%20Documentation/EMEB_Financial_Modelling_Customer_Revenue_Growth_Project_2.pdf)
- [Download EMEB – Revenue Output Report](https://raw.githubusercontent.com/Ogechi-Godson-Ogu/Project-2-Electricity-Distribution-Financial-Modelling/main/Project%20Documentation/EMEB_Financial_Modelling_Revenue_Output_Project_2.pdf)

### MIDE
- [Download MIDE – Customer Revenue Growth Report](https://raw.githubusercontent.com/Ogechi-Godson-Ogu/Project-2-Electricity-Distribution-Financial-Modelling/main/Project%20Documentation/MIDE_Financial_Modelling_Customer_Revenue_Growth_Project_2.pdf)
- [Download MIDE – Revenue Output Report](https://raw.githubusercontent.com/Ogechi-Godson-Ogu/Project-2-Electricity-Distribution-Financial-Modelling/main/Project%20Documentation/MIDE_Financial_Modelling_Revenue_Output_Project_2.pdf)

### SWAE
- [Download SWAE – Customer Revenue Growth Report](https://raw.githubusercontent.com/Ogechi-Godson-Ogu/Project-2-Electricity-Distribution-Financial-Modelling/main/Project%20Documentation/SWAE_Financial_Modelling_Customer_Revenue_Growth_Project_2.pdf)
- [Download SWAE – Revenue Output Report](https://raw.githubusercontent.com/Ogechi-Godson-Ogu/Project-2-Electricity-Distribution-Financial-Modelling/main/Project%20Documentation/SWAE_Financial_Modelling_Revenue_Output_Project_2.pdf)

### SWEB
- [Download SWEB – Customer Revenue Growth Report](https://raw.githubusercontent.com/Ogechi-Godson-Ogu/Project-2-Electricity-Distribution-Financial-Modelling/main/Project%20Documentation/SWEB_Financial_Modelling_Customer_Revenue_Growth_Project_2.pdf)
- [Download SWEB – Revenue Output Report](https://raw.githubusercontent.com/Ogechi-Godson-Ogu/Project-2-Electricity-Distribution-Financial-Modelling/main/Project%20Documentation/SWEB_Financial_Modelling_Revenue_Output_Project_2.pdf)
  
## 12. Data and Methodology Note

The financial values presented in this project represent calculated annual import fixed charges derived from daily import fixed-charge rates and the applicable financial-year day counts.

They should not be interpreted as total electricity sales, total network revenue, or the overall financial performance of the distribution companies.

The customer growth analysis reflects customer counts by residual charging band in the model and should be interpreted within the scope of the available source data.

## 13. Conclusion

This project demonstrates the application of advanced Excel techniques to financial modelling and business analysis across four electricity distribution network areas.

By combining customer-level data retrieval, annual fixed-charge calculations, conditional aggregation, PivotTable validation, percentage analysis and customer growth tracking, the model provides a structured approach to examining financial patterns and customer distribution over a six-year period.

The project strengthened practical skills in financial modelling, Excel automation, data validation, analytical reporting and evidence-based interpretation of business data.
