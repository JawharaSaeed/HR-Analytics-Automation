# HR Analytics Automation

An Excel VBA-based HR analytics solution that automates data inspection, quality checks, controlled data cleaning, and workforce reporting through an interactive dashboard.

## Dashboard Preview

![HR Dashboard](HR_Dashboard.png)

## Overview

HR Analytics Automation is an end-to-end Excel project built to reduce repetitive manual work in HR data preparation and reporting.

The workflow takes employee data through inspection, profiling, validation, approval-based cleaning, and analysis, then presents workforce metrics in an Excel dashboard.

The project uses a fictional employee dataset for demonstration.

## Key Capabilities

- **Data Inspection:** Review workbook structure, worksheets, and column information.
- **Data Profiling:** Identify missing values, duplicates, and data patterns.
- **Rule-Based Validation:** Check employee records against configurable HR data quality rules.
- **Approval-Based Cleaning:** Review proposed corrections before applying them.
- **Cleaning Execution & Logging:** Apply approved changes to a separate cleaned dataset and retain a cleaning log.
- **Workforce Analytics:** Summarize employee headcount, employment status, salary, age, performance, and absence.
- **Department & Job-Title Analysis:** Compare workforce measures across departments and job titles.
- **Automated Insights:** Highlight notable patterns in workforce metrics and data quality.
- **Interactive Dashboard:** Explore HR metrics and charts using PivotTables and slicers.
- **VBA Automation:** Run repeatable data-processing and reporting tasks from Excel.

## HR Metrics

The dashboard includes measures such as:

- Total, active, and resigned employees
- Resigned share
- Average salary
- Average age
- Average performance rating
- Average absence days
- Department-level and job-title-level comparisons

> Resigned share represents the proportion of resigned records in the dataset; it should not be interpreted as an annual attrition rate.

## Automated Insights

Based on the current sample dataset, the dashboard highlights these observations:

- **Marketing has the highest resigned share:** 29.4% of its employee records are marked as resigned.
- **IT has the highest average absence:** approximately 9.14 days.
- **Data quality follow-up:** 1 employee record has a missing salary value.

These insights are descriptive observations from the sample dataset. They indicate areas that may warrant further review; they do not establish the causes of resignation, absence, or missing data.

## Workflow

1. Inspect the source employee dataset.
2. Profile data quality and identify potential issues.
3. Validate records using HR rules.
4. Review and approve or reject proposed corrections.
5. Apply approved corrections to the cleaned dataset.
6. Record changes in the cleaning log.
7. Generate HR analytics and automated insights.
8. Explore workforce results in the interactive dashboard.

## Tools & Technologies

- Microsoft Excel 365
- VBA (Visual Basic for Applications)
- PivotTables
- Excel Slicers
- Excel Charts

## Project Files

| File | Description |
|---|---|
| `HR_Analytics_Engine.xlsm` | Excel workbook containing the automation workflow, analytics, and dashboard |
| `HR_Analytics_MVP_Dataset.xlsx` | Fictional employee dataset used for demonstration |
| `HR_Dashboard.png` | Dashboard preview image |

## Getting Started

1. Download or clone this repository.
2. Open `HR_Analytics_Engine.xlsm` in Microsoft Excel desktop.
3. Enable macros if prompted and only if you trust the downloaded workbook.
4. Follow the workbook workflow to inspect, validate, and clean the sample employee data.
5. Generate the HR analytics and explore the dashboard.

**Note:** VBA macros require the desktop version of Microsoft Excel. Excel for the web does not run VBA macros.

## Dataset Disclaimer

All employee records in the sample dataset are fictional and are provided for demonstration and learning purposes only. They do not represent real employees or an actual organization.

## Project Status

**Completed — MVP**

This project demonstrates how Excel VBA can support repeatable HR data-quality processes and workforce reporting in a single workbook.
