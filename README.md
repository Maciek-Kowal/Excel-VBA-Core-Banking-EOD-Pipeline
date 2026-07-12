# Legacy Core-Banking EOD Pipeline & Liquidity Auditor

![Excel](https://img.shields.io/badge/Microsoft_Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![VBA](https://img.shields.io/badge/VBA-Application_Logic-blue?style=for-the-badge)
![DataOps](https://img.shields.io/badge/DataOps-Legacy_ETL-orange?style=for-the-badge)
![IT Risk](https://img.shields.io/badge/IT_Risk-Liquidity_Compliance-red?style=for-the-badge)

> An enterprise-grade Excel VBA tool built to bypass standard row limits and automate legacy banking reconciliation. Uses low-level File I/O and an in-memory Scripting.Dictionary to process 2.37 million rows of raw mainframe data, instantly generating a Liquidity Risk dashboard.

## Executive Summary

In corporate financial hubs, legacy mainframe systems often export massive daily flat files that exceed Excel's 1,048,576 row limit. Human analysts typically spend hours struggling to reconcile this data, risking system crashes and regulatory reporting errors. 

This project is a production-ready **End-of-Day (EOD) Liquidity Pipeline**. It acts as a lightweight ETL application running entirely inside Excel. It ingests 2.37+ million rows of raw bank transactions, maps them to regulatory liquidity run-off weights, and dynamically generates a boardroom-ready compliance dashboard in seconds—requiring zero manual data entry.

## Technical Architecture

By applying strict structural database concepts to a legacy environment, this pipeline achieves extreme processing speed:

* **Low-Level File Streaming (`FileSystemObject`):** Bypasses the Excel GUI entirely. The script reads a massive 2.37M row `.txt` file line-by-line directly into system RAM, circumventing Excel's hard memory constraints.
* **O(1) Memory Aggregation (`Scripting.Dictionary`):** Replaces slow `SUMIFS` and nested loops with an in-memory hash table. It acts as an instant `GROUP BY` SQL operation, matching transaction codes to calculate risk-weighted exposures in milliseconds.
* **Automated Dashboard Generation:** Converts the dictionary into a 2D array and dumps it onto a newly generated, dynamically styled worksheet in a single fractional-second operation. 

## Engineering Challenges Solved

**1. The 1-Million Row Crash:** 
*Problem:* Loading the raw dataset directly into the Excel grid caused instant memory failures.
*Solution:* Treated the raw data as a mainframe text dump (`.txt`). Built a `TextStream` loop to process data purely in RAM, dropping only the finalized, aggregated results onto the spreadsheet.

**2. Variable Overflow Limitations:** 
*Problem:* Standard VBA `Integer` variables max out at 32,767. Loop counters immediately threw Run-time Error 6 (Overflow).
*Solution:* Enforced `Long` data types for all iterators and handled dirty legacy data fields by parsing them with robust `Val()` string-to-number conversions to maintain mathematical integrity.

**3. Cross-Border Regional Conflicts:** 
*Problem:* Differences in regional Windows settings (e.g., European vs. US formatting) caused string-splitting logic to fail and currency formats to display incorrectly.
*Solution:* Hardcoded standardized string splitting logic and forced universal US-accounting formatting (`_([$$-409]* #,##0.00_)`) on the final output to ensure the dashboard renders perfectly regardless of the local PC settings.

## How to Run Locally

Because the raw dataset is exceptionally large, it is excluded from this repository via `.gitignore` to maintain version control best practices. To test the pipeline on your machine:

1. Download the Retail Banking dataset from Kaggle.
2. Change the dataset extension from `.csv` to `.txt`.
3. Create a folder named `Data` in the same directory as the `EOD_Liquidity_Engine.xlsm` file.
4. Place the `.txt` file inside the `Data` folder.
5. Open the workbook, trigger the macro, and watch the dashboard generate in seconds.