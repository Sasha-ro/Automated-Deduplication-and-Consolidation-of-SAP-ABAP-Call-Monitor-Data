# SCMON Deduplication Pipeline

## Overview
This project automates the deduplication and consolidation of SAP ABAP Call Monitor (SCMON) log files. The pipeline ingests a raw weekly Excel log, applies predefined deduplication rules, and outputs a cleaned Excel file ready for analysis. It eliminates the need for manual data cleaning, reduces logs from over 100,000 rows to a manageable size, and lays the foundation for a consolidated master record over time.

## Project Structure
/SCMON_Deduplication
    /input          ← drop raw log files here
    /output         ← cleaned files saved here
    /archive        ← processed input files moved here
    /logs           ← audit log files written here
    main.py         ← main pipeline script
    README.md       ← project documentation

## Requirements
- Python 3.x
- pandas
- openpyxl

## Installation
1. Clone the repository
2. Open a terminal and run:
pip install pandas openpyxl

## How to Run
1. Drop the raw SCMON Excel log file into the /input folder
2. Open a terminal in VS Code and run:
python main.py
3. The cleaned output file will appear in the /output folder
4. The original file will be moved to /archive
5. A log of what was removed will be written to /logs

## Deduplication Rules
Applied in the following order:
1. Remove duplicates across columns D and E
2. Remove duplicates across columns F and G
3. Remove duplicates on column B
4. Remove duplicates on column C
5. Remove duplicates on column H
6. Remove fully identical rows across all columns

## Pipeline Stages
- Phase 1: Ingests the raw weekly log, applies deduplication rules, and outputs a cleaned Excel file
- Phase 2: Appends the cleaned data to the SAP master record and reapplies deduplication rules across the combined dataset (in development)

## Database
SAP will serve as the master database for storing and managing the consolidated record.

## Team
- Shakthi
- Sasha
- Shvithi
- Nitin

## Status
Phase 1 — In Development
