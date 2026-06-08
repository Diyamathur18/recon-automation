# Recon Automation Tool

## What this project does
Automates monthly reconciliation of Azure cloud subscription data.
Joins Subscription File + Microsoft Partner Centre Recon File on Order ID
and produces a month-wise Revenue, Cost, Profit Excel report.

## Folder Structure
recon_automation/
├── input/        → Input files (Subscription + Recon)
├── output/       → Generated output Excel
├── logs/         → Run logs
└── recon_main.py → Main Python script

## How to run
1. Place input files in the input/ folder
2. Open terminal in this folder
3. Run: python recon_main.py
4. Check output/ folder for the result

## Libraries used
- pandas
- openpyxl
