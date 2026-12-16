# STA Outflow Weekly Report Automation

An R script that combines weekly preliminary water quality results with recent flow data for the Stormwater Treatment Areas (STAs). It produces one formatted Excel report, replacing a manual Monday workflow of pulling data, matching stations and building flow graphs by hand.

<img width="2154" height="1024" alt="{EA0465AB-0391-40E3-8A1A-E01BEA5D9029}" src="https://github.com/user-attachments/assets/569771a3-a037-4921-bd0e-a39783a95591" />
Associated Visual with interactable map
<img width="2285" height="1247" alt="{1D0DD496-3407-456D-9F82-5263F44D175A}" src="https://github.com/user-attachments/assets/13ae30c7-316e-46c0-82b1-cff7dc22bfeb" />
<img width="2290" height="1127" alt="image" src="https://github.com/user-attachments/assets/2a1ae53e-b850-4d18-a6a7-8e028fc8650a" />

## Purpose

Each week, preliminary STA outflow water quality results need to be reviewed alongside recent flow conditions at the matching structures. Before this script, that meant downloading the two data sets separately, lining up sampling stations with their flow structures, and rebuilding the graphs manually.

This script automates the process so the weekly report is consistent, faster to produce, and less prone to copy-paste errors.

## What It Does

1. **Reads the STA Outflow Preliminary Results** export (preliminary water quality data, including total phosphorus / TPO4)
2. **Reads flow data** downloaded from DBHYDRO Insights for roughly the past 30 days
3. **Pairs each sampling station with its flow structure** (for example, ENR012 → G251)
4. **Builds flow graphs**, with each station as its own line and stations grouped by project
5. **Writes one formatted Excel sheet:** TPO4 results on the left, flow graphs on the right, so water quality and flow can be reviewed side by side

## How to Use

1. Download the latest STA Outflow Preliminary Results and the DBHYDRO Insights flow files
2. Save them to the input folder set at the top of the script
3. Run the script in RStudio
4. Open the generated Excel report from the output folder

## Requirements

- R and RStudio
- R packages: [list the packages your script loads, e.g., readxl, openxlsx, dplyr, ggplot2]
- On restricted networks, packages can be installed with the included `smart_install()` helper instead of `install.packages()`

## Tools

- R / RStudio
- DBHYDRO Insights (flow data source)
- Excel (report output)
