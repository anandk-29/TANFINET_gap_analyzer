# TANFINET Alarm-to-Incident Gap Analyzer

This project was built during my internship for TANFINET to compare weekly Node Down event data with Incident data and identify the Node Down cases that do not have a matching incident ticket.

The tool helps find gaps between operational alarms and logged incidents by matching records on IP address and filtering the analysis by date range. It also supports filtering by domain and exports the final result to an Excel report.

## What it does

- Takes a weekly Node Down Excel file as input.
- Takes a weekly Incident Data Excel file as input.
- Compares both files to find Node Down records that do not have a corresponding incident.
- Filters results by selected date range.
- Allows optional filtering by domain.
- Exports the analysis to a new Excel workbook with summary sheets.

## Input Files

The script expects two Excel files:

- Node Down Summary Event Report
- Incident Data Report

The Node Down file should contain fields such as `IP Address`, `Alarm Time`, and `Domain`.
The Incident file should contain at least `IP Address` and incident date information.

## Output

The generated Excel report includes:

- `No_Ticket_Raised` - all Node Down records that were not matched with an incident
- `Summary` - key counts and analysis dates
- `By_Domain` - breakdown of unmatched records by domain
- `By_Block_All` - block-wise breakdown when the `Block` column is available

## How to Run

1. Install the required packages:

   ```bash
   pip install -r requirements.txt
   ```

2. Run the script:

   ```bash
   python tanfinet_gap_analyzer.py
   ```

3. Select the Node Down file, Incident file, output location, and date range.

4. Click **Run Analysis** to generate the Excel report.

## Requirements

- Python 3
- pandas
- openpyxl
- tkcalendar

## Notes

- The analysis matches records using `IP Address`.
- The selected date range must fall within the data available in the uploaded Node Down file.
- If `tkcalendar` is installed, the app shows calendar date pickers; otherwise, it falls back to manual date entry.
