# Operations Ticket Dashboard

A small Excel project where I analysed support ticket data and made a dashboard for it.

The data is practice data (300 tickets, Sep to Nov 2026). It is not real company data.

## What I did

- Took the raw ticket data (306 rows) and cleaned it
- Removed 6 duplicate rows and fixed labels that were written in different ways (like `network`, `NETWORK`)
- Some records had missing priority, missing team or wrong dates. I marked those records instead of guessing the values
- Made a dashboard in Excel with total tickets, open/closed tickets, SLA %, average resolution time, escalations and customer rating
- Added charts for tickets by category, priority, month and team wise SLA

## Main findings

- SLA was met for 72.2% of tickets where it could be checked
- Network tickets are highest in number and also have the most SLA breaches
- Service Desk team has the best SLA (87.2%), Network Ops is the lowest (52.5%)
- Customer rating is 4.83 when SLA is met and 3.02 when SLA is missed

## Files

- `Service_Operations_Dashboard.xlsx` - main Excel dashboard file
- `data/raw_tickets.csv` - raw data before cleaning
- `data/cleaned_tickets.csv` - data after cleaning
- `build_dashboard.py` - Python script used to create the data and Excel file

## Tools used

Excel, Python (openpyxl)

To run the script:

```bash
pip install openpyxl
python3 build_dashboard.py
```
