# NHTSA Recall Monitor

A Python tool for retrieving NHTSA vehicle recalls, keeping track of previously collected campaigns, identifying new recalls, and generating Excel reports.

By default, it checks the latest seven-calendar-day period. Custom start and end dates can also be provided.

## Background

The first version of this project used Selenium to automate the NHTSA Safety Issues search page.

While testing searches with more than one page of results, I found inconsistent behavior in the website's pagination. Some results could be duplicated, and the ordering could change after navigating between pages.

I checked the requests made by the site through the browser's Network tools and found the JSON endpoint used by the frontend to retrieve the recall data. I then changed the retrieval layer to request that data directly instead of depending on the website UI.

The current implementation uses HTTP requests and the API pagination information to collect the complete result set, then processes the returned data locally for history tracking and report generation.

## Features

- Retrieves NHTSA vehicle recalls for a selected date range
- Handles multi-page API responses automatically
- Retries temporary connection failures and selected server errors
- Checks that the number of collected recalls matches the total reported by the API
- Checks for missing and duplicate NHTSA campaign numbers
- Stops with an explicit error if the API returns an unexpected response structure
- Keeps a local history of previously collected campaign IDs
- Identifies recalls that have not appeared in previous runs
- Generates formatted `.xlsx` reports
- Handles date ranges with no results

## Report Data

The generated Excel report includes:

- New / previously seen status
- NHTSA campaign number
- Report date
- Manufacturer
- Number of affected units
- Components
- Associated vehicle make, model, and year
- Recall summary
- Safety consequence
- Remedy
- Associated document names
- Direct NHTSA recall link

The report also includes Excel filters, frozen identifying columns, wrapped long-form fields, formatted affected-unit counts, and clickable recall links.

## Requirements

- Python 3.10+
- `requests`
- `openpyxl`

Install the dependencies with:

```bash
python -m pip install -r requirements.txt
```

## Usage

Run the program directly with:

```bash
python nhtsa_recall_monitor.py
```

With no arguments, it retrieves recalls for the latest seven-calendar-day period.

The main function can also be imported and called with custom dates:

```python
from datetime import datetime

from nhtsa_recall_monitor import get_recalls_api


get_recalls_api(
    start_date=datetime(2026, 8, 1),
    end_date=datetime(2026, 8, 21),
)
```

If only `end_date` is provided, the program uses the seven-calendar-day period ending on that date.

If only `start_date` is provided, the current date is used as the end date.

## Output

A successful run generates an Excel file using the run date and requested search range in the filename. For example:

```text
nhtsa_recall_report_2026-08-23__search_range_2026-08-17-2026-08-23.xlsx
```

The program also maintains a local `recall_history.json` file containing previously collected NHTSA campaign IDs and the date when each one was first seen.

The **New?** field in the report refers to that local history. A recall is marked as new when its campaign ID has not been encountered in a previous run. It does not necessarily mean that NHTSA published the recall on the day the program was executed.

The history is saved only after the Excel report has been created successfully. If the run fails before that point, the recalls from that run are not added to the history.

## Data and Error Handling

Each API response is checked before its data is accepted.

The program verifies that the final number of collected records matches the total reported by NHTSA. It also requires every recall to have an NHTSA campaign number and rejects duplicate campaign IDs.

Temporary connection problems and selected HTTP errors are retried before the request is allowed to fail. Unexpected JSON or response structures stop the run instead of allowing a potentially incomplete report to be generated.

## Technologies

- Python
- HTTP API integration
- Requests
- JSON
- OpenPyXL
- Excel reporting
- Local persistent state

## Notes

NHTSA is the source of the recall data. Availability of the external service and future changes to its response format are outside the program's control.