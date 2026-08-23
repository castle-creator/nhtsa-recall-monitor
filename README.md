# NHTSA Recall Monitor

A Python-based vehicle safety recall monitoring and reporting tool built around NHTSA recall data.

The application retrieves vehicle recalls for a configurable date range, validates the completeness of the returned data, tracks previously collected recall campaign IDs, identifies newly encountered recalls, and generates formatted Excel reports for review.

## Why I Built It

This project began as a Selenium automation of NHTSA's dynamic Safety Issues search interface.

During testing, I discovered inconsistent pagination behavior in the website: subsequent pages could contain duplicate records and the ordering could change after navigating between pages.

I investigated the browser's network traffic and traced the interface to the underlying NHTSA JSON data service. I then redesigned the retrieval layer to access the data directly through HTTP requests, allowing the application to use consistent server-side pagination and avoid the unreliable frontend pagination behavior.

The result is a more reliable monitoring workflow with richer structured data and substantially less dependence on browser UI behavior.

## Features

- Retrieves NHTSA vehicle recall data for configurable date ranges
- Uses direct HTTP requests instead of browser automation
- Handles multi-page API responses automatically
- Retries transient HTTP and connection failures
- Validates returned totals to detect incomplete retrieval
- Detects missing or duplicate NHTSA campaign numbers
- Handles unexpected API response structures with explicit errors
- Normalizes nested recall data for reporting
- Maintains a persistent local history of previously collected recall IDs
- Flags recalls that have not appeared in prior runs
- Generates formatted `.xlsx` reports
- Includes filtering, frozen identifying columns, wrapped long-form data, and clickable recall links
- Handles searches with zero results

## Report Data

Generated reports contain:

- New / previously seen status
- NHTSA campaign number
- Report date
- Manufacturer
- Number of affected units
- Components
- Associated vehicle make/model/year combinations
- Recall summary
- Safety consequence
- Remedy
- Associated document names
- Direct NHTSA recall link

## How It Works

The workflow is:

1. Resolve and validate the requested date range.
2. Load the local recall history if one exists.
3. Request recall data from NHTSA.
4. Follow API pagination until all records are collected.
5. Validate the returned dataset for completeness and duplicate/missing campaign IDs.
6. Normalize the API data into the report structure.
7. Compare campaign IDs with local history.
8. Mark previously unseen recalls as new.
9. Generate the Excel report.
10. Update local history only after the report is successfully created.

This ordering prevents an unsuccessful run from incorrectly marking recalls as already processed.

## Requirements

- Python 3.10+
- `requests`
- `openpyxl`

Install dependencies with:

```bash
python -m pip install -r requirements.txt