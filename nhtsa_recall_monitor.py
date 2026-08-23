import json
import openpyxl
import requests
import time

from datetime import datetime, timedelta

from openpyxl.styles import Font, PatternFill, Alignment


API_URL = "https://api.nhtsa.gov/safetyIssues/byDate"
MAX_ATTEMPTS = 3
RETRYABLE_STATUS_CODES = {429, 500, 502, 503, 504}


def get_recalls_api(start_date=None, end_date=None):

    validate_date_range(start_date, end_date)

    # Handle the dates first
    if start_date is None and end_date is None:
        end_date = datetime.now()
        start_date = end_date - timedelta(days=6)

    elif start_date is None and end_date is not None:
        start_date = end_date - timedelta(days=6)

    elif start_date is not None and end_date is None:
        end_date = datetime.now()

    validate_date_range(start_date, end_date)

    start_date_str = start_date.strftime("%Y-%m-%d")
    end_date_str = end_date.strftime("%Y-%m-%d")
    
    date_range_str = f"{start_date_str}-{end_date_str}"

    # Load the recall history, if there's one
    recall_history = read_recall_history()

    # Get the recalls for the specified date range from the server
    all_requested_recalls = request_recalls(start_date, end_date)

    # Normalize the recall data
    normalized_recalls = normalize_recall_data(all_requested_recalls)

    today = datetime.now().date().strftime("%Y-%m-%d")
    
    # Create the JSON history file if it doesn't exist
    if recall_history is None:
        recall_history = {}

        for recall in normalized_recalls:
            recall_history[recall["campaign_number"]] = {
                "first_seen": datetime.now().date().strftime("%Y-%m-%d")
            }

            recall["is_new"] = True

    # If the JSON history exists...
    else:

        # Check which of the newly obtained campaign numbers
        # already exist in history and update the normalized recall data
        for recall in normalized_recalls:
            campaign_number = recall["campaign_number"]
            recall["is_new"] = campaign_number not in recall_history

            if recall["is_new"]:
                recall_history[campaign_number] = {
                    "first_seen": today
                }   

    write_xlsx(
        normalized_recalls,
        f"nhtsa_recall_report_{today}__search_range_{date_range_str}.xlsx"
    )

    with open("recall_history.json", "w", encoding="utf-8") as f:
        json.dump(recall_history, f, indent=4, ensure_ascii=False)


def validate_date_range(start_date, end_date):

    if not isinstance(start_date, (datetime | None)):
        raise TypeError(
            "start_date must be a datetime.datetime object or None"
        )

    if not isinstance(end_date, (datetime | None)):
        raise TypeError(
            "end_date must be a datetime.datetime object or None"
        )

    if (start_date is not None
        and end_date is not None
        and end_date < start_date):

        raise ValueError(
            "end_date cannot be earlier than start_date"
        )


def read_recall_history():
    history_json_path = "recall_history.json"

    try:
        with open(history_json_path, "r", encoding="utf-8") as f:
            recall_history = json.load(f)

        return recall_history

    except FileNotFoundError:
        return None


def request_recalls(start_date, end_date):

    params = {
        "offset": 0,
        "max": 50,
        "sort": "id",
        "dateStart": start_date.strftime("%Y-%m-%d"),
        "dateEnd": end_date.strftime("%Y-%m-%d"),
        "issueType": "recall",
        "typeCode": "v",
    }

    all_requested_recalls = []

    response = get_with_retry(API_URL, params=params)

    data = get_response_json(response)

    try:
        expected_total = data["meta"]["pagination"]["total"]

    except (KeyError, IndexError, TypeError) as exc:
        raise RuntimeError(
            "NHTSA API response did not contain "
            "the expected pagination data"
        ) from exc

    while True:
        try:
            recalls = data["results"][0]["recalls"]
            all_requested_recalls.extend(recalls)

            next_url = data["meta"]["pagination"]["nextUrl"]

        except (KeyError, IndexError, TypeError) as exc:
            raise RuntimeError(
                "NHTSA API response did not contain "
                "the expected pagination/recall data"
            ) from exc


        if next_url is None:
            break

        response = get_with_retry(next_url)
        data = get_response_json(response)

    # Validation for the total number of recalls
    if expected_total != len(all_requested_recalls):
        raise RuntimeError(
            f"Something went wrong while receiving recalls. "
            f"Expected {expected_total} "
            f"but received {len(all_requested_recalls)}"
        )

    campaign_numbers = []

    # Truthiness validation
    for recall in all_requested_recalls:
        campaign_number = recall.get("nhtsaCampaignNumber")

        if not campaign_number:
            raise RuntimeError(
                "NHTSA returned a recall without a campaign number"
            )

        campaign_numbers.append(campaign_number)

    # Duplicate validation
    if len(campaign_numbers) != len(set(campaign_numbers)):
        raise RuntimeError("NHTSA returned duplicate recalls")


    with open("recalls_database_api.json", "w", encoding="utf-8") as f:
        json.dump(
            all_requested_recalls,
            f,
            indent=4,
            ensure_ascii=False
        )

    return all_requested_recalls


def normalize_recall_data(all_recalls):
    normalized_recall_list = []

    try:

        for recall in all_recalls:
            current_normalized_recall = {
                "campaign_number": recall["nhtsaCampaignNumber"],
                "report_date": recall["reportReceivedDate"][:10],
                "manufacturer": recall["manufacturer"],
                "affected_units": (
                    recall["potentialNumberOfUnitsAffected"]
                ),
                "components": recall["components"],
                "associated_products": recall["associatedProducts"],
                "summary": recall["summary"],
                "consequence": recall["consequence"],
                "remedy": recall["correctiveAction"],
                "documents": recall["associatedDocuments"],
                "detail_url": (
                    f"https://www.nhtsa.gov/?nhtsaId="
                    f"{recall["nhtsaCampaignNumber"]}"
                ),
            }

            normalized_recall_list.append(current_normalized_recall)

    except KeyError as exc:
        raise RuntimeError(
            f"NHTSA recall data is missing expected field: {exc}"
        ) from exc

    return normalized_recall_list


def write_xlsx(normalized_recalls, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Recall data"

    # This list of tuples keeps the headers and dict keys
    # in corresponding order for the cell writing loop
    fields = [
        ("is_new", "New?"),
        ("campaign_number", "Campaign number"),
        ("report_date", "Report date"),
        ("manufacturer", "Manufacturer"),
        ("affected_units", "Affected units"),
        ("components", "Components"),
        ("associated_products", "Associated products"),
        ("summary", "Summary"),
        ("consequence", "Consequence"),
        ("remedy", "Remedy"),
        ("documents", "Documents"),
        ("detail_url", "Detail URL"),
    ]

    ws.append([display_name for key, display_name in fields])

    #Iterate over the recalls
    for i, recall in enumerate(normalized_recalls, start=2):

        # Iterate over each data field in the recall
        for j, (key, _) in enumerate(fields, start=1):
            value = recall[key]

            # The associated products needs different handling
            # to contain several
            if key == "associated_products":
                product_line = ""

                # Since it's a list of dicts, go over each dict
                for product_data in value:

                    product_line += (
                        f"{product_data["productMake"]} |"
                        f" {product_data["productModel"]} "
                        f"| {product_data["productYear"]}\n"
                    )

                products_cell = ws.cell(
                    row=i,
                    column=j,
                    value=product_line
                )

                products_cell.alignment = Alignment(
                    wrap_text=True,
                    vertical="top"
                )

            elif key == "documents":
                doc_line = ""

                for doc_data in value:
                    doc_line += f"{doc_data["fileName"]}\n"

                products_cell = ws.cell(
                    row=i,
                    column=j,
                    value=doc_line
                )

                products_cell.alignment = Alignment(
                    wrap_text=True,
                    vertical="top"
                )

            # The URL column has different formatting
            elif key == "detail_url":
                url_cell = ws.cell(row=i, column=j)
                url_cell.hyperlink = value
                url_cell.value = "Open recall"
                url_cell.font = Font(color="0563C1", underline="single")
                url_cell.alignment = Alignment(vertical="top")

            elif key == "is_new":

                current_cell = ws.cell(
                    row=i,
                    column=j,
                    value="Yes" if value else "No"
                )

                current_cell.alignment = Alignment(
                    horizontal="center",
                    vertical="top"
                )

                if value:

                    current_cell.font = Font(bold=True)
                    current_cell.fill = PatternFill(
                        start_color="C6EFCE",
                        end_color="C6EFCE",
                        fill_type="solid",
                    )

            elif key == "components":

                component_line = ""

                for component_data in value:
                    component_line += f"{component_data["name"]}\n"

                current_cell = ws.cell(
                    row=i,
                    column=j,
                    value=component_line
                )

                current_cell.alignment = Alignment(
                    wrap_text=True,
                    vertical="top"
                )

            elif key == "affected_units":
                current_cell = ws.cell(
                    row=i,
                    column=j,
                    value=value
                )

                current_cell.number_format = "#,##0"
                current_cell.alignment = Alignment(
                    wrap_text=True,
                    vertical="top"
                )

            else:
                current_cell = ws.cell(
                    row=i,
                    column=j,
                    value=value
                )

                current_cell.alignment = Alignment(
                    wrap_text=True,
                    vertical="top"
                )

    # Formatting the headers
    header_font = Font(size=13, bold=True, color="FFFFFF")
    header_fill = PatternFill(
        start_color="1F4E78",
        end_color="1F4E78",
        fill_type="solid"
    )

    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 25
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 30
    ws.column_dimensions["E"].width = 22
    ws.column_dimensions["F"].width = 24
    ws.column_dimensions["G"].width = 60
    ws.column_dimensions["H"].width = 45
    ws.column_dimensions["I"].width = 38
    ws.column_dimensions["J"].width = 45
    ws.column_dimensions["K"].width = 28
    ws.column_dimensions["L"].width = 16
    

    ws.freeze_panes = "E2"
    ws.auto_filter.ref = ws.dimensions
                    
    wb.save(output_path)


def get_with_retry(url, params=None):
    delay = 1

    for attempt in range(1, MAX_ATTEMPTS + 1):
        try:
            response = requests.get(
                url,
                params=params,
                timeout=30
            )

        except (requests.Timeout, requests.ConnectionError):
            if attempt == MAX_ATTEMPTS:
                raise

            time.sleep(delay)
            delay *= 2
            continue

        if response.status_code in RETRYABLE_STATUS_CODES:
            if attempt == MAX_ATTEMPTS:
                response.raise_for_status()

            time.sleep(delay)
            delay *= 2
            continue

        response.raise_for_status()
        return response


def get_response_json(response):
    try:
        return response.json()
    except requests.exceptions.JSONDecodeError as exc:
        raise RuntimeError(
            "NHTSA API returned a response that was not valid JSON"
        ) from exc


if __name__ == "__main__":
    get_recalls_api()