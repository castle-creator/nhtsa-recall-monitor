from datetime import datetime, timedelta

from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select, WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

import json
import openpyxl
import re


MAX_RESULTS = 50

def scrape_recalls(start_date=None, end_date=None):

    if start_date is None and end_date is None:
        end_date = datetime.now()
        start_date = end_date - timedelta(days=6)

    elif start_date is None and end_date is not None:
        start_date = end_date - timedelta(days=6)

    elif start_date is not None and end_date is None:
        end_date = datetime.now()

    dynamic_date_range = format_date_range(start_date, end_date)

    print(dynamic_date_range)

    options = Options()

    # NOTE: Uncomment this line later, when it's all working
    # options.add_argument("--headless=new")

    options.add_argument("--start-maximized")

    driver = webdriver.Chrome(options=options)

    try:
        driver.get("https://www.nhtsa.gov/search-safety-issues")

        print(driver.title)
        print(driver.current_url)

        wait = WebDriverWait(driver, 10)

        # NOTE: Store selectors separately later

        set_search(
            driver,
            wait,
            dynamic_date_range,
            set_product_type=True
        )

        all_recall_data = []

        all_recall_data = check_split_date(
            driver,
            wait,
            all_recall_data,
            start_date,
            end_date
        )

        write_xlsx(all_recall_data, "nhtsa_recall_report.xlsx")
        
        with open("recalls_database.json", "w", encoding="utf-8") as f:
            json.dump(all_recall_data, f, indent=4, ensure_ascii=False)

    finally:
        driver.quit()


def set_search(
        driver,
        wait,
        dynamic_date_range,
        set_product_type=False
    ):

    print(f"Setting date range to {dynamic_date_range}")

    if set_product_type:
        # Old recall element to check staleness
        # after product type has been set.
        old_first = wait.until(
            EC.presence_of_element_located(
                (By.CSS_SELECTOR, "button.nhtsa-issue-heading")
            )
        )

        # Set product type
        pt_element = wait.until(
            EC.element_to_be_clickable(
                (By.ID, "product-type")
            )
        )
        
        pt_dropdown = Select(pt_element)
        pt_dropdown.select_by_visible_text("Vehicles")

        wait.until(EC.staleness_of(old_first))

    # Old recall element to check staleness after the date range has been set.
    old_first = wait.until(
        EC.presence_of_element_located(
            (By.CSS_SELECTOR, "button.nhtsa-issue-heading")
        )
    )

    # Set date range
    date_element = wait.until(
        EC.element_to_be_clickable(
            (By.ID, "date")
        )
    )

    driver.execute_script(
        """
        const inputElement = arguments[0];
        const newValue = arguments[1];
        
        // 1. Get the underlying native setter from the HTML input element prototype
        const nativeSetter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value').set;
        
        // 2. Call the native setter directly on our target element to bypass React's interception hook
        nativeSetter.call(inputElement, newValue);
        
        // 3. Dispatch a bubbling input event so React's event system detects the change and updates state
        const inputEvent = new Event('input', { bubbles: true });
        inputElement.dispatchEvent(inputEvent);
        
        // 4. Dispatch a change event for standard backend or form handling logic
        const changeEvent = new Event('change', { bubbles: true });
        inputElement.dispatchEvent(changeEvent);
        """,
        date_element,
        dynamic_date_range
    )

    print(f"Date element date: {date_element.get_attribute("value")}")

    wait.until(EC.staleness_of(old_first))
    print("Element is stale now. Proceeding")

    return

def get_recall_data(driver, wait, all_recall_data):
    recall_list = wait.until(
        EC.visibility_of_all_elements_located(
            (By.CSS_SELECTOR, "button.nhtsa-issue-heading")
        )
    )

    current_recall = {}

    for recall in recall_list:

        # Getting the campaign number
        data_bs_target = recall.get_attribute("data-bs-target")

        if not data_bs_target:
            print("Recall has no data-bs-target attribute. Skipping.")
            continue

        campaign_number_match = re.search(
            r"safety-issue-([A-Z0-9]+)-recalls", data_bs_target
        )

        if campaign_number_match is not None:
            campaign_number = campaign_number_match.group(1)
            print(f"Campaign number: {campaign_number}")

        else:
            print(f"Could not find a numeric match for campaign number "
                  f"in {data_bs_target}. Skipping.")
            continue

        current_recall["campaign_number"] = campaign_number

        # Getting the date
        date_span = recall.find_element(
            By.CSS_SELECTOR, "span.date-field"
        )
        report_date = date_span.text
        print(f"Report date: {report_date}")

        cont_div_selector = f"div#safety-issue-{campaign_number}-recalls"

        current_recall["report date"] = report_date

        # Getting the manufacturer
        container_div = driver.find_element(
            By.CSS_SELECTOR, cont_div_selector
        )

        manufacturer_p = container_div.find_element(
            By.XPATH, ".//strong[text()='Manufacturer']/.."
        )

        manufacturer = manufacturer_p.get_attribute("innerText").replace("Manufacturer", "").strip()
        print(f"Manufacturer: {manufacturer}")

        current_recall["manufacturer"] = manufacturer

        # Getting make, model, and year
        partial_id_selector = f"div[id^='associated-products-{campaign_number}']"
        table_container_div = container_div.find_element(
            By.CSS_SELECTOR, partial_id_selector
        )

        assoc_prod_rows = table_container_div.find_elements(
            By.CSS_SELECTOR, "tbody tr"
        )

        associated_products = []

        for row in assoc_prod_rows:
            cells = row.find_elements(By.CSS_SELECTOR, "td")

            if len(cells) >= 3:
                current_product = {}
                current_product["make"] = cells[0].get_attribute("innerText").strip()
                current_product["model"] = cells[1].get_attribute("innerText").strip()
                current_product["year"] = cells[2].get_attribute("innerText").strip()                

                associated_products.append(current_product)

        print(f"Associated products: \n {associated_products}")

        current_recall["associated products"] = associated_products

        # Getting the afected components
        components_p = container_div.find_element(
            By.XPATH, ".//strong[text()='Components']/.."
        )

        components = components_p.get_attribute("innerText").replace("Components", "").strip()
        print(f"Affected components: {components}")

        current_recall["components"] = components

        # Getting the summary
        summary_label = container_div.find_element(
            By.XPATH, ".//strong[text()='Summary']"
        )

        summary_p = summary_label.find_element(By.XPATH, "../following-sibling::p[1]")
        summary = summary_p.get_attribute("innerText").strip()
        print(f"Recall summary:\n{summary}")

        current_recall["summary"] = summary

        # Getting the remedy
        remedy_label = container_div.find_element(
            By.XPATH, ".//strong[text()='Remedy']"
        )

        remedy_p = remedy_label.find_element(By.XPATH, "../following-sibling::p[1]")
        remedy = remedy_p.get_attribute("innerText").strip()
        print(f"Remedy:\n{remedy}")

        current_recall["remedy"] = remedy

        detail_url = f"https://www.nhtsa.gov/?nhtsaId={campaign_number}"

        current_recall["detail url"] = detail_url
        all_recall_data.append(current_recall)
        current_recall = {}

    return all_recall_data


def check_split_date(
        driver,
        wait,
        all_recall_data,
        start_date,
        end_date
    ):

    results_num_container = wait.until(
        EC.presence_of_element_located(
            (By.CSS_SELECTOR, "div.pt-4.pb-2")
        )
    )

    results_text = results_num_container.get_attribute("innerText")
    res_num_match = re.search(r"\d+", results_text)

    date_range = format_date_range(start_date, end_date)

    if res_num_match is not None:
        search_res_num = int(res_num_match.group())
    elif res_num_match is None:
        raise RuntimeError(
            f"Could not determine number of search results "
            f"for date range {date_range}. "
            f"Received text: {results_text!r}"
        )

    print(f"Found {search_res_num} search results for {date_range}")

    if 0 < search_res_num <= MAX_RESULTS:
        all_recall_data = get_recall_data(driver, wait, all_recall_data)
        return all_recall_data

    elif search_res_num <= 0:
        print(f"Found 0 search results for date range: {date_range}")
        return all_recall_data

    elif (search_res_num > MAX_RESULTS
          and start_date.date() == end_date.date()):
        
        raise RuntimeError(
            f"{search_res_num} recalls found on a signle day; "
            "date range cannot be split further."
        )
    
    else:
        total_days = (end_date - start_date).days + 1
        left_size = total_days // 2
        left_end = start_date + timedelta(days=left_size - 1)
        right_start = left_end + timedelta(days=1)

        left_date_range = format_date_range(start_date, left_end)

        print(f"First: {start_date} - {left_end}")
        print(f"Second: {right_start} - {end_date}")

        set_search(driver, wait, left_date_range)
        print("Left range search set")

        all_recall_data = check_split_date(
            driver,
            wait,
            all_recall_data,
            start_date,
            left_end
        )

        right_date_range = format_date_range(right_start, end_date)
        set_search(driver, wait, right_date_range)
        print("Right range search set")

        all_recall_data = check_split_date(
            driver,
            wait,
            all_recall_data,
            right_start,
            end_date
        )

        return all_recall_data

def format_date_range(start_date, end_date):
    start_date_str = start_date.strftime("%m/%d/%Y")
    end_date_str = end_date.strftime("%m/%d/%Y")

    return f"{start_date_str} - {end_date_str}"


def write_xlsx(all_recall_data, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Recall data"

    headers = [
        "Campaign number",
        "Report date",
        "Manufacturer",
        "Associated products",
        "Components",
        "Summary",
        "Remedy",
        "Detail URL",
    ]

    ws.append(headers)

    # Iterate over the recalls
    for i, recall in enumerate(all_recall_data):

        # Iterate over each data field in the recall
        for j, header in enumerate(recall.keys()):

            # The associated products needs different handling
            # to contain several
            if header == "associated products":

                product_line = ""

                # Since it's a list of dicts, go over each dict
                for product_data in recall[header]:

                    # For each dict, get all the data in a single line
                    for m, key in enumerate(product_data.keys()):
                        if m < len(product_data.keys()) - 1:
                            product_line += f"{product_data[key]} | "
                        else:
                            product_line += f"{product_data[key]}\n"

                products_cell = ws.cell(
                    row=i+2,
                    column=j+1,
                    value=product_line
                )

                products_cell.alignment = Alignment(
                    wrap_text=True,
                    vertical="top"
                )

            # The URL column has different formatting
            elif header == "detail url":
                url_cell = ws.cell(row=i+2, column=j+1,)
                url_cell.hyperlink = recall[header]
                url_cell.value = recall[header]
                url_cell.font = Font(color="0563C1", underline="single")

            else:
                current_cell = ws.cell(
                    row=i+2,
                    column=j+1,
                    value=recall[header]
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

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 25
    ws.column_dimensions["C"].width = 40
    ws.column_dimensions["D"].width = 60
    ws.column_dimensions["E"].width = 50
    ws.column_dimensions["F"].width = 80
    ws.column_dimensions["G"].width = 80
    ws.column_dimensions["H"].width = 50

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
                   
    wb.save(output_path)