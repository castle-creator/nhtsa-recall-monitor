from datetime import datetime, timedelta

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select, WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

import json
import re
import time


def scrape_recalls(start_date=None, end_date=None):

    if start_date is None and end_date is None:
        end_date = datetime.now()
        start_date = end_date - timedelta(days=21)
    elif start_date is None and end_date is not None:
        start_date = end_date - timedelta(days=21)
    elif start_date is not None and end_date is None:
        end_date = datetime.now()
    # elif start_date is not None and end_date is not None:
    #     start_date = datetime(start_date)
    #     end_date = datetime(end_date)

    start_date_str = start_date.strftime("%m/%d/%Y")
    end_date_str = end_date.strftime("%m/%d/%Y")

    dynamic_date_range = f"{start_date_str} - {end_date_str}"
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

        # NOTE: Does this go here?
        #       Yes, it can. All good
        wait = WebDriverWait(driver, 10)

        # NOTE: Store selectors separately later

        set_search(driver, wait, dynamic_date_range, set_product_type=True)

        all_recall_data = []

        all_recall_data = check_split_date(
            driver,
            wait,
            all_recall_data,
            start_date,
            end_date
        )

        # all_recall_data, next_page = get_recall_data(driver, wait, all_recall_data)

        # while next_page:
        #     print("\n\nFound a new page. Getting to it\n\n")
        #     load_next_page(driver, wait)
        #     all_recall_data, next_page = get_recall_data(driver, wait, all_recall_data)
        
        with open("recalls_database.json", "w", encoding="utf-8") as f:
            json.dump(all_recall_data, f, indent=4, ensure_ascii=False)

    finally:
        driver.quit()


def set_search(driver, wait, dynamic_date_range, set_product_type=False):

    print(f"Setting date range {dynamic_date_range}")

    if set_product_type:
        # Old recall element to check staleness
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

    # Old recall element to check staleness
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
        campaign_number_match = re.search(r"[A-Z0-9]+", data_bs_target)

        if campaign_number_match is not None:
            campaign_number = campaign_number_match.group()
            print(f"Campaign number: {campaign_number}")

        current_recall["campaign_number"] = campaign_number

        # Getting the date
        date_span = recall.find_element(
            By.CSS_SELECTOR, "span.date-field"
        )
        report_date = date_span.text
        print(f"Report date: {report_date}")

        cont_div_selector = f"div#safety-issue-{campaign_number}-recalls"

        current_recall["date"] = report_date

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

    next_arrow = wait.until(
        EC.visibility_of_element_located(
            (By.CSS_SELECTOR, "button.link-arrow")
        )
    )

    if next_arrow.is_enabled():
        next_page = True
    else:
        next_page = False

    return all_recall_data, next_page

def load_next_page(driver, wait):
    old_first = wait.until(
        EC.presence_of_element_located(
            (By.CSS_SELECTOR, "button.nhtsa-issue-heading")
        )
    )

    next_arrow = wait.until(
        EC.element_to_be_clickable(
            (By.CSS_SELECTOR, "button.link-arrow")
        )
    )

    next_arrow.click()

    wait.until(EC.staleness_of(old_first))

    return

def check_split_date(driver, wait, all_recall_data, start_date, end_date):
    results_container = wait.until(
        EC.visibility_of_element_located(
            (By.CSS_SELECTOR, "div.safety-issue-search.max-width.mx-auto")
        )
    )

    results_num_container = wait.until(
        EC.presence_of_element_located(
            (By.CSS_SELECTOR, "div.pt-4.pb-2")
        )
    )

    results_text = results_num_container.get_attribute("innerText")
    res_num_match = re.search(r"\d+", results_text)

    if res_num_match is not None:
        search_res_num = int(res_num_match.group())
    else:
        pass

    print(search_res_num)

    if search_res_num <= 50:
        all_recall_data, next_page = get_recall_data(driver, wait, all_recall_data)
        return all_recall_data
    else:
        total_days = (end_date - start_date).days + 1
        left_size = total_days // 2
        left_end = start_date + timedelta(days=left_size - 1)
        left_end_str = left_end.strftime("%m/%d/%Y")
        right_start = left_end + timedelta(days=1)
        right_start_str = right_start.strftime("%m/%d/%Y")

        start_date_str = start_date.strftime("%m/%d/%Y")
        end_date_str = end_date.strftime("%m/%d/%Y")

        print(f"First: {start_date} - {left_end}")
        print(f"Second: {right_start} - {end_date}")

        set_search(driver, wait, f"{start_date_str} - {left_end_str}")

        print("Left range search set")

        all_recall_data = check_split_date(
            driver,
            wait,
            all_recall_data,
            start_date,
            left_end
        )

        set_search(driver, wait, f"{right_start_str} - {end_date_str}")

        print("Right range search set")

        all_recall_data = check_split_date(
            driver,
            wait,
            all_recall_data,
            right_start,
            end_date
        )

        return all_recall_data


if __name__ == "__main__":
    scrape_recalls()