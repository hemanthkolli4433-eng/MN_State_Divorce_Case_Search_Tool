import os
import re
import time

from openpyxl import Workbook, load_workbook

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC


URL = "https://publicaccess.courts.state.mn.us/CaseSearch"

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# GitHub Actions does not have your Windows E:\ folder.
# So input/output are taken from the current repository folder by default.
# You can still override them locally using environment variables if needed.
INPUT_FILE = os.environ.get(
    "INPUT_FILE",
    os.path.join(BASE_DIR, "MN INPUT.txt")
)

OUTPUT_FILE = os.environ.get(
    "OUTPUT_FILE",
    os.path.join(BASE_DIR, "MN_State_Divorce_Case_Search_Tool_Output.xlsx")
)

STATE = "MN"
WAIT_TIME = 15

SAVE_EVERY = 5

CASE_TYPE_KEYWORDS = [
    "dissolution",
    "divorce",
    "annulment",
    "legal separation"
]

HEADERS = [
    "Sno",
    "State",
    "Input",
    "Case Number",
    "Case Title",
    "Case Type",
    "Date Filed",
    "Case Location",
    "Petitioner Name",
    "Petitioner Attorney Name",
    "Respondent Name",
    "Respondent Attorney Name"
]


def clean_text(value):
    if not value:
        return ""
    value = str(value).replace("\xa0", " ")
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def mask_proxy_url(proxy_url):
    """Hide proxy username/password in logs."""
    if not proxy_url:
        return ""

    return re.sub(r"(://)([^:@/]+):([^@/]+)@", r"\1***:***@", proxy_url)


def get_proxy_server():
    """
    Read optional proxy from environment variable.

    GitHub secret name: PROXY_SERVER
    Accepted examples:
      http://123.45.67.89:8080
      https://123.45.67.89:8080
      socks5://123.45.67.89:1080
      123.45.67.89:8080  -> auto-converted to http://123.45.67.89:8080

    For username/password proxies, prefer IP whitelist from your proxy provider.
    Chrome may not reliably accept username/password directly in --proxy-server.
    """
    proxy_server = os.environ.get("PROXY_SERVER", "").strip()

    if not proxy_server:
        return ""

    if "://" not in proxy_server:
        proxy_server = "http://" + proxy_server

    return proxy_server


def read_inputs(file_path):
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"Input text file not found: {file_path}")

    with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
        inputs = [line.strip() for line in f if line.strip()]

    if not inputs:
        raise ValueError("No case numbers found in input text file.")

    return inputs


def setup_excel():
    if os.path.exists(OUTPUT_FILE):
        wb = load_workbook(OUTPUT_FILE)
        ws = wb.active

        if ws.max_row < 1:
            ws.append(HEADERS)
            wb.save(OUTPUT_FILE)

    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "MN Cases"
        ws.append(HEADERS)
        wb.save(OUTPUT_FILE)

    return wb, ws


def save_excel(wb):
    try:
        wb.save(OUTPUT_FILE)

    except PermissionError:
        alt_file = os.path.join(
            os.getcwd(),
            f"MN_Case_Search_Output_{int(time.time())}.xlsx"
        )
        wb.save(alt_file)
        print(f"Excel file was open. Saved as: {alt_file}")


def js_click(driver, element):
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", element)
    driver.execute_script("arguments[0].click();", element)


def accept_if_available(driver):
    """
    Fast popup accept.
    Old code was sleeping 1-2 seconds every time.
    This version checks immediately and clicks only if popup is actually present.
    """
    try:
        buttons = driver.find_elements(By.ID, "tcModalAcceptBtn")

        if not buttons:
            return False

        btn = buttons[0]

        if btn.is_displayed() and btn.is_enabled():
            js_click(driver, btn)
            print("Terms popup accepted.")
            time.sleep(0.3)
            return True

    except Exception:
        pass

    return False


def case_type_matches(case_type):
    case_type = clean_text(case_type).lower()
    return any(keyword in case_type for keyword in CASE_TYPE_KEYWORDS)


def get_value_after_label(driver, container, label_text):
    try:
        script = """
        const container = arguments[0];
        const labelText = arguments[1].toLowerCase().replace(':','').trim();

        const spans = [...container.querySelectorAll('span')];

        for (let i = 0; i < spans.length; i++) {
            let text = (spans[i].innerText || '')
                .toLowerCase()
                .replace(':','')
                .trim();

            if (text === labelText) {
                for (let j = i + 1; j < spans.length; j++) {
                    let value = (spans[j].innerText || '').trim();

                    if (
                        value &&
                        !spans[j].classList.contains('sr-only') &&
                        value.toLowerCase().replace(':','').trim() !== labelText
                    ) {
                        return value;
                    }
                }
            }
        }

        return "";
        """
        return clean_text(driver.execute_script(script, container, label_text))

    except Exception:
        return ""

def open_site():
    options = Options()

    # Local manual run: visible Chrome.
    # GitHub Actions run: headless Chrome.
    if os.environ.get("GITHUB_ACTIONS") == "true":
        options.add_argument("--headless=new")
        options.add_argument("--window-size=1920,1080")
    else:
        options.add_argument("--start-maximized")
        options.add_experimental_option("detach", True)

    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-extensions")
    options.add_argument("--disable-popup-blocking")
    options.add_argument("--disable-notifications")
    options.add_argument("--log-level=3")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")

    # Optional proxy support.
    # Set environment variable PROXY_SERVER to use a proxy.
    # Example: http://123.45.67.89:8080
    proxy_server = get_proxy_server()
    if proxy_server:
        options.add_argument(f"--proxy-server={proxy_server}")
        print(f"Using proxy: {mask_proxy_url(proxy_server)}")
    else:
        print("No proxy configured. Running without proxy.")

    driver = webdriver.Chrome(options=options)
    driver.get(URL)

    WebDriverWait(driver, WAIT_TIME).until(
        EC.presence_of_element_located((By.TAG_NAME, "body"))
    )

    accept_if_available(driver)
    return driver


def click_case_number_tab(driver):
    accept_if_available(driver)

    tab = WebDriverWait(driver, WAIT_TIME).until(
        EC.element_to_be_clickable((By.ID, "MpaCaseSearchCaseNumberTypeTab"))
    )

    js_click(driver, tab)
    time.sleep(0.2)
    accept_if_available(driver)


def clear_and_enter_case_number(driver, case_number):
    accept_if_available(driver)

    box = WebDriverWait(driver, WAIT_TIME).until(
        EC.presence_of_element_located((By.ID, "CaseSearchNumber"))
    )

    driver.execute_script("""
        const box = arguments[0];
        const val = arguments[1];

        box.focus();
        box.value = val;

        box.dispatchEvent(new Event('input', {bubbles:true}));
        box.dispatchEvent(new Event('change', {bubbles:true}));
        box.dispatchEvent(new KeyboardEvent('keyup', {bubbles:true}));
    """, box, case_number)


def click_find(driver):
    accept_if_available(driver)

    btn = WebDriverWait(driver, WAIT_TIME).until(
        EC.element_to_be_clickable((By.ID, "btnCaseSearch"))
    )

    js_click(driver, btn)
    time.sleep(0.4)
    accept_if_available(driver)


def wait_for_results_or_no_results(driver):
    """
    Faster polling.
    Old code waited around 30 seconds with many popup sleeps.
    """
    end_time = time.time() + 15

    while time.time() < end_time:
        accept_if_available(driver)

        cards = driver.find_elements(By.CSS_SELECTOR, "div.card-body")
        links = driver.find_elements(By.CSS_SELECTOR, "a.mpa-case-search-results-btn")

        if cards or links:
            return True

        try:
            page_text = clean_text(driver.find_element(By.TAG_NAME, "body").text).lower()
            if "no results" in page_text or "no cases match" in page_text:
                return False
        except Exception:
            pass

        time.sleep(0.4)

    return False


def extract_result_case_type(card):
    text = clean_text(card.text)

    match = re.search(
        r"Case Type:\s*(.*?)(?:Case Location:|Judicial Officer:|Case Status:|$)",
        text,
        re.IGNORECASE
    )

    if match:
        return clean_text(match.group(1))

    return ""


def open_matching_detail(driver):
    accept_if_available(driver)

    cards = driver.find_elements(By.CSS_SELECTOR, "div.card-body")

    for card in cards:
        case_type = extract_result_case_type(card)

        if case_type_matches(case_type):
            try:
                link = card.find_element(By.CSS_SELECTOR, "a.mpa-case-search-results-btn")
                js_click(driver, link)

                WebDriverWait(driver, WAIT_TIME).until(
                    EC.presence_of_element_located((By.ID, "CaseInformation"))
                )

                accept_if_available(driver)
                return True

            except Exception:
                continue

    return False


def extract_case_information(driver):
    accept_if_available(driver)

    data = {
        "Case Number": "",
        "Case Title": "",
        "Case Type": "",
        "Date Filed": "",
        "Case Location": ""
    }

    section = WebDriverWait(driver, WAIT_TIME).until(
        EC.presence_of_element_located((By.ID, "CaseInformation"))
    )

    data["Case Number"] = get_value_after_label(driver, section, "Case Number:")
    data["Case Title"] = get_value_after_label(driver, section, "Case Title:")
    data["Case Type"] = get_value_after_label(driver, section, "Case Type:")
    data["Date Filed"] = get_value_after_label(driver, section, "Date Filed:")
    data["Case Location"] = get_value_after_label(driver, section, "Case Location:")

    return data


def extract_parties(driver):
    accept_if_available(driver)

    parties = {
        "Petitioner Name": "",
        "Petitioner Attorney Name": "",
        "Respondent Name": "",
        "Respondent Attorney Name": ""
    }

    try:
        party_section = WebDriverWait(driver, WAIT_TIME).until(
            EC.presence_of_element_located((By.ID, "PartyInformation"))
        )

        items = party_section.find_elements(
            By.CSS_SELECTOR,
            ".mpa-case-details-party-item"
        )

        for item in items:
            columns = item.find_elements(By.CSS_SELECTOR, ".col-12.col-md-6")

            if not columns:
                continue

            left_col = columns[0]
            left_spans = left_col.find_elements(By.CSS_SELECTOR, "span")

            role = ""
            name = ""

            for sp in left_spans:
                txt = clean_text(sp.text)
                cls = sp.get_attribute("class") or ""

                if txt.lower() in ["petitioner", "respondent"]:
                    role = txt.lower()
                    continue

                if role and "mpa-text-semi-bold" in cls and txt:
                    if txt.lower() not in ["petitioner", "respondent"]:
                        name = txt
                        break

            attorney = ""

            if len(columns) > 1:
                attorney_spans = columns[1].find_elements(
                    By.CSS_SELECTOR,
                    "ul.mpa-attorney-list li span"
                )

                attorney_names = [
                    clean_text(a.text)
                    for a in attorney_spans
                    if clean_text(a.text)
                ]

                attorney = "; ".join(attorney_names)

            if role == "petitioner":
                parties["Petitioner Name"] = name
                parties["Petitioner Attorney Name"] = attorney

            elif role == "respondent":
                parties["Respondent Name"] = name
                parties["Respondent Attorney Name"] = attorney

    except Exception:
        pass

    return parties


def go_back_to_search(driver):
    """
    Reloading the search page is safer for this site.
    Kept same logic, but reduced extra waits.
    """
    driver.get(URL)

    WebDriverWait(driver, WAIT_TIME).until(
        EC.presence_of_element_located((By.TAG_NAME, "body"))
    )

    accept_if_available(driver)

    WebDriverWait(driver, WAIT_TIME).until(
        EC.presence_of_element_located((By.ID, "MpaCaseSearchCaseNumberTypeTab"))
    )

    click_case_number_tab(driver)


def get_next_sno(ws):
    if ws.max_row <= 1:
        return 1

    max_sno = 0

    for row in range(2, ws.max_row + 1):
        value = ws.cell(row=row, column=1).value

        try:
            value = int(value)
            if value > max_sno:
                max_sno = value
        except Exception:
            continue

    return max_sno + 1


def main():
    print("Starting MN State Divorce Case Search Tool - FAST VERSION...")

    inputs = read_inputs(INPUT_FILE)

    print(f"Input file loaded: {INPUT_FILE}")
    print(f"Total input case numbers: {len(inputs)}")

    driver = open_site()

    wb, ws = setup_excel()
    sno = get_next_sno(ws)

    click_case_number_tab(driver)

    unsaved_count = 0

    for index, case_input in enumerate(inputs, start=1):
        print(f"[{index}/{len(inputs)}] Searching: {case_input}")

        try:
            accept_if_available(driver)

            clear_and_enter_case_number(driver, case_input)
            click_find(driver)

            has_results = wait_for_results_or_no_results(driver)

            if not has_results:
                print(f"No results: {case_input}")
                go_back_to_search(driver)
                continue

            opened = open_matching_detail(driver)

            if not opened:
                print(f"Skipped, case type keyword not matched: {case_input}")
                go_back_to_search(driver)
                continue

            case_info = extract_case_information(driver)

            if not case_type_matches(case_info["Case Type"]):
                print(f"Skipped detail page, case type keyword not matched: {case_input}")
                go_back_to_search(driver)
                continue

            parties = extract_parties(driver)

            row = [
                sno,
                STATE,
                case_input,
                case_info["Case Number"],
                case_info["Case Title"],
                case_info["Case Type"],
                case_info["Date Filed"],
                case_info["Case Location"],
                parties["Petitioner Name"],
                parties["Petitioner Attorney Name"],
                parties["Respondent Name"],
                parties["Respondent Attorney Name"]
            ]

            ws.append(row)

            print(f"Saved in memory: {case_info['Case Number']}")

            sno += 1
            unsaved_count += 1

            if unsaved_count >= SAVE_EVERY:
                save_excel(wb)
                print(f"Excel saved after {SAVE_EVERY} records.")
                unsaved_count = 0

            go_back_to_search(driver)

        except Exception as e:
            print(f"Error for {case_input}: {e}")

            save_excel(wb)
            unsaved_count = 0

            try:
                go_back_to_search(driver)
            except Exception:
                driver.get(URL)
                time.sleep(2)
                accept_if_available(driver)
                try:
                    click_case_number_tab(driver)
                except Exception:
                    pass

    save_excel(wb)

    print("Completed. All records completed.")
    print(f"Output saved at: {OUTPUT_FILE}")

    if os.environ.get("GITHUB_ACTIONS") == "true":
        try:
            driver.quit()
        except Exception:
            pass


if __name__ == "__main__":
    main()