#####################  Reselection Bot  ###################################
#####################  Trial Version ###################################
#####################  Created by Isabella Westlauer  #####################
#####################  September 26, 2024  ################################
#####################  Updated July 31, 2025  ##########################
#cleaning up

# note: search for idre_options to change the preferred IDRE
# note: to run start in terminal and enter source myenv/bin/activate, then python3 ReselectionTest11.py

# TODO: put output log in Box

import msal
import requests
from datetime import datetime, timezone, timedelta
from bs4 import BeautifulSoup
import os
import re
import csv
import time
import json
import pytz
import shutil
from selenium import webdriver
from selenium.common import TimeoutException, ElementClickInterceptedException, StaleElementReferenceException, NoSuchElementException
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.remote.webelement import WebElement
from webdriver_manager.chrome import ChromeDriverManager
import logging
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from boxsdk import Client, OAuth2
import json
import platform
import traceback
from logging.handlers import TimedRotatingFileHandler

token_expiration_time = None # Global variable to track token expiration
token_refresh_margin = 300  # Refresh token 5 minutes before expiration
last_report_date = None  # Global variable to track the last report generation date


HEADLESS = True
SLEEP_TIME = 180 #seconds
LATE_SLEEP_TIME = 30 #seconds
OUTPUT_FILE = 'reselection.csv'
OUTPUT_PATH = os.path.join(os.path.expanduser('~'), 'Documents', OUTPUT_FILE)
NUM_HOURS = 1

class JsonFormatter(logging.Formatter):
    def format(self, record):
        log_record = {
            "timestamp": datetime.utcfromtimestamp(record.created).isoformat() + "Z",
            "level": record.levelname,
            "message": record.getMessage()
        }
        return json.dumps(log_record)

with open('secrets.json', 'r') as token_file:
    tokens = json.load(token_file)

# Microsoft Graph API credentials
CLIENT_ID = tokens['msal_client_id']
TENANT_ID = tokens['msal_tenant_id']
AUTHORITY_URL = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPES = ["Mail.Read"]

options = Options() # Create ChromeOptions object
options.add_argument("--disable-gpu")
options.add_argument("--window-size=1920x1080")
if HEADLESS == True: options.add_argument("--headless")
# Disable images, CSS, and JavaScript
prefs = {
    "profile.managed_default_content_settings.images": 2,
    "profile.managed_default_content_settings.stylesheets": 2,
    "profile.managed_default_content_settings.javascript": 1
}
options.add_experimental_option("prefs", prefs)

if platform.system() == 'Windows':
    CACHE_FILE = 'token_cache.bin'
    DRIVER_PATH = r"C:/Drivers/chromedriver-win64/chrome.exe"
    service = Service(ChromeDriverManager().install())
    LOG_FILE = "/home/orthomed2/Documents/Reselection/reselection-bot.log"  # More on this below
else:
    CACHE_FILE = 'token_cache.bin'
    DRIVER_PATH = "/usr/bin/chromedriver"
    options.binary_location = "/usr/bin/chromium-browser"
    service = Service(DRIVER_PATH)
    LOG_FILE = "/home/orthomed2/Documents/Reselection/reselection-bot.log"
 # More on this below
LOG_FILE= "/home/orthomed2/Documents/Reselection/test_rotation.log/reselection-bot.log"
os.makedirs(os.path.dirname(LOG_FILE),exist_ok=True)
# Reuse the existing logger
logger = logging.getLogger("ReselectionLogger")
logger.setLevel(logging.INFO)
logger.propagate = False
if logger.hasHandlers():
   logger.handlers.clear()
handler = TimedRotatingFileHandler(
    LOG_FILE,
    when="M",
    interval=5,
    backupCount=7,
    utc=True
    
)
#formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
json_formatter = JsonFormatter()
handler.setFormatter(json_formatter)
logger.addHandler(handler)
"""for i in range(10):
    logger.info(f"Log entry {i}")
    time.sleep(30)"""

driver = webdriver.Chrome(service=service, options=options) # Pass the options to the WebDriver
# BoxTest
def save_tokens(access_token, refresh_token):
    with open('secrets.json', 'w') as token_file:
        json.dump({'access_token': access_token, 'refresh_token': refresh_token}, token_file)


# app is reselection bot app in Box Developers
# https://app.box.com/developers/console/app/2291969/configuration
# OAuth2 object with token refresh handling
oauth2 = OAuth2(
    client_id=tokens['box_client_id'],
    client_secret=tokens['box_client_secret'],
    access_token=tokens['box_access_token'],
    refresh_token=tokens['box_refresh_token'],
    store_tokens=save_tokens
)

client = Client(oauth2)

# Box folder = All Files > Reselection
folder_id = '286541550336'
today = datetime.today().strftime('%Y-%m-%d')
# EndBoxTest

def get_access_token():
    '''Get msal access token using
    public client application
    and save in cache'''

    global token_expiration_time
    # Create a token cache file if it doesn't exist
    cache = msal.SerializableTokenCache()
    if os.path.exists(CACHE_FILE):
        cache.deserialize(open(CACHE_FILE, "r").read())
    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY_URL, token_cache=cache)

    # Try to get a token silently from cache
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])
        if result:
            # Calculate token expiration time as current time + expires_in
            token_expiration_time = time.time() + result['expires_in']  # Convert expires_in to absolute timestamp
            print(f"Access token acquired silently. Token expires at: {datetime.fromtimestamp(token_expiration_time)}")
            return result['access_token']

            # If no token available, or the token has expired, start the device code flow
    print("Silent token acquisition failed or token expired. Starting device code flow...")
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        raise ValueError(f"Failed to create device flow. Error: {flow}")
    # Show the message for the user to sign in at https://microsoft.com/devicelogin and enter the user_code
    print(flow["message"])
    result = app.acquire_token_by_device_flow(flow)
    if 'access_token' in result:
        # Save the cache back to the file after successful authentication
        if cache.has_state_changed:
            open(CACHE_FILE, "w").write(cache.serialize())
            # Calculate token expiration time
        token_expiration_time = time.time() + result['expires_in']  # Convert expires_in to absolute timestamp
        print(
            f"New access token acquired via device code flow. Token expires at: {datetime.fromtimestamp(token_expiration_time)}")
        return result['access_token']
    else:
        raise Exception(f"Authentication failed: {result.get('error_description', 'Unknown error')}")

def refresh_access_token_if_needed():
    global token_expiration_time
    current_time = time.time()
    # Check if the token is about to expire, within the defined margin
    if token_expiration_time and (token_expiration_time - current_time) <= token_refresh_margin:
        print("Access token is expired or about to expire, refreshing...")
        return get_access_token()  # Refresh the token if it’s near expiration
    return None  # No refresh needed

def fetch_emails(token):
    try:
        new_token = refresh_access_token_if_needed()
        if new_token:
            token = new_token
        emails = get_emails_from_last_24_hours(token)
        return emails
    except requests.exceptions.RequestException as e:
        if e.response and e.response.status_code == 401:
            print("Token expired or invalid, refreshing token...")
            token = get_access_token()  # Acquire new token and retry
            emails = get_emails_from_last_24_hours(token)
            return emails
        else:
            raise e

def get_emails_from_last_24_hours(access_token):
    print("Checking reselections inbox for the last 100 hours...")

    now = datetime.now(timezone.utc)
    twenty_four_hours_ago = now - timedelta(hours=NUM_HOURS)
    # Correctly format the DateTimeOffset for Microsoft Graph API (ISO 8601 with 'Z' for UTC)
    twenty_four_hours_ago_iso = twenty_four_hours_ago.strftime('%Y-%m-%dT%H:%M:%SZ')
    # Graph API endpoint for fetching messages, starting with the first page
    url = f"https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages?$filter=receivedDateTime ge {twenty_four_hours_ago_iso}&$count=true"
    headers = {
        'Authorization': f'Bearer {access_token}',
        'Content-Type': 'application/json'
    }

    emails = []
    next_link = url

    # Loop through pages of results if there are more than one page
    while next_link:
        response = requests.get(next_link, headers=headers, timeout=120)

        if response.status_code == 200:
            data = response.json()
            emails.extend(data.get('value', []))  # Add the emails from the current page

            # Check if there's a next page
            next_link = data.get('@odata.nextLink', None)
        else:
            print(f"Error fetching emails: {response.status_code} - {response.text}")
            return []

    print(f"Total emails found: {len(emails)}")
    return emails

def extract_email_data(email):
    body = email.get('body', {}).get('content', '')
 
    dispute_number = extract_disp_num(body)
    due_date = extract_response_due_date(body)
    form_link = extract_form_link(body)
    selected_idre = extract_idre(body)
    #payor = extract_payor(body)

    return {
        'dispute_number': dispute_number,
        'due_date': due_date,
        'form_link': form_link,
        'selected_idre': selected_idre
    }

def extract_disp_num(text):
    # Extract the number following 'DISP#: ' and format it as 'DISP-12345'
    match = re.search(r'DISP-\s*(\d+)', text)
    return f"DISP-{match.group(1)}" if match else "dispute number not found"

def extract_idre(text):
    idre_short_names = [
        "C2C Innovative Solutions",
        "EdiPhy Advisors",
        "Federal Hearings and Appeals Services",
        "iMPROve Health",
        "Keystone Peer Review Organization",
        "Maximus Federal Services",
        "MCMC Services",
        "Medical Evaluators of Texas",
        "National Medical Reviews",
        "Network Medical Review Company",
        "ProPeer Resources",
        "Provider Resources",
        "Island Peer Review Organization"
    ]

    for name in idre_short_names:
        if re.search(re.escape(name), text, re.IGNORECASE):
            return name

    return "No IDRE found"

def extract_form_link(html):
    if html:
        soup = BeautifulSoup(html, 'html.parser')
        # Look for an anchor tag with the text or pattern matching the form link
        link = soup.find('a', string=re.compile(r'IDR Entity Reselection Response', re.IGNORECASE))
        if link and link.get('href'):
            form_link = link['href']
            return form_link
    return "Not found"

def extract_response_due_date(text):
    match = re.search(
        r'(If we don’t receive a response from you by'
        r'|Please complete the IDR Entity Reselection Response (?:web )?form by'
        r'|a new certified IDR entity needs to be selected for this dispute no later than)'
        r'\s*(?:<b>)?(\d{1,2}/\d{1,2}/\d{4})(?:</b>)?',
        text
    )
    return match.group(2) if match else "Not found"

def update_status_for_confirmation_email(dispute_number):
    """Update the status to 'Confirmed' for the given dispute number if the confirmation email is received."""
    file_path = os.path.join(os.path.expanduser('~'), 'Documents', OUTPUT_FILE)

    with open(OUTPUT_PATH, mode='r', newline='', encoding='utf-8') as file:
        reader = list(csv.DictReader(file)) # Read existing data from the CSV file

    row_found = False
    for i, row in enumerate(reader):
        # Find the row with the matching dispute number and status 'Completed'
        if row['DISP#'] == dispute_number and row['Status'] == 'Completed':
            reader[i]['Status'] = 'Confirmed'
            row_found = True
            # logging.info(f"Status updated to 'Confirmed' for DISP#: {dispute_number}")
            break

    if row_found: # Write the updated data back to the CSV file
        with open(file_path, mode='w', newline='', encoding='utf-8') as file:
            writer = csv.DictWriter(file, fieldnames=reader[0].keys())
            writer.writeheader()
            writer.writerows(reader)

def process_confirmation_email(email):
    """Process the confirmation email and update the status in the CSV."""
    subject = email.get('subject', '')

    # Check if the email subject indicates a confirmation
    if "Your IDR Entity Reselection Response form has been received" in subject:
        body = email.get('body', {}).get('content', '')
        dispute_number = extract_disp_num(body)  # Extract the DISP# from the email body
        if dispute_number != "Not found":
            update_status_for_confirmation_email(dispute_number)
        else:
            logging.warning("DISP# not found in confirmation email.")

def read_existing_emails():
    """Reads the existing CSV file
    and returns a set of tuples
    (dispute_number, received_time)."""
    if not os.path.exists(OUTPUT_PATH):
        return set()

    existing_emails = set()
    with open(OUTPUT_PATH, mode='r', newline='', encoding='utf-8') as file:
        reader = csv.reader(file)
        next(reader)  # Skip header
        for row in reader:
            if len(row) >= 2:
                dispute_number = row[0]
                received_time = row[1]
                existing_emails.add((dispute_number, received_time))
    return existing_emails

def write_emails_to_csv(emails):
    home_directory = os.path.expanduser('~')
    emails_directory = os.path.join(home_directory, 'Documents')

    if not os.path.exists(emails_directory):
        os.makedirs(emails_directory)

    file_path = os.path.join(emails_directory, OUTPUT_FILE)
    local_timezone = pytz.timezone('US/Central')

    # Read existing emails (dispute number and received time) from the CSV
    existing_emails = read_existing_emails()

    # Open the CSV in append mode ('a') to add new emails
    with open(file_path, mode='a', newline='', encoding='utf-8') as file:
        writer = csv.writer(file)

        # Write the header if the file is new or empty
        # Headers are for data pulled from emails
        if os.stat(file_path).st_size == 0:
            writer.writerow(['DISP#', 'Email Received', 'Response Due', 'Form Link', 'Alternative IDRE', 'Status'])

        for email in emails:
            subject = email.get('subject', 'No Subject')
            received_time = email.get('receivedDateTime')
            email_data = extract_email_data(email)

            # Check if the email is a confirmation email
            if "Your IDR Entity Reselection Response form has been received" in subject:
                # logging.info(f"Processing confirmation email for {email_data['dispute_number']}")
                process_confirmation_email(email)  # Update status for confirmation
                continue  # Skip appending the confirmation email to avoid duplicates

            if received_time: # Convert received time to a more readable format with local timezone
                received_time_utc = datetime.strptime(received_time, '%Y-%m-%dT%H:%M:%SZ')
                received_time_utc = pytz.utc.localize(received_time_utc)
                received_time_local = received_time_utc.astimezone(local_timezone)
                received_time_formatted = received_time_local.strftime('%Y-%m-%d %I:%M:%S %p %Z')
            else:
                received_time_formatted = 'No Received Time'

            # Check if the combination of dispute number and received time already exists
            if (email_data['dispute_number'], received_time_formatted) not in existing_emails:
                # Write new data to CSV if it's not a duplicate
                writer.writerow([
                    email_data['dispute_number'],
                    received_time_formatted,
                    email_data['due_date'],
                    email_data['form_link'],
                    email_data['selected_idre'],
                    'Pending'  # Set initial status as "Pending"
                ])
                print(f"Appended new email: {email_data['dispute_number']} at {received_time_formatted}")

def click_element_with_js(xpath):
    for attempt in range(3):
        try:
            driver.find_element(By.XPATH,(xpath)).click()
            return
        except StaleElementReferenceException:
            time.sleep(1)
        except TimeoutException:
            raise
        except Exception:
            raise

def ensure_checkbox_selected(xpath, retries=2, retry_delay=1):
    for attempt in range(retries):
        try:
            checkbox = WebDriverWait(driver, 5).until(
                EC.presence_of_element_located((By.XPATH, xpath))
            )
            driver.execute_script("arguments[0].scrollIntoView(true);", checkbox)
            driver.execute_script("arguments[0].click();", checkbox)
            if checkbox.is_selected():
                return True
        except StaleElementReferenceException as e:
            time.sleep(retry_delay)
        except Exception as e:
            raise
    return False

def fill_text_input_with_js(xpath, text):

    driver.find_element(By.XPATH,(xpath)).send_keys(text)
    
def select_option_by_data_value(preferred_idres, timeout=10):
    try:
        wait = WebDriverWait(driver, timeout)

        # Wait for the dropdown button to be clickable
        wait.until(EC.element_to_be_clickable((By.XPATH, "//button[@name='alternateEntity']")))
        print("Dropdown button located.")
        click_element_with_js("//button[@name='alternateEntity']")
        print("Dropdown clicked.")

        # Wait for options to appear
        option_xpath = "//lightning-base-combobox-item[starts-with(@id, 'combobox-button-')]"
        available_options = wait.until(EC.visibility_of_all_elements_located((By.XPATH, option_xpath)))

        for preferred_idre in preferred_idres:
            for option in available_options:
                try:
                    option_text = option.find_element(By.XPATH, ".//span[@title]").get_attribute("title")
                    print(f"Found option: {option_text}")
                    if option_text.strip().lower() == preferred_idre.strip().lower():
                        print(f"Selecting option: {option_text}")
                        driver.execute_script("arguments[0].scrollIntoView(true);", option)
                        driver.execute_script("arguments[0].click();", option)
                        return option_text
                except Exception as e:
                    print(f"Error reading option text: {str(e)}")

    except TimeoutException:
        print("Dropdown timeout: Element not clickable or options not visible.")
    except Exception as e:
        print(f"Exception during dropdown interaction: {str(e)}")

    return None

def is_already_processed(dispute_number, form_link):
    # Full path to the CSV file
    home_directory = os.path.expanduser('~')
    emails_directory = os.path.join(home_directory, 'Documents')
    file_path = os.path.join(emails_directory, OUTPUT_FILE)

    if not os.path.exists(file_path):
        print(f"File Path {file_path} not found.")
        return False

    # Open the CSV and check if the dispute number and form link already exist with a processed status
    with open(file_path, mode='r', newline='', encoding='utf-8') as file:
        reader = csv.DictReader(file)

        # Loop through the CSV file to find the matching dispute number and form link
        for row in reader:
            if row['DISP#'] == dispute_number and row['Form Link'] == form_link:
                if row['Status'] in ['Completed', 'Error', 'Skipped']:
                    return True

    # If no match was found or the status is not a final state, return False
    return False

def get_unprocessed_forms():
    """
    Reads the CSV file and returns a list of rows that are unprocessed.
    A form is considered unprocessed if:
      1. The status is 'Pending'.
      2. The status includes "Error".
    """
    # Full path to the CSV file
    home_directory = os.path.expanduser('~')
    emails_directory = os.path.join(home_directory, 'Documents')
    file_path = os.path.join(emails_directory, OUTPUT_FILE)

    unprocessed_forms = []

    # If the file doesn't exist, return an empty list (no forms to process)
    if not os.path.exists(file_path):
        return unprocessed_forms

    # Open the CSV and look for forms that are unprocessed
    with open(file_path, mode='r', newline='', encoding='utf-8') as file:
        reader = csv.DictReader(file)

        # Loop through the CSV file and check the "Status" column
        for row in reader:
            status = row.get('Status')

            if status is None:
                print(f"Status is None for row {row}")  # Additional logging for None cases
                continue

            status = status.strip()
            if status == 'Pending' or 'Error' in status:
                unprocessed_forms.append(row)

    return unprocessed_forms

def process_row(row):
    try:
        print(f"Attempting to submit form for {row['DISP#']}...")
        # Skip blank rows
        if not row.get('DISP#', '').strip():
            return row

        attempt_count = int(row.get('attempt count', '0'))

        if attempt_count >= 3:
            print(f"skipping {row['DISP#']} as it has already been attempted 3 times.")
            return row

        # Skip forms that are already processed
        if row.get('Status', '').strip() in ['Confirmed', 'Skipped']:
            print(f"Skipping form for {row['DISP#']} due to previous processing.")
            return row

        #submit the form for any of these allowed IDRE

        allowed_idre_substrings = [
            "MCMC Services",
            "Keystone Peer Review Organization",
            "National Medical Reviews",
            "Island Peer Review Organization",
            "IPRO",
            "iMPROve Health",
            "ProPeer Resources",
            "Maximus Federal Services",
            "Network Medical Review Company",
            "Medical Evaluators of Texas",
            "Federal Hearings and Appeals Services",
            "EdiPhy Advisors"
        ]


        # Normalize the text
        idre_in_email = row['Alternative IDRE'].strip().upper()

        # Default: assume no match
        matched = False

        # If no IDRE found, special handling
        if idre_in_email == "NO IDRE FOUND":
            matched = any("NO IDRE FOUND" in s.upper() for s in allowed_idre_substrings)
        else:
            # Substring match against allowed list
            for substring in allowed_idre_substrings:
                if substring.upper() in idre_in_email:
                    matched = True
                    break

        if not matched:
            print(f"Skipping form for {row['DISP#']} due to IDRE: {row['Alternative IDRE']}")
            row['Status'] = 'Skipped'
            update_row_in_csv(row)  # Write this status to the CSV
            return row

        # Validate the reselection link
        if "cms.gov" not in row['Form Link']:
            print("Link not valid")
            row['Status'] = 'Invalid Link Error'  # changed from "Error: link not valid"
            row['Selected IDRE'] = "None"
            update_row_in_csv(row)  # Write error status to the CSV
            return row

        idre_options = [

            "C2C Innovative Solutions, Inc.",
            #"Federal Hearings and Appeals Services, Inc.", 
            "EdiPhy Advisors, L.L.C.",
            "Provider Resources, Inc.",
            #"Maximus Federal Services, Inc.",
            #"Network Medical Review Company, Ltd.",
            "MCMC Services, LLC",
            "iMPROve Health",
            "Island Peer Review Organization",
            "IPRO",
            "ProPeer Resources, LLC",
            "ProPeer Resources, L.L.C."
        ]

        # Open the form link in the browser
        driver.get(row['Form Link'])
        # Check the box on the first page, then click continue 
        # Remove from checkbox_xpath : and @id='checkbox-14c']"
        checkbox_xpath = "//input[@type='checkbox']"
        if ensure_checkbox_selected(checkbox_xpath):
            try:
                print("clicking Agree and continue button...")
                click_element_with_js("//button[@title='Continue']")

                # Check for an expired link
                time.sleep(2)
                page_text = driver.execute_script("return document.body.textContent")
                if "Your link has expired" in page_text:
                    row['Status'] = 'Completed'
                    row['Selected IDRE'] = "expired link"
                    print("link expired")
                    update_row_in_csv(row)
                    return row

                # Fill in dispute number and click continue 
                # Removed from fill_text_input_with_js :  and @id='input-18'
                print(row['DISP#'])
                fill_text_input_with_js("//input[@type='text' and @name='disputeRef']", row['DISP#'])
                click_element_with_js("//button[@title='Continue to the next page.']")

                # Select radio button options: no, no, consent
                # if coi form, radio 1-24 and 1-25 will not be present, radio 0-26 will be 0-28 instead
                
                print("clicking radio buttons...")

                radio_button_info = [
                    ("Do you have a conflict of interest", "conflictOfInterest", "No"),
                    ("Do you agree to the certified IDR entity", "agreeToHandleDispute", "No"),
                    ("attest", "coiAttestIDRERadioGroup", "coiAttestSelected")
                ]

                for label_text, name, value in radio_button_info:
                    try:
                        print(f"⏳ Waiting for label containing: '{label_text}'")
                        wait = WebDriverWait(driver, 15)
                        wait.until(EC.presence_of_element_located((
                            By.XPATH,
                            f"//span[contains(text(), '{label_text}')]"
                        )))

                        radio_xpath = f"//input[@type='radio' and @name='{name}' and @value='{value}']"

                        wait.until(EC.presence_of_element_located((By.XPATH, radio_xpath)))
                        wait.until(EC.element_to_be_clickable((By.XPATH, radio_xpath)))

                        radio_button = driver.find_element(By.XPATH, radio_xpath)
                        driver.execute_script("arguments[0].scrollIntoView(true);", radio_button)
                        driver.execute_script("arguments[0].click();", radio_button)
                        print(f"✅ Clicked radio button: name='{name}', value='{value}'")

                    except TimeoutException:
                        print(f"❌ Timeout waiting for radio button: name='{name}', value='{value}'")
                    except Exception as e:
                        print(f"⚠️ Exception while handling radio '{name}': {e}")
                               
                # Select the IDRE from the dropdown             
                selected_idre = select_option_by_data_value(idre_options)
                row['Selected IDRE'] = selected_idre if selected_idre else "None Selected"
               # print("clicking checkbox...") # Click the checkbox
                #checkbox_ids = ['checkbox-28', 'checkbox-30']
                #for checkbox_id in checkbox_ids:
                 #   try:
                  #      click_element_with_js(f"//input[@type='checkbox'][@id='{checkbox_id}']")
                   # except Exception as e:
                    #    print("Trying another checkbox id")

                # Click "I agree to" checkbox before signing
                try:
                    print("Waiting for the 'I agree to' checkbox...")

                    checkbox_xpath = "//input[@type='checkbox' and @name='terms']"
                    wait = WebDriverWait(driver, 15)
                    checkbox = wait.until(EC.element_to_be_clickable((By.XPATH, checkbox_xpath)))

                    driver.execute_script("arguments[0].scrollIntoView(true);", checkbox)
                    driver.execute_script("arguments[0].click();", checkbox)

                    print("'I agree to' checkbox clicked.")
                except TimeoutException:
                    print("Timeout waiting for the 'I agree to' checkbox.")
                except Exception as e:
                    print(f"Exception while clicking the checkbox: {e}")

                # Fill signature box
                print("signing form...")
                signature_ids = ['input-30', 'input-32'] #input 32 is for coi form
                #for signature_id in signature_ids:
                 #   try:
                  #      fill_text_input_with_js(f"//input[@type='text' and @id='{signature_id}']",
                   #                             "OrthoMed Staffing, LLC")
                   # except Exception as e:
                    #    print("Trying another signature box id")
                fill_text_input_with_js(f"//input[@type='text' and @name='sign']", "OrthoMed Staffing, LLC")

                # Click submit button

                print("trial run/no idre selected--not submitting")
                row['Status'] = 'Error'
                row['Selected IDRE'] = selected_idre

            except (TimeoutException, ElementClickInterceptedException):
                row['Status'] = "Timeout Error"  # changed from Error: couldn't submit form
                row['Selected IDRE'] = ""

        else:
            row['Status'] = 'Unknown Error'
            row['Selected IDRE'] = ""

        attempt_count += 1
        row['Attempt Count'] = attempt_count

        update_row_in_csv(row)  # Write the updated row with status to the CSV
        return row

    except Exception as e:
        row['Status'] = 'Unknown Error'
        row['Selected IDRE'] = ""
        update_row_in_csv(row)  # Write the error to the CSV
        return row

def append_row_to_csv(updated_row):
    # Open the CSV in append mode to add a new row with the updated status
    with open(OUTPUT_PATH, mode='a', newline='', encoding='utf-8') as file:
        writer = csv.DictWriter(file, fieldnames=updated_row.keys())
        writer.writerow(updated_row)

def update_row_in_csv(updated_row):
    # Read existing data from the CSV file
    with open(OUTPUT_PATH, mode='r', newline='', encoding='utf-8') as file:
        reader = list(csv.DictReader(file))
        # Find the matching row and update the Status and Selected IDRE
    for i, row in enumerate(reader):
        if row['DISP#'] == updated_row['DISP#'] and row['Form Link'] == updated_row['Form Link']:
            reader[i]['Status'] = updated_row['Status']
            reader[i]['Selected IDRE'] = updated_row['Selected IDRE']

            # Write the updated data back to the CSV file
    with open(OUTPUT_PATH, mode='w', newline='', encoding='utf-8') as file:
        writer = csv.DictWriter(file, fieldnames=reader[0].keys())
        writer.writeheader()
        writer.writerows(reader)

def generate_daily_report():
    """Generate a report with data from the previous day and dynamically name it with the report date."""

    # Set the timezone (US Central)
    local_timezone = pytz.timezone('US/Central')

    # Calculate the date range for the previous day 

    now = datetime.now(local_timezone)
    yesterday_start = (now - timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0) 
    yesterday_end = yesterday_start + timedelta(hours=23, minutes=59, seconds=59) 

    # Dynamically create a filename based on the current date
    report_date_str = now.strftime('%Y-%m-%d')  # Format as YYYY-MM-DD
    report_file_name = f'reselection_bot_daily_report_{report_date_str}.csv'

    report_file_path = os.path.join(os.path.expanduser('~'), 'Documents', report_file_name)

    # Read the CSV file and filter rows within the last 24 hours
    filtered_rows = []

    with open(OUTPUT_PATH, mode='r', newline='', encoding='utf-8') as file:
        reader = csv.DictReader(file)

        for row in reader:
            received_time_str = row['Email Received']
            if received_time_str != 'No Received Time':
                # Convert the timestamp in the CSV to a datetime object
                received_time = datetime.strptime(received_time_str, '%Y-%m-%d %I:%M:%S %p %Z')
                received_time = local_timezone.localize(received_time)
                # Check if the email was received on the previous day 
                if yesterday_start <= received_time <= yesterday_end: 
                    filtered_rows.append(row) 

    # Write the filtered rows to the dynamically named report CSV
    with open(report_file_path, mode='w', newline='', encoding='utf-8') as report_file:
        if filtered_rows:
            writer = csv.DictWriter(report_file, fieldnames=filtered_rows[0].keys())
            writer.writeheader()
            writer.writerows(filtered_rows)
            print(f"Report generated: {report_file_path}")
            logging.info(f"Daily report generated with {len(filtered_rows)} rows: {report_file_name}")
        else:
            print(f"No data found for the last 24 hours. No report generated.")
            logging.info("No data found for the last 24 hours. No report generated.")

    try:
        folder = client.folder(folder_id).get()
        print(f"Folder name: {folder.name}")

        # Open the file in binary mode and upload it to the folder
        with open(report_file_path, 'rb') as file_stream:
            uploaded_file = folder.upload_stream(file_stream,
                                                 f'Reselection Bot Output {today}.csv')  # Name of file on Box
            print(f"File uploaded: {uploaded_file.name}")
    except Exception as e:
        print(f"Box Error: {e}")

def check_and_generate_report():
    """Check if it's time to generate the report and trigger it."""
    global last_report_date

    # Set the timezone to US Central
    local_timezone = pytz.timezone('US/Central')

    # Get the current time in the local timezone
    now = datetime.now(local_timezone)

    # Check if it's 7 AM and the report hasn't been generated yet today
    if now.hour == 7 and (last_report_date is None or last_report_date != now.date()):
        generate_daily_report()
        last_report_date = now.date()  # Update the last report generation date


if __name__ == "__main__":
    

    print("going to the try except...")
    logger.info("Starting Reselection Bot...")
    try:
        token = get_access_token()  # Get the initial access token
        last_token_refresh_time = time.time()  # Track when the token was last refreshed
        TOKEN_REFRESH_INTERVAL = 3600  # Refresh the token every hour (3600 seconds)

        # Configure log path and format


        # logging.basicConfig(filename=LOG_FILE, level=logging.INFO, format='%(asctime)s - %(message)s')
        #logger.info("Starting Reselection Bot...")

        # Run continuously every SLEEP_TIME minutes
        while True:
           #try:
            current_time = time.time()
            print("running TRIAL version")

            # Refresh the token every hour
            if (current_time - last_token_refresh_time) >= TOKEN_REFRESH_INTERVAL:
                print("Refreshing access token...")
                token = get_access_token()  # Get a new token
                last_token_refresh_time = current_time  # Reset the token refresh timer
            print(f"Checking emails at {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

            emails = get_emails_from_last_24_hours(token)

            if emails:
                write_emails_to_csv(emails)
                unprocessed_forms = get_unprocessed_forms()
                if unprocessed_forms:
                    for form_row in unprocessed_forms:
                        process_row(form_row)
                        print(f"{form_row['DISP#']} processed.")
                else:
                    print(f"No new forms to process... Trying again in {SLEEP_TIME} seconds")
            else:
                print(f"No new emails found in the past 24 hours... Trying again in {SLEEP_TIME} seconds")

            local_timezone = pytz.timezone('America/Chicago')
            local_time = datetime.now(local_timezone)

            print("Current time:", local_time.now().strftime("%H:%M:%S %Z"))
            # Check if it's 7 AM and generate the report if necessary
            try:
                check_and_generate_report()
                logger.info("SUCCESS")
          
            
            except Exception as e:
                  logger.error("FAILURE")
                  logger.error(f"An error occurred: {str(e)}")
                  logger.error(traceback.format_exc())    
            
            if local_time.minute > 49 and local_time.hour == 22:
                print(f"Sleeping for {LATE_SLEEP_TIME} seconds...")
               # logger.info("SUCCESS")
                time.sleep(LATE_SLEEP_TIME) # sleep for 30 seconds between 10:50 and 11:00pm
            else:
                print(f"Sleeping for {SLEEP_TIME} seconds...")
                #logger.info("SUCCESS")
                time.sleep(SLEEP_TIME) # sleep for 180 seconds

    except KeyboardInterrupt:
        logger.error("Bot interrupted manually with Ctrl+C (KeyboardInterrupt)")
        print("Bot stopped manually.")
        logger.error("FAILURE")
        logger.error(f"An error occurred: Bot stopped manually.")
        logger.error(traceback.format_exc())
        
    except Exception as e:
        logger.error(f"An error occurred: {str(e)}")
        logger.error(traceback.format_exc())
        
        #testing commits
