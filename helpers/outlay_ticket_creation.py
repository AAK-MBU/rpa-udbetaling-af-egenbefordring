"""This module contains the logic for creating an outlay ticket in OPUS."""

import os
import re
import time

import logging

from pynput.keyboard import Key, Controller

from selenium import webdriver

from selenium.common.exceptions import TimeoutException

from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys

from mbu_dev_shared_components.utils.fernet_encryptor import Encryptor

from mbu_rpa_core.exceptions import BusinessError

from helpers.ticket_creation_helpers import (
    enter_text,
    replace_text,
    switch_to_frame,
    wait_and_click,
)

logger = logging.getLogger(__name__)


def initialize_browser(opus_username, opus_password, headless=False):
    """Initialize the Selenium Chrome WebDriver."""
    chrome_options = Options()

    # Chrome prefs
    prefs = {"safebrowsing.enabled": False}
    chrome_options.add_experimental_option("prefs", prefs)

    ### REMOVE ###
    # Debug: stay open even on exit
    # chrome_options.add_experimental_option("detach", not headless)
    ### REMOVE ###

    # Common browser flags
    chrome_options.add_argument("test-type")
    chrome_options.add_argument("--start-maximized")
    chrome_options.add_argument("--disable-web-security")
    chrome_options.add_argument("--allow-running-insecure-content")
    chrome_options.add_argument("--disable-search-engine-choice-screen")
    chrome_options.add_argument("--incognito")

    # Enable headless mode
    if headless:
        chrome_options.add_argument("--headless=new")
        chrome_options.add_argument("--window-size=1920,1080")

    browser = webdriver.Chrome(options=chrome_options)

    login_to_opus(browser, opus_username, opus_password)

    return browser


def login_to_opus(browser, username, password):
    """Login to OPUS."""

    browser.get("https://portal.kmd.dk/irj/portal")

    wait_and_click(browser, By.ID, 'logonuidfield')

    enter_text(browser, By.ID, 'logonuidfield', {username})
    enter_text(browser, By.ID, 'logonpassfield', {password})

    wait_and_click(browser, By.ID, 'buttonLogon')


def handle_opus(item_data, path, browser, headless):
    """Handle the OPUS ticket creation process."""

    attachment_path = os.path.join(path, f'receipt_{item_data["uuid"]}.pdf')

    # Fail fast before touching OPUS: Kontroller would reject a missing/0 beløb anyway.
    validate_beloeb(item_data)

    navigate_to_opus(browser)

    logger.info("Filling form ...")
    fill_form(browser, item_data)

    logger.info("Uploading attachment ...")
    upload_attachment(browser, attachment_path, headless=headless)

    logger.info("Verifying attachment upload ...")
    verify_attachment_uploaded(browser, attachment_path)

    logger.info("Filling out form and controlling ...")
    fill_out_form_and_control(browser=browser, item_data=item_data)

    time.sleep(1)

    logger.info("Pressing 'Opret' to create ticket ...")
    create_ticket(browser=browser)

    logger.info("Successfully created outlay ticket.")


def validate_beloeb(item_data):
    """
    Raise a BusinessError if the item's beløb is missing or not above 0.

    beloeb is stored as a Danish-formatted string (e.g. "123,5"). A value that
    can't be parsed is left for OPUS' own Kontroller to judge.
    """
    beloeb = item_data.get("beloeb")

    if beloeb is None or str(beloeb).strip().lower() in ("", "nan", "none"):
        raise BusinessError("Beløb mangler på item - bilaget kan ikke oprettes.")

    try:
        amount = float(str(beloeb).strip().replace(".", "").replace(",", "."))

    except ValueError:
        logger.warning("Could not parse beløb %r, leaving the check to OPUS.", beloeb)

        return

    if amount <= 0:
        raise BusinessError(
            f"Beløb på item er {beloeb!r} - bilaget kan ikke oprettes med et beløb på 0 eller derunder.")


def navigate_to_bilag_og_fakturaer(browser):
    """Open the portal and go to Min Økonomi -> Bilag og fakturaer."""
    browser.get("https://portal.kmd.dk/irj/portal")

    wait_and_click(browser, By.XPATH, "//div[text()='Min Økonomi']")

    wait_and_click(browser, By.XPATH, "//div[text()='Bilag og fakturaer']")


def navigate_to_opus(browser):
    """Navigate to OPUS page and open 'Opret udgiftsbilag'."""
    navigate_to_bilag_og_fakturaer(browser)

    wait_and_click(browser, By.XPATH, "/html/body/div[1]/table/tbody/tr[1]/td/div/div[1]/div[9]/div[2]/span[2]")


def count_tickets_registered(browser, registreringsdato: str) -> int:
    """
    Search 'Søg andre bilag' for bilag registered on the given date
    (format dd.mm.yyyy) and return the count from the "N bilag fundet." text.

    The Brugerid filter is prepopulated with the logged-in robot user, so the
    result only contains bilag created by the robot.
    """

    navigate_to_bilag_og_fakturaer(browser)

    # Left-hand detail navigation lives in the top-level document.
    browser.switch_to.default_content()
    wait_and_click(browser, By.XPATH, "//*[normalize-space(text())='Bilagsforespørgsel']")
    wait_and_click(browser, By.XPATH, "//*[normalize-space(text())='Søg andre bilag']")

    # The search form lives in the same frames as the ticket form.
    browser.switch_to.default_content()
    switch_to_frame(browser, "contentAreaFrame")
    switch_to_frame(browser, "ivuFrm_page0ivu0")

    registreringsdato_label = "//*[normalize-space(text())='Registreringsdato']"

    # The date inputs have no id/label of their own, so anchor on the label
    # text: first text input after "Registreringsdato" is 'fra', the first
    # after the following "Til:" is 'til'.
    input_filter = "[not(@type='radio') and not(@type='hidden') and not(@type='checkbox')]"
    fra_xpath = f"({registreringsdato_label}/following::input{input_filter})[1]"
    til_xpath = (
        f"({registreringsdato_label}/following::*[starts-with(normalize-space(text()), 'Til')][1]"
        f"/following::input{input_filter})[1]"
    )

    replace_text(browser, By.XPATH, fra_xpath, registreringsdato)
    replace_text(browser, By.XPATH, til_xpath, registreringsdato)

    sog_btn = WebDriverWait(browser, 20).until(
        EC.presence_of_element_located((By.XPATH, "//*[normalize-space(text())='Søg']"))
    )
    browser.execute_script("arguments[0].click();", sog_btn)

    # "N bilag fundet." only appears after Søg has been pressed.
    result_el = WebDriverWait(browser, 30).until(
        EC.presence_of_element_located((By.XPATH, "//*[contains(text(), 'bilag fundet')]"))
    )

    match = re.search(r"([\d.]+)\s+bilag fundet", result_el.text)

    if not match:
        raise ValueError(f"Could not parse ticket count from OPUS text: {result_el.text!r}")

    count = int(match.group(1).replace(".", ""))

    logger.info("OPUS: '%s' (Registreringsdato %s)", result_el.text.strip(), registreringsdato)

    return count


def fill_form(browser, item_data):
    """
    Fill out the OPUS ticket form using Selenium.

    Structure of the function:
        1. Navigate to correct frames
        2. Fill creditor (CPR)
        3. Handle "Kreditoren kunne ikke oprettes..." error
        4. Fill main form fields (kommentar, tekst, reference, beløb, agent)
        5. Insert child name in popup window
        6. Return to base frame
    """

    # ---------------------------------------------------------
    # 1. NAVIGATE TO THE CORRECT FRAMES
    # ---------------------------------------------------------
    browser.switch_to.default_content()
    switch_to_frame(browser, "contentAreaFrame")
    switch_to_frame(browser, "ivuFrm_page0ivu0")

    # Shared root xpath for many fields
    root = (
        "/html/body/table/tbody/tr/td/div/table/tbody/tr/td/div/table/tbody/"
        "tr/td/div/table/tbody/tr[2]/td/div/div/table/tbody/tr[2]/td/"
        "table/tbody/tr/td/div/div[1]/div/div/div/table/tbody/tr[1]/td/"
        "div/div/table/tbody/tr/td[1]/div/div/table/tbody/tr/td/div/"
        "div/table/tbody/"
    )

    # ---------------------------------------------------------
    # 2. FILL CREDITOR CPR
    # ---------------------------------------------------------
    creditor_input = (
        root + "tr[2]/td/div/div/table/tbody/tr/td[1]/div/div/table/"
        "tbody/tr[1]/td[2]/div/div/table/tbody/tr/td[1]/span/input"
    )

    # Wait for the form to be fully rendered and interactable, not just
    # present in the DOM, before filling it out.
    WebDriverWait(browser, 30).until(
        EC.element_to_be_clickable((By.XPATH, creditor_input))
    )

    enter_text(browser, By.XPATH, creditor_input, decrypt_cpr(item_data))

    # Click “Hent”
    hent_btn = (
        root + "tr[2]/td/div/div/table/tbody/tr/td[1]/div/div/table/"
        "tbody/tr[1]/td[2]/div/div/table/tbody/tr/td[2]/div"
    )
    wait_and_click(browser, By.XPATH, hent_btn)

    # ---------------------------------------------------------
    # 3. CHECK FOR INVALID CPR ERROR
    # ---------------------------------------------------------
    # OPUS needs time after “Hent” before the error (if any) is rendered, so
    # poll for it instead of checking once. On the happy path this wait times
    # out and doubles as the settle time OPUS needs before filling the form.
    # Matched on text rather than the generated element ID, which SAP can change.
    kreditor_error_xpath = "//*[contains(text(), 'Kreditoren kunne ikke oprettes automatisk')]"

    try:
        WebDriverWait(browser, 4).until(
            EC.presence_of_element_located((By.XPATH, kreditor_error_xpath))
        )

        raise BusinessError("Kreditoren ikke oprettet.")

    except TimeoutException:
        pass  # No error shown — creditor was fetched OK

    # ---------------------------------------------------------
    # 4. FILL MAIN FORM FIELDS
    # ---------------------------------------------------------

    # --- Kommentar ---
    kommentar_xpath = (
        "/html/body/table/tbody/tr/td/div/table/tbody/tr/td/div/table/"
        "tbody/tr/td/div/table/tbody/tr[2]/td/div/div/table/tbody/"
        "tr[2]/td/table/tbody/tr/td/div/div[1]/div/div/div/table/tbody/"
        "tr[1]/td/div/div/table/tbody/tr/td[2]/table/tbody/tr/td/div/"
        "table/tbody/tr[1]/td/div/div/div/div/table/tbody/tr[2]/td/"
        "div/textarea"
    )
    kommentar_value = item_data.get("evt_kommentar") or ""
    enter_text(browser, By.XPATH, kommentar_xpath, kommentar_value)

    # --- Udbetalingstekst ---
    enter_text(
        browser,
        By.XPATH,
        root + "tr[3]/td/div/div/table/tbody/tr[1]/td[1]/div/div/table/"
               "tbody/tr/td/div/div/table/tbody/tr[1]/td[2]/span/input",
        item_data["posteringstekst"],
    )

    # --- Posteringstekst (duplicate field) ---
    enter_text(
        browser,
        By.XPATH,
        root + "tr[3]/td/div/div/table/tbody/tr[2]/td/div/div/table/"
               "tbody/tr[2]/td[2]/span/input",
        item_data["posteringstekst"],
    )

    # --- Reference ---
    enter_text(
        browser,
        By.XPATH,
        root + "tr[3]/td/div/div/table/tbody/tr[2]/td/div/div/table/"
               "tbody/tr[3]/td[2]/span/input",
        item_data["reference"],
    )

    # --- Beløb ---
    enter_text(
        browser,
        By.XPATH,
        root + "tr[3]/td/div/div/table/tbody/tr[2]/td/div/div/table/"
               "tbody/tr[4]/td[2]/div/div/table/tbody/tr/td[1]/span/input",
        item_data["beloeb"],
    )

    # --- Næste agent ---
    enter_text(
        browser,
        By.XPATH,
        root + "tr[4]/td/div/div/table/tbody/tr[2]/td[2]/div/div/table/"
               "tbody/tr[1]/td[1]/span/input",
        item_data["naeste_agent"],
    )

    # ---------------------------------------------------------
    # 5. OPEN POPUP AND INSERT CHILD NAME
    # ---------------------------------------------------------
    # Click the button next to "udbetalingstekst" that opens popup
    popup_btn_xpath = (
        root + "tr[3]/td/div/div/table/tbody/tr[1]/td[1]/div/div/table/"
               "tbody/tr/td/div/div/table/tbody/tr[1]/td[3]/div"
    )
    wait_and_click(browser, By.XPATH, popup_btn_xpath)

    time.sleep(1)

    # Switch to popup's frame
    browser.switch_to.default_content()
    switch_to_frame(browser, "URLSPW-0")

    # Insert child name
    actions = ActionChains(browser)
    actions.send_keys(item_data["barnets_navn"])
    actions.perform()

    # Click “Gem”
    for button in browser.find_elements(By.CLASS_NAME, "lsButton"):
        if button.text.lower() == "gem":
            button.click()
            break

    # ---------------------------------------------------------
    # 6. RETURN BACK TO MAIN FRAME
    # ---------------------------------------------------------
    browser.switch_to.default_content()
    switch_to_frame(browser, "contentAreaFrame")
    switch_to_frame(browser, "ivuFrm_page0ivu0")


def decrypt_cpr(item_data):
    """Decrypt the CPR number from the element data."""

    encryptor = Encryptor()

    encrypted_cpr = item_data['cpr_encrypted']

    return encryptor.decrypt(encrypted_cpr.encode('utf-8'))


def upload_attachment(browser, attachment_path, headless=False):
    """
    Upload an attachment file into the OPUS form.

    Works in BOTH:
      - headless mode (send_keys to <input type="file">)
      - non-headless mode (Windows file picker via pynput)
    """

    # ---------------------------------------------------------
    # 1. CLICK "VEDHÆFT NYT"
    # ---------------------------------------------------------
    vedhaeft_nyt_xpath = (
        '/html/body/table/tbody/tr/td/div/table/tbody/tr/td/div/table/tbody/'
        'tr/td/div/table/tbody/tr[2]/td/div/div/table/tbody/tr[2]/td/table/'
        'tbody/tr/td/div/div[1]/div/div/div/table/tbody/tr[1]/td/div/div/'
        'table/tbody/tr/td[2]/table/tbody/tr/td/div/table/tbody/tr[3]/td/div/'
        'span/span/div/span/span[1]/table/thead/tr[2]/th/div/div/div/span/div'
    )
    wait_and_click(browser, By.XPATH, vedhaeft_nyt_xpath)

    # ---------------------------------------------------------
    # 2. WAIT FOR POPUP TO LOAD
    # ---------------------------------------------------------
    WebDriverWait(browser, 20).until(
        lambda driver: driver.execute_script("return document.readyState") == "complete"
    )

    # ---------------------------------------------------------
    # 3. SWITCH TO POPUP FRAME
    # ---------------------------------------------------------
    browser.switch_to.default_content()
    switch_to_frame(browser, "URLSPW-0")

    if headless:
        # ---------------------------------------------------------
        # 4. LOCATE THE REAL <input type='file'>
        # ---------------------------------------------------------
        file_input_xpath = (
            "/html/body/table/tbody/tr/td/div/div[1]/div/div[3]/table/tbody/"
            "tr/td/div/div/span/span[2]/form/input[@type='file']"
        )

        file_input = WebDriverWait(browser, 20).until(
            EC.presence_of_element_located((By.XPATH, file_input_xpath))
        )

        # ---------------------------------------------------------
        # 5. UPLOAD FILE (MODE-DEPENDENT)
        # ---------------------------------------------------------
        # ✅ HEADLESS: Selenium-only (NO OS dialog)
        file_input.send_keys(attachment_path)

    else:
        # ---------------------------------------------------------
        # 4. CLICK THE "VÆLG FIL" (CHOOSE FILE) BUTTON
        # ---------------------------------------------------------
        # OPUS uses a hidden <input type="file"> that can only be triggered by clicking.
        choose_file_xpath = (
            "/html/body/table/tbody/tr/td/div/div[1]/div/div[3]/table/tbody/"
            "tr/td/div/div/span/span[2]/form"
        )
        wait_and_click(browser, By.XPATH, choose_file_xpath)

        # ---------------------------------------------------------
        # 5. TYPE THE FILE PATH INTO THE SYSTEM FILE PICKER
        # ---------------------------------------------------------
        # Selenium CANNOT interact with Windows' native file dialog.
        # So we use pynput's keyboard to type the path into the OS dialog.
        time.sleep(4)  # give OS time to open dialog window

        keyboard = Controller()
        keyboard.type(attachment_path)  # type full file path (C:\path\to\file.pdf)

        time.sleep(2)

        # ---------------------------------------------------------
        # 6. PRESS ENTER TO CONFIRM FILE SELECTION
        # ---------------------------------------------------------
        keyboard.press(Key.enter)
        keyboard.release(Key.enter)

    time.sleep(2)

    # ---------------------------------------------------------
    # 7. CLICK "OK" INSIDE THE POPUP TO CONFIRM UPLOAD
    # ---------------------------------------------------------
    ok_button_xpath = (
        "/html/body/table/tbody/tr/td/div/div[1]/div/div[4]/div/table/"
        "tbody/tr/td[3]/table/tbody/tr/td[1]/div"
    )

    wait_and_click(browser, By.XPATH, ok_button_xpath)

    # Optional small delay for OPUS to process the uploaded file
    time.sleep(2)


def verify_attachment_uploaded(browser, attachment_path):
    """
    Verify the kvittering was successfully attached in OPUS after upload.

    Switches back to the main form frame and looks for the filename in the
    attachment table. Raises BusinessError if not found within the timeout.
    """
    browser.switch_to.default_content()
    switch_to_frame(browser, "contentAreaFrame")
    switch_to_frame(browser, "ivuFrm_page0ivu0")

    filename = os.path.basename(attachment_path)
    # OPUS displays the name uppercased and without the file extension
    name_stem = os.path.splitext(filename)[0].lower()

    attachment_rows_xpath = (
        "/html/body/table/tbody/tr/td/div/table/tbody/tr/td/div/table/tbody/"
        "tr/td/div/table/tbody/tr[2]/td/div/div/table/tbody/tr[2]/td/table/"
        "tbody/tr/td/div/div[1]/div/div/div/table/tbody/tr[1]/td/div/div/"
        "table/tbody/tr/td[2]/table/tbody/tr/td/div/table/tbody/tr[3]/td/div/"
        "span/span/div/span/span[1]/table/tbody/tr"
    )

    WebDriverWait(browser, 30).until(
        lambda d: any(
            name_stem in row.text.lower()
            for row in d.find_elements(By.XPATH, attachment_rows_xpath)
        )
    )

    logger.info("Kvittering verificeret i OPUS: '%s'", filename)


def fill_out_form_and_control(browser, item_data):
    """
    Complete the OPUS form and validate the expense ticket.
    SAP-grid-safe, headless-safe, debug-friendly.
    """

    # ---------------------------------------------------------
    # 1. NAVIGATE INTO THE OPUS FORM FRAMES
    # ---------------------------------------------------------
    browser.switch_to.default_content()
    switch_to_frame(browser, "contentAreaFrame")
    switch_to_frame(browser, "ivuFrm_page0ivu0")

    # ---------------------------------------------------------
    # 2. FOCUS FIRST ROW IN POSTING TABLE
    # ---------------------------------------------------------
    first_row_arts_konto_cell = (
        "/html/body/table/tbody/tr/td/div/table/tbody/tr/td/div/table/"
        "tbody/tr/td/div/table/tbody/tr[2]/td/div/div/table/tbody/tr[2]/td/"
        "table/tbody/tr/td/div/div[1]/div/div/div/table/tbody/tr[2]/td/div/"
        "span/span[1]/div/span/span[1]/div/div/div/span/span/table/tbody/"
        "tr[2]/td/div/table/tbody/tr/td/div/table/tbody/tr[1]/td/table/"
        "tbody/tr[2]/td[3]/table/tbody/tr/td/span"
    )

    WebDriverWait(browser, 20).until(
        EC.element_to_be_clickable((By.XPATH, first_row_arts_konto_cell))
    ).click()

    active = browser.switch_to.active_element
    active.send_keys(item_data["arts_konto"])

    active.send_keys(Keys.TAB)

    active = browser.switch_to.active_element
    active.send_keys(item_data["beloeb"])

    active.send_keys(Keys.TAB)
    active = browser.switch_to.active_element

    active.send_keys(Keys.TAB)
    active = browser.switch_to.active_element

    active.send_keys(Keys.TAB)
    active = browser.switch_to.active_element

    active.send_keys(item_data["psp"])

    active.send_keys(Keys.TAB)
    active = browser.switch_to.active_element

    active.send_keys(item_data["posteringstekst"])

    active.send_keys(Keys.TAB)
    active.send_keys(Keys.TAB)

    # time.sleep(1)

    # ---------------------------------------------------------
    # 5. ACTIVATE 'KONTROLLER'
    # ---------------------------------------------------------
    kontroller_button_xpath = (
        "/html/body/table/tbody/tr/td/div/table/tbody/tr/td/div/table/"
        "tbody/tr/td/div/table/tbody/tr[1]/td/div/div[2]/div/div/div/"
        "span[4]/div"
    )

    kontroller = WebDriverWait(browser, 20).until(
        EC.presence_of_element_located((By.XPATH, kontroller_button_xpath))
    )

    browser.execute_script(
        "arguments[0].scrollIntoView({block: 'center'});",
        kontroller
    )

    browser.execute_script("arguments[0].click();", kontroller)

    def _kontroller_result(driver):
        if driver.find_elements(By.XPATH, "//*[contains(text(), 'kontrolleret og OK')]"):
            return "ok"

        if driver.find_elements(By.XPATH, "//*[contains(text(), 'allerede er registr')]"):
            return "duplicate"

        # Shown when the beløb is missing/0 (e.g. the manual check did not set it).
        if driver.find_elements(By.XPATH, "//*[contains(text(), 'mangler opl. om beløb')]"):
            return "missing_beloeb"

        return False

    try:
        result = WebDriverWait(browser, 30).until(_kontroller_result)

    except TimeoutException:
        raise

    if result == "duplicate":
        # Not retryable: the reference/citizen combination already exists in OPUS.
        raise BusinessError(
            "Udgiftsbilag kunne ikke kontrolleres - bilaget er allerede registreret (duplikat).")

    if result == "missing_beloeb":
        # Not retryable: the beløb on the item is missing/0, so it must be fixed manually.
        raise BusinessError(
            f"Udgiftsbilag kunne ikke kontrolleres - der mangler oplysninger om beløb "
            f"(beløb på item: {item_data.get('beloeb')!r}).")

    logger.info("\nbilag er kontrolleret ok\n")


def create_ticket(browser):
    """
    Press 'Opret' and verify ticket creation.
    Headless-safe and SAP-portal-safe.
    """

    logger.info("Submitting OPUS ticket...")

    browser.switch_to.default_content()
    switch_to_frame(browser, "contentAreaFrame")
    switch_to_frame(browser, "ivuFrm_page0ivu0")

    opret_button_xpath = (
        "/html/body/table/tbody/tr/td/div/table/tbody/tr/td/div/table/"
        "tbody/tr/td/div/table/tbody/tr[1]/td/div/div[2]/div/div/div/"
        "span[1]/div"
    )

    opret_btn = WebDriverWait(browser, 20).until(
        EC.presence_of_element_located((By.XPATH, opret_button_xpath))
    )

    browser.execute_script(
        "arguments[0].scrollIntoView({block: 'center'});",
        opret_btn
    )

    print("fandt opret knap fint")

    # SAP portals respond far more reliably to JS click
    browser.execute_script("arguments[0].click();", opret_btn)

    logger.info("Waiting for OPUS creation confirmation...")

    try:

        WebDriverWait(browser, 30).until(
            EC.presence_of_element_located(
                (By.XPATH, "//*[contains(text(), 'er oprettet')]")
            )
        )

    except TimeoutException as e:

        raise BusinessError(
            "OPUS ticket creation failed — confirmation not detected."
        ) from e

    logger.info("Ticket created successfully.")
