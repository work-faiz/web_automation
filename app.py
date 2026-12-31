from pathlib import Path
import re
from urllib.parse import parse_qs, urlparse

from openpyxl import load_workbook
import pandas as pd
from playwright.sync_api import BrowserContext, Page, sync_playwright

TARGET_URL = "https://nikshay.in/"
SESSION_DIR = Path(__file__).resolve().parent / "session"
DATA_FILE = Path(__file__).resolve().parent / "data" / "mujehna.xlsx"
OUTPUT_DIR = Path(__file__).resolve().parent / "output"
OUTPUT_FILE = OUTPUT_DIR / "mujehna_results.xlsx"
USERNAME = "tbu-upgnd08"
PASSWORD = "Nishant@41"


def attach_message_handlers(page: Page) -> None:
    page.on(
        "console",
        lambda message: print(f"[BROWSER CONSOLE - {message.type}] {message.text}"),
    )

    page.on("close", lambda: print("[PAGE CLOSED] A page was closed."))

    def handle_error_response(response) -> None:
        if response.status < 400:
            return

        print(f"[HTTP {response.status}] {response.request.method} {response.url}")

        post_data = response.request.post_data
        if post_data:
            try:
                import json

                payload = json.loads(post_data)
                print(f"[REQUEST FIELD NAMES] {sorted(payload.keys())}")
            except (json.JSONDecodeError, AttributeError, TypeError):
                print("[REQUEST] A non-JSON POST body was submitted.")

        try:
            body = response.text()[:1000]
            if body:
                print(f"[HTTP RESPONSE] {body}")
        except Exception:
            pass

    page.on("response", handle_error_response)

    page.on(
        "requestfailed",
        lambda request: print(
            f"[REQUEST FAILED] {request.method} {request.url} - {request.failure}"
        ),
    )

    try:
        page.add_init_script(
            """
            window.__capturedPopups = [];

            const reportText = (text) => {
                if (text && text.trim()) {
                    console.log('[DOM POPUP] ' + text.trim());
                    window.__capturedPopups.push(text.trim());
                }
            };

            const scanAlerts = () => {
                document.querySelectorAll(
                    '[role="alert"], [role="dialog"], [aria-live="assertive"], '
                    + '[aria-live="polite"], .toast, .toast-message, .notification, '
                    + '.alert, .modal'
                ).forEach((element) => {
                    if (element.offsetParent !== null || getComputedStyle(element).display !== 'none') {
                        reportText(element.innerText);
                    }
                });
            };

            new MutationObserver(scanAlerts).observe(document.documentElement, {
                childList: true,
                subtree: true,
                characterData: true,
                attributes: true,
            });

            document.addEventListener('DOMContentLoaded', scanAlerts);

            if ('Notification' in window) {
                Notification.requestPermission().then((permission) => {
                    console.log('[NOTIFICATION PERMISSION] ' + permission);
                });
            }
            """
        )
    except Exception as error:
        print(f"[HANDLER ERROR] Could not install DOM popup watcher: {error}")


def handle_dialog(dialog) -> None:
    print(f"[POPUP - {dialog.type}] {dialog.message}")
    try:
        if dialog.type == "prompt":
            dialog.accept("")
        elif dialog.type == "confirm":
            dialog.accept()
        else:
            dialog.accept()
    except Exception as error:
        print(f"[DIALOG ERROR] Could not handle popup: {error}")


def attach_context_handlers(context: BrowserContext) -> None:
    context.on(
        "page",
        lambda popup: (
            attach_message_handlers(popup),
            popup.bring_to_front(),
            print("[POPUP WINDOW] Opened a new page/window."),
        ),
    )

    try:
        context.grant_permissions(["notifications"], origin="https://sso.nikshay.in")
    except Exception as error:
        print(f"[PERMISSION ERROR] Could not grant notification permission: {error}")


def find_username(page: Page):
    selectors = (
        'input[autocomplete="username"]',
        'input[name="username"]',
        'input[name="userName"]',
        'input[name="email"]',
        'input[type="email"]',
        'input[type="text"]',
    )
    for selector in selectors:
        locator = page.locator(selector).first
        if locator.count() and locator.is_visible():
            return locator
    return None


def login_if_required(page: Page) -> None:
    try:
        page.wait_for_load_state("domcontentloaded", timeout=15_000)
    except Exception:
        pass

    query = parse_qs(urlparse(page.url).query)
    client_id = (query.get("clientId") or [""])[0].strip().lower()
    return_url = (query.get("returnUrl") or [""])[0].strip().lower()

    if not client_id or client_id == "null" or not return_url or return_url == "null":
        print("[LOGIN BLOCKED] The SSO page opened directly without valid clientId and returnUrl parameters.")
        print("[LOGIN BLOCKED] Open the Nikshay application URL that redirects to SSO, then this app can complete login.")
        return

    password_field = page.locator('input[type="password"]').first
    if password_field.count() == 0:
        print("[SESSION] Existing session detected; login is not required.")
        return

    if not password_field.is_visible():
        print("[SESSION] Existing session detected; login is not required.")
        return

    username_field = find_username(page)
    if username_field is None:
        print("[LOGIN] Username field was not found.")
        return

    print("[LOGIN] Filling username and password fields.")
    username_field.fill(USERNAME)
    password_field.fill(PASSWORD)

    submit_selectors = (
        'button[type="submit"]',
        'input[type="submit"]',
        'button:has-text("Login")',
        'button:has-text("Sign in")',
        'button:has-text("Sign In")',
        'a:has-text("Login")',
    )

    submitted = False
    for selector in submit_selectors:
        submit_button = page.locator(selector).first
        if submit_button.count() and submit_button.is_visible():
            print(f"[LOGIN] Clicking submit selector: {selector}")
            submit_button.click()
            submitted = True
            break

    if not submitted:
        print("[LOGIN] Submit button not found; pressing Enter.")
        password_field.press("Enter")

    page.wait_for_timeout(5_000)

    print(f"[LOGIN] Final URL: {page.url}")
    password_fields = page.locator('input[type="password"]')
    if password_fields.count() == 0 or not password_fields.first.is_visible():
        print("[LOGIN] Login submitted successfully.")
    else:
        print("[LOGIN] Login form is still visible. Login did not complete.")


def click_existing_session_overview(page: Page) -> None:
    page.wait_for_timeout(2_000)

    selectors = (
        'a:has-text("Click here to go to Overview Page")',
        'button:has-text("Click here to go to Overview Page")',
        '[role="button"]:has-text("Click here to go to Overview Page")',
        'a:has-text("Overview Page")',
        'text=/You are already logged in/i',
    )

    for selector in selectors:
        locator = page.locator(selector).first
        if locator.count() and locator.is_visible():
            print("[SESSION] Found the existing-login Overview Page prompt.")
            locator.click()
            page.wait_for_timeout(5_000)
            print(f"[SESSION] Overview page URL: {page.url}")
            return

    print("[SESSION] Existing-session Overview Page prompt was not present.")


def open_login_from_home(page: Page) -> None:
    page.wait_for_load_state("domcontentloaded", timeout=30_000)

    login_selectors = (
        'a:has-text("Login")',
        'button:has-text("Login")',
        '[role="button"]:has-text("Login")',
        'a:has-text("Sign in")',
        'button:has-text("Sign in")',
        'text=/^Login$/i',
    )

    for selector in login_selectors:
        locator = page.locator(selector).first
        if locator.count() and locator.is_visible():
            print(f"[LOGIN] Clicking home-page button with selector: {selector}")
            locator.click()
            page.wait_for_timeout(5_000)
            print(f"[LOGIN] Redirected to: {page.url}")
            return

    print("[LOGIN] No Login button was found on the home page.")



def load_patient_rows() -> pd.DataFrame:
    if not DATA_FILE.is_file():
        raise FileNotFoundError(f"Workbook not found: {DATA_FILE}")

    workbook = load_workbook(DATA_FILE, read_only=True, data_only=True)
    try:
        worksheet = workbook.active
        rows = worksheet.iter_rows(values_only=True)
        headers = next(rows, None)
        if headers is None:
            raise ValueError("Workbook has no header row.")

        column_indexes = {str(value).strip(): index for index, value in enumerate(headers) if value is not None}
        required_columns = ("Episode_ID", "Person Name", "risk_factor")
        missing_columns = [name for name in required_columns if name not in column_indexes]
        if missing_columns:
            raise ValueError(f"Workbook is missing required columns: {', '.join(missing_columns)}")

        patient_rows = []
        for row in rows:
            episode_id = row[column_indexes["Episode_ID"]] if column_indexes["Episode_ID"] < len(row) else None
            person_name = row[column_indexes["Person Name"]] if column_indexes["Person Name"] < len(row) else None
            risk_factor = row[column_indexes["risk_factor"]] if column_indexes["risk_factor"] < len(row) else None
            if episode_id is None or person_name is None:
                continue

            episode_id = str(episode_id).strip()
            person_name = " ".join(str(person_name).split())
            if episode_id and person_name:
                risk_factor = "" if risk_factor is None else " ".join(str(risk_factor).split())
                patient_rows.append((episode_id, person_name, risk_factor))

        patient_frame = pd.DataFrame(patient_rows, columns=["Episode_ID", "Person Name", "risk_factor"])
        patient_frame["Remark"] = ""
        return patient_frame
    finally:
        workbook.close()


def select_caste_others(page: Page) -> None:
    caste_heading = page.get_by_text("Caste*", exact=True).last
    if not caste_heading.count():
        caste_heading = page.get_by_text("Caste", exact=True).last
    if not caste_heading.count():
        raise LookupError("Caste field was not found")

    caste_group = None
    for depth in range(1, 8):
        candidate = caste_heading.locator("xpath=" + "/.." * depth)
        if candidate.locator('input[type="radio"]').count() < 3:
            continue

        group_text = candidate.inner_text().lower()
        if all(option in group_text for option in ("sc", "st", "others")):
            caste_group = candidate
            break

    if caste_group is None:
        raise LookupError("Could not find the radio group belonging to Caste")

    radios = caste_group.locator('input[type="radio"]')
    for index in range(radios.count()):
        radio = radios.nth(index)
        labels = radio.evaluate(
            "element => Array.from(element.labels || []).map(label => label.textContent.trim())"
        )
        if any(label.casefold() == "others" for label in labels):
            radio.scroll_into_view_if_needed(timeout=5_000)
            radio.check(force=True)
            if not radio.is_checked():
                raise RuntimeError("Caste 'Others' radio did not become selected")
            return

    raise LookupError("Could not associate the Caste 'Others' label with its radio")


def select_risk_factors(page: Page, source_value: str) -> None:
    label_map = {
        "other": "Others",
        "person exposed to indoor air pollution": "Person exposed to indoor air pollution",
        "silica exposure/silicosis": "Silica exposure/silicosis",
        "covid recovered patients": "COVID recovered patients",
    }
    requested_values = [value.strip() for value in source_value.split(",") if value.strip()]
    requested_labels = []
    for value in requested_values:
        label = label_map.get(value.casefold())
        if label is None:
            raise ValueError(f"Unrecognized risk_factor value: {value}")
        if label not in requested_labels:
            requested_labels.append(label)

    if not requested_labels:
        return

    heading = page.get_by_text("Key Population/Risk factors", exact=False).last
    if not heading.count():
        raise LookupError("Key Population/Risk factors section was not found")

    group = None
    for depth in range(1, 9):
        candidate = heading.locator("xpath=" + "/.." * depth)
        checkboxes = candidate.locator('input[type="checkbox"]')
        if not checkboxes.count():
            continue

        labels_in_group = set()
        for index in range(checkboxes.count()):
            labels_in_group.update(
                label.strip()
                for label in checkboxes.nth(index).evaluate(
                    "element => Array.from(element.labels || []).map(label => label.textContent.trim())"
                )
            )
        if all(label in labels_in_group for label in requested_labels):
            group = candidate
            break

    if group is None:
        raise LookupError("Could not find the requested checkboxes in Key Population/Risk factors")

    heading.scroll_into_view_if_needed(timeout=5_000)
    checkboxes = group.locator('input[type="checkbox"]')
    for index in range(checkboxes.count()):
        checkbox = checkboxes.nth(index)
        labels = checkbox.evaluate(
            "element => Array.from(element.labels || []).map(label => label.textContent.trim())"
        )
        label = next((item for item in labels if item in labels_in_group), None)
        if checkbox.is_checked() and label not in requested_labels:
            checkbox.scroll_into_view_if_needed(timeout=5_000)
            checkbox.uncheck(force=True)

    for requested_label in requested_labels:
        checkbox = group.get_by_label(requested_label, exact=True).last
        checkbox.scroll_into_view_if_needed(timeout=5_000)
        if not checkbox.is_checked():
            checkbox.check(force=True)
        if not checkbox.is_checked():
            raise RuntimeError(f"Risk factor '{requested_label}' was not selected")


def click_update_button(page: Page) -> str:
    page.evaluate("document.documentElement.scrollTop = 0; document.body.scrollTop = 0")
    page.wait_for_timeout(300)

    update_controls = page.locator(
        'button:has-text("Update"), input[type="submit"][value*="update" i]'
    )
    update_button = None
    for index in range(update_controls.count()):
        candidate = update_controls.nth(index)
        if candidate.is_visible():
            update_button = candidate
            break

    if update_button is None:
        raise LookupError("No visible Update button was found at the top of the form")

    if not update_button.is_enabled():
        raise RuntimeError("Update button is disabled")
    update_button.evaluate("element => element.click()")

    confirmation = page.get_by_text("Basic Details Updated", exact=False).last
    confirmation.wait_for(state="visible", timeout=10_000)
    message = confirmation.inner_text().strip()
    print(f"[UPDATE CONFIRMED] {message}")
    return message


def find_close_case_control(page: Page):
    prompt_pattern = re.compile(
        r"All test done for this Patient is found to be negative\s*,\s*"
        r"So Patient is not having TB,\s*Please click on close case\.",
        re.IGNORECASE,
    )

    for attempt in range(20):
        for frame in page.frames:
            prompts = frame.get_by_text(prompt_pattern)
            for prompt_index in range(prompts.count()):
                prompt = prompts.nth(prompt_index)
                if not prompt.is_visible():
                    continue

                for depth in range(1, 9):
                    panel = prompt.locator("xpath=" + "/.." * depth)
                    close_case_button = panel.locator("#alterTreatmentOutcome")
                    if close_case_button.count() and close_case_button.is_visible():
                        return frame, close_case_button

        if attempt < 19:
            page.wait_for_timeout(500)

    return None, None


def select_radio_option_by_label(page: Page, label_text: str):
    label_pattern = re.compile(re.escape(label_text), re.IGNORECASE)

    for attempt in range(20):
        for frame in page.frames:
            role_radios = frame.get_by_role("radio", name=label_pattern)
            for radio_index in range(role_radios.count()):
                radio = role_radios.nth(radio_index)
                if radio.is_visible():
                    radio.scroll_into_view_if_needed(timeout=5_000)
                    radio.click(force=True)
                    if radio.get_attribute("type") == "radio" and radio.is_checked():
                        return frame
                    if radio.get_attribute("aria-checked") == "true":
                        return frame

            labels = frame.get_by_text(label_pattern)
            for label_index in range(labels.count()):
                label = labels.nth(label_index)
                if not label.is_visible():
                    continue

                label.scroll_into_view_if_needed(timeout=5_000)
                associated_radios = frame.get_by_label(label_pattern)
                for radio_index in range(associated_radios.count()):
                    radio = associated_radios.nth(radio_index)
                    if radio.get_attribute("type") == "radio":
                        radio.scroll_into_view_if_needed(timeout=5_000)
                        radio.check(force=True)
                        if radio.is_checked():
                            return frame

                label_element = label
                if label.evaluate("element => element.tagName !== 'LABEL'"):
                    parent_label = label.locator("xpath=ancestor::label[1]")
                    if parent_label.count():
                        label_element = parent_label

                if label_element.evaluate("element => element.tagName === 'LABEL'"):
                    nested_radio = label_element.locator('input[type="radio"]').first
                    if nested_radio.count():
                        nested_radio.scroll_into_view_if_needed(timeout=5_000)
                        nested_radio.check(force=True)
                        if nested_radio.is_checked():
                            return frame

                for depth in range(1, 7):
                    option_container = label_element.locator("xpath=" + "/.." * depth)
                    container_radios = option_container.locator('input[type="radio"]')
                    if container_radios.count() == 1:
                        radio = container_radios.first
                        radio.scroll_into_view_if_needed(timeout=5_000)
                        radio.check(force=True)
                        if radio.is_checked():
                            return frame

        if attempt < 19:
            page.wait_for_timeout(500)

    raise LookupError(f"Radio option '{label_text}' was not found in the page or its frames")


def search_case_by_patient_id(page: Page, patient_frame: pd.DataFrame) -> pd.DataFrame:
    search_field = page.locator("#navbarSearchInput").first
    if not search_field.count() or not search_field.is_visible():
        print("[SEARCH] Search Cases field is unavailable; stopping the row loop.")
        return patient_frame

    for row_number, (frame_index, record) in enumerate(patient_frame.iterrows(), start=1):
        episode_id = record["Episode_ID"]
        person_name = record["Person Name"]
        risk_factor = record["risk_factor"]
        print(f"[SEARCH] Processing workbook row {row_number} of {len(patient_frame)}.")

        if not search_field.is_visible():
            page.goto("https://nikshay.in/Dashboard/Overview", wait_until="domcontentloaded")
            search_field = page.locator("#navbarSearchInput").first

        search_field.click()
        page.wait_for_timeout(300)

        patient_id_option = page.get_by_text("Patient ID", exact=True).last
        if not patient_id_option.count() or not patient_id_option.is_visible():
            patient_frame.at[frame_index, "Remark"] = "Patient ID option unavailable"
            print(f"[SEARCH] Patient ID option unavailable on row {row_number}; skipping row.")
            continue
        patient_id_option.click(force=True)

        search_field = page.locator("#navbarSearchInput").first
        search_field.evaluate("element => element.removeAttribute('readonly')")
        search_field.fill(episode_id)

        search_button = page.locator("#navbarSearchButton")
        if not search_button.count() or not search_button.is_visible():
            patient_frame.at[frame_index, "Remark"] = "Search button unavailable"
            print(f"[SEARCH] Search button unavailable on row {row_number}; skipping row.")
            continue
        search_button.click(force=True)
        page.wait_for_timeout(1_500)

        search_field = page.locator("#navbarSearchInput").first
        if not search_field.count() or not search_field.is_visible():
            patient_frame.at[frame_index, "Remark"] = "Search field unavailable after search"
            print(f"[SEARCH] Search field unavailable after search on row {row_number}; skipping row.")
            continue

        search_field.click(force=True)
        page.wait_for_timeout(700)

        matching_names = page.get_by_text(person_name, exact=True)
        matching_visible_name = None
        for index in range(matching_names.count()):
            candidate = matching_names.nth(index)
            if candidate.is_visible():
                matching_visible_name = candidate
                break

        if matching_visible_name is None:
            patient_frame.at[frame_index, "Remark"] = "Matching Person Name not found"
            print(f"[SEARCH] No visible exact name match found on row {row_number}; skipping row.")
            continue

        matching_visible_name.click(force=True)
        page.wait_for_timeout(1_000)
        page.wait_for_timeout(2_000)
        print(f"[SEARCH] Selected the matching result for row {row_number}.")

        closed_notice = page.get_by_text("This case has been closed", exact=False).first
        if closed_notice.count() and closed_notice.is_visible():
            patient_frame.at[frame_index, "Remark"] = "This case has been closed"
            print(f"[SEARCH] Case is closed on row {row_number}; moving to next record.")
            continue

        enrollment_tab = page.get_by_role("tab", name="Enrollment", exact=True).first
        if not enrollment_tab.count():
            enrollment_tab = page.get_by_text("Enrollment", exact=True).last

        if enrollment_tab.count() and enrollment_tab.is_visible():
            enrollment_tab.click(force=True)
            page.wait_for_timeout(500)

            edit_details_buttons = page.locator('button:has-text("EDIT DETAILS")')
            edit_details = None
            for button_index in range(edit_details_buttons.count()):
                candidate = edit_details_buttons.nth(button_index)
                if candidate.is_visible():
                    edit_details = candidate
                    break

            try:
                if edit_details is None:
                    raise LookupError("No visible EDIT DETAILS button was found")
                edit_details.wait_for(state="visible", timeout=5_000)
                edit_details.scroll_into_view_if_needed(timeout=5_000)
                try:
                    edit_details.click(timeout=3_000)
                except Exception:
                    edit_details.click(force=True, timeout=3_000)
                page.wait_for_timeout(1_000)

                select_caste_others(page)
                if risk_factor:
                    select_risk_factors(page, risk_factor)
                    risk_remark = "risk_factor synchronized from workbook"
                else:
                    risk_remark = "risk_factor blank in workbook; existing selections left unchanged"

                confirmation = click_update_button(page)
                outcomes_tabs = page.get_by_role("tab", name="Outcomes", exact=True)
                if not outcomes_tabs.count():
                    outcomes_tabs = page.get_by_text("Outcomes", exact=True)

                outcomes_tab = None
                for tab_index in range(outcomes_tabs.count()):
                    candidate = outcomes_tabs.nth(tab_index)
                    if candidate.is_visible():
                        outcomes_tab = candidate
                        break

                if outcomes_tab is None:
                    raise LookupError("Outcomes tab was not found after Update confirmation")
                outcomes_tab.click(force=True)
                close_case_frame, close_case_control = find_close_case_control(page)

                if close_case_control is None:
                    raise LookupError(
                        "Could not find a Close Case button beside the full negative-test message"
                    )
                frame_description = close_case_frame.name or close_case_frame.url or "main document"
                if not close_case_control.is_enabled():
                    raise RuntimeError("Close Case button is disabled")
                close_case_control.scroll_into_view_if_needed(timeout=5_000)
                print(f"[SEARCH] Full negative-test message and its Close Case button found in {frame_description}.")
                try:
                    close_case_control.click(timeout=5_000)
                except Exception:
                    close_case_control.click(force=True, timeout=5_000)
                page.wait_for_timeout(1_000)
                print(f"[SEARCH] Clicked Close Case for row {row_number}.")

                option_frame = select_radio_option_by_label(page, "Case not diagnosed as TB")
                print(
                    f"[SEARCH] Selected 'Case not diagnosed as TB' for row {row_number} "
                    f"in frame {option_frame.name or option_frame.url or 'main document'}."
                )

                patient_frame.at[frame_index, "Remark"] = (
                    f"Complete: {confirmation}; Close Case submitted; "
                    "Case not diagnosed as TB selected; "
                    f"caste Others selected; {risk_remark}"
                )
                submit_frame = None
                submit_button = None
                for attempt in range(20):
                    for frame in page.frames:
                        candidate = frame.locator("#submitTreatmentOutcome").first
                        if candidate.count() and candidate.is_visible():
                            submit_frame = frame
                            submit_button = candidate
                            break
                    if submit_button is not None:
                        break
                    if attempt < 19:
                        page.wait_for_timeout(500)

                if submit_button is None or submit_frame is None:
                    raise LookupError("Submit button #submitTreatmentOutcome did not appear")
                if not submit_button.is_enabled():
                    raise RuntimeError("Submit button #submitTreatmentOutcome is disabled")
                submit_button.scroll_into_view_if_needed(timeout=5_000)
                submit_button.click(timeout=5_000)
                page.wait_for_timeout(1_000)
                print(
                    f"[SEARCH] Clicked Submit for row {row_number} "
                    f"in frame {submit_frame.name or submit_frame.url or 'main document'}."
                )
                
                return patient_frame
            except Exception as error:
                patient_frame.at[frame_index, "Remark"] = f"Enrollment form update failed: {error}"
                print(f"[SEARCH] Could not update enrollment form for row {row_number}: {error}")
        else:
            patient_frame.at[frame_index, "Remark"] = "Enrollment tab not found"
            print(f"[SEARCH] Enrollment tab not found on row {row_number}.")

    print(
        f"[SEARCH] Completed {len(patient_frame)} rows; "
        f"{(patient_frame['Remark'] == 'This case has been closed').sum()} closed cases, "
        f"{patient_frame['Remark'].str.startswith('Complete: Basic Details Updated', na=False).sum()} updates confirmed."
    )
    return patient_frame


def main() -> None:
    SESSION_DIR.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as playwright:
        context = playwright.chromium.launch_persistent_context(
            user_data_dir=str(SESSION_DIR),
            headless=False,
            viewport=None,
            args=["--kiosk", "--disable-features=Translate", "--start-maximized"],
        )

        attach_context_handlers(context)

        page = context.pages[0] if context.pages else context.new_page()
        attach_message_handlers(page)
        page.on("dialog", handle_dialog)

        page.goto(TARGET_URL, wait_until="domcontentloaded")

        open_login_from_home(page)
        login_if_required(page)
        click_existing_session_overview(page)
        patient_frame = None
        if page.locator("#navbarSearchInput").count() and page.locator("#navbarSearchInput").is_visible():
            patient_frame = load_patient_rows()
            patient_frame = search_case_by_patient_id(page, patient_frame)
        else:
            print("[SEARCH] Not signed in to the dashboard; workbook rows were not searched.")

        if patient_frame is not None:
            OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
            patient_frame.to_excel(OUTPUT_FILE, index=False)
            print(f"[OUTPUT] Saved results to {OUTPUT_FILE}")

        print(f"Opened {TARGET_URL}")
        print("The browser session is saved in the session folder.")
        print("Close the browser window or press Enter in this terminal to exit.")
        input()

        context.close()


if __name__ == "__main__":
    main()
