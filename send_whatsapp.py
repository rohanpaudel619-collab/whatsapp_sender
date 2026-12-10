from pathlib import Path
import random
import time
import urllib.parse
import pandas as pd

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait


# --- Paths (update these to match your setup) ---
EXCEL_PATH = r"F:\whatsapp_sender\contacts.xlsx"
IMAGE_PATH = r"F:\whatsapp_sender\shared_photo.jpg"
BRAVE_PATH = r"C:\Program Files\BraveSoftware\Brave-Browser\Application\brave.exe"
PROFILE_PATH = r"F:\whatsapp_sender\brave_profile"

SENT_LOG_PATH = Path(r"F:\whatsapp_sender\sent_contacts.txt")
UNSENT_LOG_PATH = Path(r"F:\whatsapp_sender\unsent_contacts.txt")

MIN_BATCH_SENDS = 15
MAX_BATCH_SENDS = 30


def play_completion_sound() -> None:
    """Play a short melody when the batch is done (Windows)."""

    try:
        import winsound

        # Ascending three-note chime, repeated twice
        for _ in range(2):
            for freq, dur in (
                (880, 200),
                (1100, 200),
                (1320, 350)
            ):
                winsound.Beep(freq, dur)

            time.sleep(0.4)

    except Exception:
        # Fallback for non-Windows systems: terminal bell
        print("\a\a\a", end="", flush=True)


def get_row_range_batch(df: pd.DataFrame) -> pd.DataFrame:
    """Ask user for START and END Excel rows, inclusive."""

    total_rows = len(df)
    min_excel_row = 2
    max_excel_row = total_rows + 1

    print(
        f"\nLoaded sheet with {total_rows} data rows "
        f"(Excel rows {min_excel_row} to {max_excel_row})."
    )

    name_col = "Name" if "Name" in df.columns else df.columns[0]
    phone_col = (
        "Phone"
        if "Phone" in df.columns
        else df.columns[min(1, len(df.columns) - 1)]
    )

    while True:
        try:
            start_row = int(
                input(
                    f"Enter START row "
                    f"({min_excel_row} to {max_excel_row}): "
                ).strip()
            )

            end_row = int(
                input(
                    f"Enter END row "
                    f"({start_row} to {max_excel_row}): "
                ).strip()
            )

            if start_row < min_excel_row or end_row > max_excel_row:
                print(
                    f"Please enter rows between "
                    f"{min_excel_row} and {max_excel_row}."
                )
                continue

            if end_row < start_row:
                print(
                    "END row must be greater than or equal "
                    "to START row."
                )
                continue

            break

        except ValueError:
            print(
                "Please enter valid whole numbers "
                "for start and end rows."
            )

    working_df = df[[name_col, phone_col]].copy()
    working_df.columns = ["Name", "Phone"]

    working_df.insert(
        0,
        "Excel_Row",
        range(2, total_rows + 2)
    )

    filtered_df = working_df[
        (working_df["Excel_Row"] >= start_row)
        & (working_df["Excel_Row"] <= end_row)
    ].copy()

    print(
        f"Selected Excel rows {start_row} to {end_row} "
        f"inclusive ({len(filtered_df)} rows)."
    )

    return filtered_df


def normalize_nepal_phone(raw_val: object) -> str:
    """
    Normalize Nepali phone numbers to 977 + 10-digit number.

    10 digits:
        9841234567 -> 9779841234567

    11 digits starting with 0:
        09841234567 -> 9779841234567

    13 digits starting with 977:
        9779841234567 -> 9779841234567

    Returns an empty string if invalid.
    """

    if raw_val is None or pd.isna(raw_val):
        return ""

    s = str(raw_val).strip()

    if not s or s.lower() == "nan":
        return ""

    if s.endswith(".0"):
        s = s[:-2]

    digits = "".join(ch for ch in s if ch.isdigit())

    if len(digits) == 10:
        digits = "977" + digits

    elif len(digits) == 11 and digits.startswith("0"):
        digits = "977" + digits[1:]

    if len(digits) == 13 and digits.startswith("977"):
        return digits

    return ""


def delivery_status_label(
    msg_sent: bool,
    photo_sent: bool
) -> str:
    """Return a label describing message/photo delivery."""

    if msg_sent and photo_sent:
        return "msg_sent_and_photo_sent"

    if msg_sent and not photo_sent:
        return "msg_sent_but_photo_not_sent"

    if not msg_sent and photo_sent:
        return "msg_not_sent_but_photo_sent"

    return "msg_not_sent_and_photo_not_sent"


def load_logged_phones(file_path: Path) -> set[str]:
    """Read phone numbers already recorded in a log file."""

    if not file_path.exists():
        return set()

    phones = set()

    for line in file_path.read_text(
        encoding="utf-8"
    ).splitlines():

        part = line.split("|", 1)[0].strip()

        digits = "".join(
            ch for ch in part if ch.isdigit()
        )

        if digits:
            phones.add(digits)

    return phones


def record_unsent(
    phone_or_id: str,
    name: str,
    status: str,
    detail: str = ""
) -> None:
    """Record an unsent contact with explicit status."""

    UNSENT_LOG_PATH.parent.mkdir(
        parents=True,
        exist_ok=True
    )

    identifier = str(phone_or_id).strip() or "INVALID"
    clean_name = str(name).strip() or "Unknown"

    new_line = (
        f"{identifier} | {clean_name} | {status}"
        + (f" | {detail}" if detail else "")
    )

    existing_lines = (
        UNSENT_LOG_PATH.read_text(
            encoding="utf-8"
        ).splitlines()
        if UNSENT_LOG_PATH.exists()
        else []
    )

    updated_lines = []
    replaced = False

    for line in existing_lines:
        existing_id = line.split("|", 1)[0].strip()

        if existing_id == identifier:
            if not replaced:
                updated_lines.append(new_line)
                replaced = True
        else:
            updated_lines.append(line)

    if not replaced:
        updated_lines.append(new_line)

    UNSENT_LOG_PATH.write_text(
        "\n".join(updated_lines) + "\n",
        encoding="utf-8"
    )


def append_sent_contact(
    phone: str,
    name: str
) -> None:
    """Append a fully delivered contact to sent log."""

    SENT_LOG_PATH.parent.mkdir(
        parents=True,
        exist_ok=True
    )

    if phone in load_logged_phones(SENT_LOG_PATH):
        return

    with SENT_LOG_PATH.open(
        "a",
        encoding="utf-8"
    ) as f:

        f.write(
            f"{phone} | {name} | "
            f"msg_sent_and_photo_sent\n"
        )


def remove_from_log(
    file_path: Path,
    phone: str
) -> None:
    """Remove a phone number from a log file."""

    if not file_path.exists() or not phone:
        return

    kept_lines = []

    for line in file_path.read_text(
        encoding="utf-8"
    ).splitlines():

        part = line.split("|", 1)[0].strip()

        digits = "".join(
            ch for ch in part if ch.isdigit()
        )

        if digits != phone:
            kept_lines.append(line)

    file_path.write_text(
        "\n".join(kept_lines)
        + ("\n" if kept_lines else ""),
        encoding="utf-8"
    )


def wait_with_duplicate_check(
    delay_seconds: float,
    next_phone: str
) -> bool:
    """Sleep in intervals and check whether next phone was sent."""

    end_time = time.monotonic() + delay_seconds

    while True:
        if (
            next_phone
            and next_phone in load_logged_phones(
                SENT_LOG_PATH
            )
        ):
            return True

        remaining = end_time - time.monotonic()

        if remaining <= 0:
            break

        time.sleep(min(1.0, remaining))

    return (
        next_phone in load_logged_phones(SENT_LOG_PATH)
        if next_phone
        else False
    )


def is_unregistered_or_invalid_popup(
    driver: webdriver.Chrome
) -> bool:
    """Detect WhatsApp popup for invalid/unregistered numbers."""

    popups = driver.find_elements(
        By.XPATH,
        '//*[@role="dialog"]//*['
        'contains(translate(text(), "INVALID", "invalid"), "invalid") '
        'or contains(translate(text(), '
        '"NOT ON WHATSAPP", "not on whatsapp"), '
        '"not on whatsapp") '
        'or contains(translate(text(), '
        '"PHONE NUMBER", "phone number"), '
        '"phone number")]'
    )

    if popups:
        ok_btns = driver.find_elements(
            By.XPATH,
            '//*[@role="dialog"]//button | '
            '//*[@role="dialog"]//*[@role="button"]'
        )

        for btn in ok_btns:
            try:
                driver.execute_script(
                    "arguments[0].click();",
                    btn
                )
                break

            except Exception:
                continue

        return True

    return False


# =========================================================
# PHOTO UPLOAD (NO FILE EXPLORER WINDOW)
# =========================================================

BLOCK_FILE_DIALOG_JS = """
    if (!window.__fileDialogBlocked) {
        window.__fileDialogBlocked = true;
        const originalClick = HTMLInputElement.prototype.click;
        HTMLInputElement.prototype.click = function () {
            if (this.type === 'file') { return; }
            return originalClick.apply(this, arguments);
        };
    }
"""


def find_photo_file_input(
    driver: webdriver.Chrome
):
    """
    Find the normal WhatsApp media file input.

    Prefer an input accepting both image and video.
    This helps avoid selecting a sticker-only input.
    """

    candidates = driver.find_elements(
        By.XPATH,
        '//input[@type="file"]'
    )

    for inp in candidates:
        try:
            accept = (
                inp.get_attribute("accept") or ""
            ).lower()

            print(
                f"  [Debug] File input accept='{accept}'"
            )

            if (
                "image" in accept
                and "video" in accept
            ):
                return inp

        except Exception:
            continue

    return None


def open_attach_menu(
    driver: webdriver.Chrome,
    wait: WebDriverWait
):
    """
    Open the Attach menu so WhatsApp renders its file inputs.

    The native file explorer is blocked: the page's click() on
    file inputs is disabled, so even if the 'Photos & Videos'
    item has to be clicked as a fallback, no dialog opens.
    We then set the file directly on the input with send_keys().
    """

    # Block the native file dialog for this page load
    driver.execute_script(BLOCK_FILE_DIALOG_JS)

    attach_button = wait.until(
        EC.element_to_be_clickable(
            (
                By.XPATH,
                '//button[@title="Attach"] | '
                '//button[@aria-label="Attach"] | '
                '//div[@title="Attach"] | '
                '//div[@aria-label="Attach"]'
            )
        )
    )

    driver.execute_script(
        "arguments[0].click();",
        attach_button
    )

    time.sleep(1)

    # If the media input already exists, no menu click is needed
    if find_photo_file_input(driver) is not None:
        return

    # Fallback: click "Photos & Videos" so WhatsApp creates the
    # input. The dialog stays closed because click() is blocked.
    menu_xpath = (
        '//*[self::button or @role="button"]'
        '[contains(translate(normalize-space(.), '
        '"PHOTOS & VIDEOS", "photos & videos"), '
        '"photos & videos")]'
        ' | '
        '//*[self::button or @role="button"]'
        '[contains(translate(@aria-label, '
        '"PHOTOS & VIDEOS", "photos & videos"), '
        '"photos & videos")]'
        ' | '
        '//*[self::button or @role="button"]'
        '[contains(translate(@title, '
        '"PHOTOS & VIDEOS", "photos & videos"), '
        '"photos & videos")]'
    )

    photo_video_option = wait.until(
        EC.element_to_be_clickable(
            (By.XPATH, menu_xpath)
        )
    )

    driver.execute_script(
        "arguments[0].click();",
        photo_video_option
    )


def find_media_send_button(
    driver: webdriver.Chrome
):
    """Find the visible send button on media preview."""

    xpaths = [
        '//*[@role="button" and '
        '@aria-label="Send 1 selected"]',

        '//*[@role="button" and '
        'starts-with(@aria-label, "Send ")]',

        '//button[@aria-label="Send 1 selected" '
        'or starts-with(@aria-label, "Send ")]',
    ]

    for xp in xpaths:
        elements = driver.find_elements(
            By.XPATH,
            xp
        )

        for el in reversed(elements):
            try:
                if el.is_displayed():
                    return el

            except Exception:
                continue

    return None


def send_photo_from_preview(
    driver: webdriver.Chrome
) -> bool:
    """
    Click the media preview send button
    and confirm that the preview closes.
    """

    deadline = time.monotonic() + 10
    send_btn = None

    while time.monotonic() < deadline:
        send_btn = find_media_send_button(driver)

        if send_btn is not None:
            break

        time.sleep(0.4)

    if send_btn is None:
        raise RuntimeError(
            "Photo preview send button did not appear."
        )

    print(
        "  [Debug] Clicking preview button "
        f"aria-label='{send_btn.get_attribute('aria-label')}'"
    )

    clicked = False

    for fn in (
        lambda: (
            driver.execute_script(
                "arguments[0].scrollIntoView("
                "{block: 'center'});",
                send_btn
            ),
            send_btn.click(),
        ),

        lambda: driver.execute_script(
            "arguments[0].click();",
            send_btn
        ),
    ):

        try:
            fn()
            clicked = True
            break

        except Exception:
            continue

    if not clicked:
        raise RuntimeError(
            "Could not click media preview send button."
        )

    dismiss_deadline = time.monotonic() + 6

    while time.monotonic() < dismiss_deadline:
        if find_media_send_button(driver) is None:
            return True

        time.sleep(0.3)

    raise RuntimeError(
        "Preview send button remained visible "
        "after clicking."
    )


# =========================================================
# LOAD EXCEL AND SELECT ROW RANGE
# =========================================================

df = pd.read_excel(
    EXCEL_PATH,
    dtype=str
)

batch_df = get_row_range_batch(df)

max_sends_this_run = random.randint(
    MIN_BATCH_SENDS,
    MAX_BATCH_SENDS
)

sent_this_run = 0

print(
    f"\nBatch stop limit for this run: "
    f"{max_sends_this_run} sent messages "
    f"(random between {MIN_BATCH_SENDS} "
    f"and {MAX_BATCH_SENDS})."
)


# =========================================================
# CONFIGURE BRAVE WITH SELENIUM
# =========================================================

options = Options()

options.binary_location = BRAVE_PATH

options.add_argument(
    rf"--user-data-dir={PROFILE_PATH}"
)

options.add_experimental_option(
    "excludeSwitches",
    ["enable-automation"]
)

options.add_experimental_option(
    "detach",
    True
)

driver = webdriver.Chrome(
    options=options
)

wait = WebDriverWait(
    driver,
    30
)

driver.get(
    "https://web.whatsapp.com"
)

input(
    "Scan the QR code if needed, wait until "
    "your chats load, then press Enter..."
)


# =========================================================
# PROCESS CONTACTS
# =========================================================

rows_list = list(
    batch_df.iterrows()
)

for i, (_, row) in enumerate(rows_list):

    if sent_this_run >= max_sends_this_run:
        print(
            f"\nReached run limit of "
            f"{max_sends_this_run} sent messages. "
            f"Stopping program."
        )
        break

    excel_row = row["Excel_Row"]

    name = (
        str(row["Name"]).strip()
        if pd.notna(row["Name"])
        else ""
    )

    raw_phone_display = (
        str(row["Phone"]).strip()
        if pd.notna(row["Phone"])
        else ""
    )

    phone = normalize_nepal_phone(
        row["Phone"]
    )

    next_phone = (
        normalize_nepal_phone(
            rows_list[i + 1][1]["Phone"]
        )
        if i + 1 < len(rows_list)
        else ""
    )

    # 1. Invalid phone number pre-check
    if not phone:

        status = delivery_status_label(
            msg_sent=False,
            photo_sent=False
        )

        invalid_tag = (
            f"ROW_{excel_row}_INVALID"
        )

        print(
            f"[Row {excel_row}] {invalid_tag} "
            f"for {name or 'Unknown'} "
            f"(raw: '{raw_phone_display}') "
            f"[{status}]"
        )

        record_unsent(
            invalid_tag,
            name or "Unknown",
            status,
            f"raw='{raw_phone_display}'"
        )

        continue

    # 2. Skip if already sent
    if phone in load_logged_phones(
        SENT_LOG_PATH
    ):

        print(
            f"[Row {excel_row}] Skipped "
            f"{name} ({phone}): already in "
            f"{SENT_LOG_PATH.name}"
        )

        remove_from_log(
            UNSENT_LOG_PATH,
            phone
        )

        continue

    # 3. Message
    message = (
        f"Dear {name},\n\n"
        "Custom Message here!"
    )

    encoded_msg = urllib.parse.quote(
        message
    )

    driver.get(
        f"https://web.whatsapp.com/send?"
        f"phone={phone}&text={encoded_msg}"
    )

    msg_sent = False
    photo_sent = False

    step = "Step 0 (check registered number)"

    try:

        # Check if number is registered
        unregistered = False

        poll_deadline = (
            time.monotonic() + 12
        )

        while time.monotonic() < poll_deadline:

            if is_unregistered_or_invalid_popup(
                driver
            ):
                unregistered = True
                break

            boxes = driver.find_elements(
                By.XPATH,
                '//div[@contenteditable="true"]'
                '[@role="textbox"]'
            )

            if boxes:
                break

            time.sleep(0.5)

        if unregistered:

            status = delivery_status_label(
                msg_sent=False,
                photo_sent=False
            )

            print(
                f"[Row {excel_row}] Skipped "
                f"{name} ({phone}): "
                f"not on WhatsApp [{status}]"
            )

            record_unsent(
                phone,
                name,
                status,
                "not_on_whatsapp"
            )

            if (
                sent_this_run < max_sends_this_run
                and i + 1 < len(rows_list)
            ):
                wait_with_duplicate_check(
                    random.uniform(4, 8),
                    next_phone
                )

            continue

        # 4. Send text message
        step = "Step 1 (send text)"

        msg_box = wait.until(
            EC.element_to_be_clickable(
                (
                    By.XPATH,
                    '//div[@contenteditable="true"]'
                    '[@role="textbox"]'
                )
            )
        )

        time.sleep(1)

        msg_box.send_keys(
            Keys.ENTER
        )

        time.sleep(2)

        msg_sent = True

        # 5. Open Attach menu (file explorer is blocked)
        step = "Step 2 (open attach menu)"

        open_attach_menu(
            driver,
            wait
        )

        time.sleep(1)

        # 6. Select the correct file input
        step = "Step 3 (Photos & Videos file input)"

        wait.until(
            lambda d:
            find_photo_file_input(d) is not None
        )

        file_input = find_photo_file_input(
            driver
        )

        if file_input is None:
            raise RuntimeError(
                "Could not find Photos & Videos "
                "upload input. Check debug output."
            )

        print(
            "  [Debug] Selected media input "
            f"accept='{file_input.get_attribute('accept')}'"
        )

        file_input.send_keys(
            str(Path(IMAGE_PATH).resolve())
        )

        time.sleep(2)

        # 7. Send photo from preview
        step = "Step 4 (send photo)"

        photo_sent = send_photo_from_preview(
            driver
        )

        time.sleep(1)

        # 8. Update logs
        append_sent_contact(
            phone,
            name
        )

        remove_from_log(
            UNSENT_LOG_PATH,
            phone
        )

        sent_this_run += 1

        print(
            f"[Row {excel_row}] Sent to "
            f"{name} ({phone}) "
            f"[{delivery_status_label(msg_sent, photo_sent)}] "
            f"({sent_this_run}/{max_sends_this_run} "
            f"in this batch)"
        )

        # Stop when batch limit reached
        if sent_this_run >= max_sends_this_run:

            print(
                f"\nBatch stop limit of "
                f"{max_sends_this_run} reached. "
                f"Stopping program."
            )

            break

    except Exception as e:

        status = delivery_status_label(
            msg_sent=msg_sent,
            photo_sent=photo_sent
        )

        record_unsent(
            phone,
            name,
            status,
            f"failed_at_{step}"
        )

        print(
            f"[Row {excel_row}] Issue for "
            f"{name} ({phone}) at {step} "
            f"[{status}]: {e}"
        )

    # 9. Wait before next contact
    if (
        sent_this_run < max_sends_this_run
        and i + 1 < len(rows_list)
    ):

        wait_seconds = round(
            random.uniform(15, 30),
            1
        )

        print(
            f"Waiting {wait_seconds} "
            f"seconds before next message..."
        )

        already_sent_next = (
            wait_with_duplicate_check(
                wait_seconds,
                next_phone
            )
        )

        if already_sent_next:
            print(
                f"Next number ({next_phone}) "
                f"is already marked sent in "
                f"{SENT_LOG_PATH.name}; "
                f"it will be skipped."
            )


print(
    f"Run finished. Total sent in this run: "
    f"{sent_this_run}/{max_sends_this_run}. "
    f"Brave tab left open."
)

play_completion_sound()