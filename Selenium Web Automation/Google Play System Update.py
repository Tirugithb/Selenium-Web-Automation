import time
import re
import win32com.client as win32
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
import sys
import os
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders


SMTP_SERVER = "mail.medtronic.com"   # e.g. "smtp.office365.com" or internal relay
SMTP_PORT = 25                         # 25 (no TLS) or 587 (TLS)
SMTP_USER = None                       # e.g. "svc-systems-testpc@medtronic.com" or None if no auth
SMTP_PASS = None                       # password or None if no auth
SMTP_USE_TLS = False                   # True if your server supports STARTTLS, else False
MAIL_FROM   = "svc-systems-testpc@medtronic.com"   # From address

def format_updates_as_html_table(month_data_list):
    html = []
    html.append("""
        <style>
        table {border-collapse:collapse; width:100%; font-family: Arial, Helvetica, sans-serif;}
        th, td {border:1px solid #ccc; padding:8px; text-align:left;}
        th {background:#f7f7f7; font-size:18px;}
        td {font-size:15px; color:black; font-weight:normal;}
        .success {color:black;}
        .error {color:black;}
        .info {color:blue;}
        </style>
    """)
    html.append("<table>")
    html.append("<tr><th>Month</th><th>Google Play system update Status</th><th>Update Date</th><th>Details</th></tr>")
    for row in month_data_list:
        month, status_text, status_class, date, details = row
        html.append(f"<tr><td>{month}</td><td class='{status_class}'>{status_text}</td><td>{date}</td><td>{details}</td></tr>")
    html.append("</table>")
    return "".join(html)


def send_email_with_outlook(subject, body, attachment_path, receiver_email_list):
    try:
        # Clean recipient list: remove empty and whitespace-only entries
        cleaned_recipients = [e.strip() for e in receiver_email_list if e and e.strip()]

        print("Raw receiver_email_list:", receiver_email_list)
        print("Cleaned receiver_email_list:", cleaned_recipients)

        if not cleaned_recipients:
            print("ERROR: No valid recipient email addresses after cleaning.")
            return

        if not SMTP_SERVER:
            print("ERROR: SMTP_SERVER is not configured.")
            return

        # Build email
        # msg = MIMEMultipart()
        msg = MIMEMultipart("alternative")
        msg["From"] = MAIL_FROM
        # RFC style: comma-separated, not semicolon
        msg["To"] = ", ".join(cleaned_recipients)
        msg["Subject"] = subject
        # msg.attach(MIMEText(body, "plain"))
        #msg.attach(MIMEText(body, "html"))
        msg.attach(MIMEText(body, "html", "utf-8"))

        # Attachment (optional)
        if attachment_path:
            if os.path.exists(attachment_path):
                with open(attachment_path, "rb") as f:
                    part = MIMEBase("application", "octet-stream")
                    part.set_payload(f.read())
                encoders.encode_base64(part)
                part.add_header(
                    "Content-Disposition",
                    f'attachment; filename="{os.path.basename(attachment_path)}"',
                )
                msg.attach(part)
            else:
                print(f"WARNING: attachment not found: {attachment_path}")
        # Connect to SMTP
        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
            server.ehlo()

            # STARTTLS only if enabled AND supported by server
            if SMTP_USE_TLS:
                if server.has_extn("starttls"):
                    server.starttls()
                    server.ehlo()
                else:
                    print("WARNING: SMTP_USE_TLS=True but server doesn't support STARTTLS. Continuing without TLS.")

            # Login only if credentials provided
            if SMTP_USER and SMTP_PASS:
                server.login(SMTP_USER, SMTP_PASS)

            # IMPORTANT: pass cleaned_recipients explicitly, don't rely only on headers
            server.send_message(msg, from_addr=MAIL_FROM, to_addrs=cleaned_recipients)

        # print(f"Email sent to {', '.join(cleaned_recipients)} with attachment:\n{attachment_path}")
        print(f"Email sent to {', '.join(cleaned_recipients)}")

    except Exception as e:
        print(f"Failed to send email via SMTP: {e}")
        
# Get emails from subprocess
if len(sys.argv) > 1:            
    raw_emails = sys.argv[1].replace(";", ",")
else:            
    raw_emails = "svc-systems-testpc@medtronic.com"
    
# Split and clean
receiver_email_list = [e.strip() for e in raw_emails.split(",") if e.strip()]
print("Final receiver_email_list before sending:", receiver_email_list)

from selenium.webdriver.chrome.options import Options

# --- Chrome options to suppress Chromium logs ---
chrome_options = Options()
chrome_options.add_argument("--log-level=3")
chrome_options.add_argument("--disable-logging")
chrome_options.add_argument("--disable-gcm")
chrome_options.add_argument("--disable-background-networking")

# --- Create Chrome driver ---
service = Service(ChromeDriverManager().install())
driver = webdriver.Chrome(service=service, options=chrome_options)

# service = Service(ChromeDriverManager().install())
# driver = webdriver.Chrome(service=service)

URL = "https://support.google.com/product-documentation/answer/14343500?hl=en"
driver.get(URL)
driver.maximize_window()
time.sleep(5)

def scroll_down():
    driver.execute_script("window.scrollBy(0,800);")
    time.sleep(1)

def element_exists(xpath):
    try:
        driver.find_element(By.XPATH, xpath)
        return True
    except:
        return False

def safe_click(element):
    driver.execute_script("arguments[0].scrollIntoView(true);", element)
    time.sleep(1)
    driver.execute_script("arguments[0].click();", element)
    time.sleep(2)

months = ["december", "november", "october", "september", "august",
          "july", "june", "may", "april", "march", "february", "january"]

month_data_list = []

for month in months:
    month_display = month.capitalize() + " 2026"
    status_text, status_class, date, details = "", "", "", ""
    found_section = False
    root_xpath = None

    # Try collapsible zippy
    month_xpath = f"//*[@data-sc-zippy-id='{month}']"
    if element_exists(month_xpath):
        found_section = True
        month_button = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.XPATH, month_xpath))
        )
        if month_button.get_attribute("aria-expanded") == "false":
            safe_click(month_button)
        scroll_down()
        root_xpath = month_xpath
    else:
        # Try static header: <h2> or <h3> containing <strong>Month Year</strong>
        month_header_xpath = (
            f"//h2[strong[normalize-space(translate(.,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'))='{month} 2026']]"
            f"|//h3[strong[normalize-space(translate(.,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'))='{month} 2026']]"
        )
        static_headers = driver.find_elements(By.XPATH, month_header_xpath)
        if static_headers:
            found_section = True
            root_xpath = f"({month_header_xpath})[1]"
            scroll_down()
        else:
            status_text = "No section found"
            status_class = "error"
            month_data_list.append([month_display, status_text, status_class, "", ""])
            continue

    # Search for Google Play system updates under the found header
    #update_xpath = (
    #    f"{root_xpath}/following::h3[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), 'google play system #update')]"
    #)
    
    update_xpath = (
    f"{root_xpath}/following-sibling::*"
    f"[self::h3 or self::h4]"
    f"[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), 'google play system update')]"
    )
    update_headers = driver.find_elements(By.XPATH, update_xpath)

    found_update = False
    for header in update_headers:
        full_text = header.text.strip()
        if not full_text:
            continue
        match = re.search(r"\((\d{4}-\d{2}-\d{2})\)", full_text)
        release_date = match.group(1) if match else "No date found"
        try:
            details_element = header.find_element(By.XPATH, "following-sibling::ul[1]")
            li_elements = details_element.find_elements(By.TAG_NAME, 'li')
            meaningful_li = [li for li in li_elements if li.text.strip() and "no details" not in li.text.lower()]
            if meaningful_li:
                found_update = True
                update_text = "<br>".join([li.text.strip() for li in meaningful_li])
            else:
                update_text = "<span class='info'>No meaningful details found</span>"
        except:
            update_text = "<span class='info'>No details found</span>"
        if found_update:
            status_text = "Update Found"
            status_class = "success"
            date = release_date
            details = update_text
    if not found_update and found_section:
        status_text = "No Update"
        status_class = "error"
        date = ""
        details = ""

    month_data_list.append([month_display, status_text, status_class, date, details])
    scroll_down()

driver.quit()

# Add the greeting message at the top
greeting_html = """
<p>Hi Team,</p>
<p>Please find below the detailed Google Play System Updates for each month of 2026.</p>
<p>This report provides a monthly overview of key updates, including bug fixes, feature enhancements, and security improvements relevant to our products and services.</p>
<p>Kindly review the updates and let me know if you have any questions or need further information.</p>
"""

# Signature at the bottom
signature_html = "<p>Best regards,<br>Mobile Platform Team.</p>"

# Complete email body: intro + table + signature
email_body_html = greeting_html + format_updates_as_html_table(month_data_list) + signature_html

# Send the email
subject = "Google System Services Release Notes"
attachment_path = None  # Add file path if attachment is needed
send_email_with_outlook(subject, email_body_html, attachment_path, receiver_email_list)
