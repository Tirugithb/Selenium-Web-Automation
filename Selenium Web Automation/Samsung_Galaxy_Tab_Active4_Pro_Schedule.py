import time
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
import re
import pandas as pd
from bs4 import BeautifulSoup
import os
import win32com.client as win32
from datetime import datetime
import logging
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

# === Setup logging ===
log_dir = r"C:\Users\svc-systems-testpc\OneDrive - Medtronic PLC\Desktop\Log files"
os.makedirs(log_dir, exist_ok=True)
log_filename = os.path.join(log_dir, f"samsung_update_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    handlers=[
        logging.FileHandler(log_filename),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger()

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
        msg = MIMEMultipart()
        msg["From"] = MAIL_FROM
        # RFC style: comma-separated, not semicolon
        msg["To"] = ", ".join(cleaned_recipients)
        msg["Subject"] = subject
        msg.attach(MIMEText(body, "plain"))

        # Attachment (optional)
        if attachment_path and os.path.exists(attachment_path):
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
            print(f"WARNING: attachment not found or not provided: {attachment_path}")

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

        print(f"Email sent to {', '.join(cleaned_recipients)} with attachment:\n{attachment_path}")

    except Exception as e:
        print(f"Failed to send email via SMTP: {e}")

def scrape_data_and_send_email():
    logger.info("Script started.")

    # Step 1: Initialize Chrome WebDriver and open the URL
    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()))
    url = 'https://doc.samsungmobile.com/SM-T630/XAR/doc.html'
    driver.get(url)

    # Step 2: Wait for the iframe and switch to it
    wait = WebDriverWait(driver, 20)
    iframe = wait.until(EC.presence_of_element_located((By.ID, 'iframe_ctx')))
    driver.switch_to.frame(iframe)

    # Step 3: Allow time for content to load
    time.sleep(5)

    # Step 4: Extract the document body and parse HTML
    document_body = driver.find_element(By.TAG_NAME, 'body').get_attribute('innerHTML')
    soup = BeautifulSoup(document_body, 'html.parser')

    # Step 5: Extract the latest summary
    first_summary_span = soup.find('span', style='font-size: 10.5pt')
    latest_summary = first_summary_span.text.strip() if first_summary_span else "No summary found"

    # Step 6: Regex extraction
    build_number_pattern = r'Build\s*Number\s*[:\s]*<\/strong>\s*([A-Z0-9]+)'
    android_version_pattern = r'Android\s*version\s*[:\s]*<\/strong>\s*([A-Za-z0-9\s\(\)]+)'
    release_date_pattern = r'Release\s*Date\s*[:\s]*<\/strong>\s*([\d\-]+)'
    security_patch_pattern = r'Security\s*patch\s*level\s*[:\s]*<\/strong>\s*([\d\-]+)'

    build_number = re.search(build_number_pattern, document_body)
    android_version = re.search(android_version_pattern, document_body)
    release_date = re.search(release_date_pattern, document_body)
    security_patch_level = re.search(security_patch_pattern, document_body)

    # Step 7: Prepare the data
    data = {
        'Build Number': [build_number.group(1) if build_number else 'Not found'],
        'Android Version': [android_version.group(1) if android_version else 'Not found'],
        'Release Date': [release_date.group(1) if release_date else 'Not found'],
        'Security Patch Level': [security_patch_level.group(1) if security_patch_level else 'Not found'],
        'Website Link': [url],
        'Latest Summary': [latest_summary]
    }

    df = pd.DataFrame(data)

    # Step 8: Save to Excel
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_dir = r"C:\Users\svc-systems-testpc\OneDrive - Medtronic PLC\Desktop\Samsung A13 and A4P"
    os.makedirs(output_dir, exist_ok=True)
    filename = os.path.join(output_dir, f"Samsung Galaxy Tab Active4 Pro (SM-T630)_{timestamp}.xlsx")
    df.to_excel(filename, index=False)
    logger.info(f"Data saved to {filename}")

    # Step 9: Send the email
    # Get emails from subprocess
    if len(sys.argv) > 1:            
        raw_emails = sys.argv[1].replace(";", ",")
    else:            
        raw_emails = "svc-systems-testpc@medtronic.com"
        
    # Split and clean
    receiver_email_list = [e.strip() for e in raw_emails.split(",") if e.strip()]
    print("Final receiver_email_list before sending:", receiver_email_list)   
    
    subject = "Samsung Galaxy Tab Active4 Pro (SM-T630)"
    body = f"""Hello,

Please find attached the Samsung update information for Galaxy Tab Active4 Pro (SM-T630). For more details, please refer to the link below.

Website Link: {url}

Best regards,
Mobile Platform Team
"""

    send_email_with_outlook(subject, body, filename, receiver_email_list)

    # Step 10: Clean up
    driver.quit()
    logger.info("Script finished.")

if __name__ == "__main__":
    scrape_data_and_send_email()
