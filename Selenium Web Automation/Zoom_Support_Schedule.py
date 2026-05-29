import os
import logging
from datetime import datetime
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from bs4 import BeautifulSoup
import win32com.client as win32
from webdriver_manager.chrome import ChromeDriverManager
import time
import re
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

# === Setup Logging ===
log_dir = r"C:\Users\svc-systems-testpc\OneDrive - Medtronic PLC\Desktop\Log files"
os.makedirs(log_dir, exist_ok=True)
log_filename = os.path.join(log_dir, f"zoom_scrape_{datetime.now().strftime('%Y%m%d')}.log")

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(log_filename),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger()

def scrape_zoom_and_send_email():
    zoom_url = "https://support.zoom.com/hc/en/article?id=zm_kb&sysparm_article=KB0061222"
    logger.info("Starting Zoom scraping process...")

    chrome_options = Options()
    # chrome_options.add_argument("--headless")  # Uncomment if needed

    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=chrome_options)
    driver.get(zoom_url)

    release_data = []
    android_found = False

    try:
        WebDriverWait(driver, 30).until(EC.presence_of_element_located((By.TAG_NAME, "h3")))
        WebDriverWait(driver, 30).until(EC.presence_of_element_located((By.CLASS_NAME, "responsive-table")))

        soup = BeautifulSoup(driver.page_source, 'html.parser')

        h3_elements = soup.find_all('h3')
        released_date = h3_elements[0].get_text(strip=True) if h3_elements else "Unknown"
        logger.info(f"Released Date: {released_date}")

        table_elements = soup.find_all('table', class_='responsive-table')
        if table_elements:
            first_table = table_elements[0]
            platform_row = first_table.find_all('tr')[0]
            platforms = [col.get_text(strip=True) for col in platform_row.find_all(['th', 'td'])]

            version_row = first_table.find_all('tr')[1]
            versions = [col.get_text(strip=True) for col in version_row.find_all(['th', 'td'])]

            for platform, version in zip(platforms, versions):
                if "Android*" in platform:
                    version = "No Update" if version in ('--', '') else version
                    logger.info(f"{platform}: {version}")
                    release_data.append({
                        "Application": "Zoom Workplace app",
                        "Released Date": released_date,
                        "Server": platform,
                        "Version": version,
                        "Upcoming Release": "Details about upcoming releases will be posted as they become available."
                    })
                    android_found = True

            if not android_found:
                logger.info("No Android update found. Marking as 'No Update'.")
                release_data.append({
                    "Application": "Zoom Workplace app",
                    "Released Date": released_date,
                    "Server": "Android",
                    "Version": "No Update",
                    "Upcoming Release": "Details about upcoming releases will be posted as they become available."
                })

        else:
            logger.warning("No tables with class 'responsive-table' found.")

    finally:
        driver.quit()

    # Save data to Excel
    df_release_info = pd.DataFrame(release_data)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_dir = r"C:\Users\svc-systems-testpc\OneDrive - Medtronic PLC\Desktop\Zoom Workplace App"
    os.makedirs(output_dir, exist_ok=True)
    filename = os.path.join(output_dir, f"Zoom_Workplace_App_{timestamp}.xlsx")
    df_release_info.to_excel(filename, index=False)
    logger.info(f"Release details saved to {filename}.")

    # Send email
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

   
    # Get emails from subprocess
    if len(sys.argv) > 1:            
        raw_emails = sys.argv[1].replace(";", ",")
    else:            
        raw_emails = "svc-systems-testpc@medtronic.com"
        
    # Split and clean
    receiver_email_list = [e.strip() for e in raw_emails.split(",") if e.strip()]
    print("Final receiver_email_list before sending:", receiver_email_list)
    
    subject = "Release notes for the Zoom Workplace App"
    body = f"""Hello,

Please find attached the release notes for the Zoom Workplace app latest version. For more details, please refer to the link below.

Website Link: {zoom_url}

Best regards,
Mobile Platform Team"""

    send_email_with_outlook(subject, body, filename, receiver_email_list)


if __name__ == "__main__":
    logger.info("Script started.")
    scrape_zoom_and_send_email()
    logger.info("Script finished.")
