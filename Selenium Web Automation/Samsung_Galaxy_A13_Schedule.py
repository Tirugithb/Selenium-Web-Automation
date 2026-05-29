import requests
from bs4 import BeautifulSoup
import re
import pandas as pd
import urllib3
import os
import time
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

# Setup logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger()

def scrape_data_and_send_email():
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

    url = "https://doc.samsungmobile.com/SM-A135U1/023134220518/mlt.html"
    response = requests.get(url, verify=False)

    if response.status_code == 200:
        # Fix for encoding issue (prevents garbled text like â¢)
        response.encoding = 'utf-8'
        soup = BeautifulSoup(response.text, 'html.parser')

        build_numbers = []
        android_versions = []
        release_dates = []
        security_patches = []
        summaries = []

        for div in soup.find_all('div'):
            text = div.get_text()

            build_matches = re.findall(r'Build Number\s*:\s*([A-Z0-9]+)', text)
            version_matches = re.findall(r'Android version\s*:\s*(T|S|U)\s*\(Android\s*(\d+)\)', text)
            release_matches = re.findall(r'Release Date\s*:\s*([\d\-]+)', text)
            security_matches = re.findall(r'Security patch level\s*:\s*([\d\-]+)', text)

            build_numbers.extend(build_matches)
            android_versions.extend([f"{letter} (Android {number})" for letter, number in version_matches])
            release_dates.extend(release_matches)
            security_patches.extend(security_matches)

        # Extract latest summary
        first_summary_span = soup.find('span', style='font-size: 10.5pt')
        latest_summary = first_summary_span.text.strip() if first_summary_span else "No summary found"
        summaries = [latest_summary] * len(release_dates)

        # Create DataFrame
        df = pd.DataFrame({
            'Build Number': build_numbers,
            'Android Version': android_versions,
            'Release Date': release_dates,
            'Security patch level': security_patches,
            'Website Link': [url] * len(release_dates),
            'Summary': summaries
        })

        df_first_row = df.head(1)
        print(df_first_row)

        # Save to Excel
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_dir = r"C:\Users\svc-systems-testpc\OneDrive - Medtronic PLC\Desktop\Samsung A13 and A4P"
        os.makedirs(output_dir, exist_ok=True)
        filename = os.path.join(output_dir, f"Samsung_Galaxy_A13_(SM-A135U1)_{timestamp}.xlsx")
        df_first_row.to_excel(filename, index=False)
        print(f"\nRelease details saved to {filename}")

        # Send Email                  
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


        # Email settings
        # Get emails from subprocess
        if len(sys.argv) > 1:            
            raw_emails = sys.argv[1].replace(";", ",")
        else:            
            raw_emails = "svc-systems-testpc@medtronic.com"
            
        # Split and clean
        receiver_email_list = [e.strip() for e in raw_emails.split(",") if e.strip()]
        print("Final receiver_email_list before sending:", receiver_email_list)

        subject = "Samsung Galaxy A13 (SM-A135U1)"
        body = f"""Hello,

Please find attached the Samsung OS patch update information for Galaxy A13 (SM-A135U1). For more details, please refer to the link below.

Website Link: {url}

Best regards,
Mobile Platform Team
"""

        send_email_with_outlook(subject, body, filename, receiver_email_list)

    else:
        print(f"Error fetching page: HTTP {response.status_code}")

if __name__ == "__main__":
    scrape_data_and_send_email()
