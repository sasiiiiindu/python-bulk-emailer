import smtplib
import pandas as pd
import os
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.image import MIMEImage
from email.mime.base import MIMEBase
from email import encoders

# ==========================================
# 1. CONFIGURATION
# ==========================================
SMTP_SERVER = "smtp.gmail.com"  # Change if using Outlook/Office365 (smtp.office365.com)
SMTP_PORT = 587
SENDER_EMAIL = "your_email@gmail.com"
SENDER_PASSWORD = "your_app_password_here" # Use an App Password, NOT your real password

EXCEL_FILE_PATH = "contacts.xlsx"
SIGNATURE_LOGO_PATH = "logo.png"

# The subject line of the email
SUBJECT = "Action Required: Your Attachments for commit.dev Version 4"

# ==========================================
# 2. HTML BODY TEMPLATE
# ==========================================
# Use {name} where you want the recipient's name to appear.
# The <img src="cid:signature_logo"> links to the embedded image below.
HTML_TEMPLATE = """
<html>
  <body style="font-family: Arial, sans-serif; color: #333333; line-height: 1.6;">
    <p>Hi <b>{name}</b>,</p>
    
    <p>Thank you for your continuous support. Please find your specific document attached to this email.</p>
    
    <p>If you have any questions regarding the upcoming event or the attached document, feel free to reply to this email.</p>
    
    <br>
    <p>Best regards,</p>
    <p><b>Project Management Team</b><br>
    <span style="color: #888888; font-size: 12px;">IEEE Computer Society Student Branch Chapter</span></p>
    <img src="cid:signature_logo" alt="Company Logo" style="width: 150px; height: auto;">
  </body>
</html>
"""

def send_bulk_emails():
    # Load the Excel sheet
    try:
        df = pd.read_excel(EXCEL_FILE_PATH)
        print(f"Loaded {len(df)} contacts from {EXCEL_FILE_PATH}")
    except Exception as e:
        print(f"Error loading Excel file: {e}")
        return

    # Connect to the SMTP server once for all emails
    try:
        print("Connecting to SMTP server...")
        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
        server.starttls()  # Secure the connection
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        print("Login successful!\n")
    except Exception as e:
        print(f"Failed to connect or login to SMTP server: {e}")
        return

    # Pre-load the signature image so we don't read it from disk for every single email
    signature_img_data = None
    if os.path.exists(SIGNATURE_LOGO_PATH):
        with open(SIGNATURE_LOGO_PATH, 'rb') as img_file:
            signature_img_data = img_file.read()
    else:
        print(f"Warning: Signature logo '{SIGNATURE_LOGO_PATH}' not found. Emails will be sent with a broken image link.")

    success_count = 0
    
    # Iterate through each row in the Excel sheet
    for index, row in df.iterrows():
        name = str(row.get('Name', '')).strip()
        recipient_email = str(row.get('Email', '')).strip()
        attachment_path = str(row.get('AttachmentPath', '')).strip()

        # Skip rows with missing email addresses
        if not recipient_email or pd.isna(recipient_email):
            continue

        print(f"Preparing email for {name} ({recipient_email})...")

        # Create the root message (related) to hold the HTML and inline images
        msg_root = MIMEMultipart('related')
        msg_root['Subject'] = SUBJECT
        msg_root['From'] = SENDER_EMAIL
        msg_root['To'] = recipient_email

        # Create the alternative part to hold text/html
        msg_alt = MIMEMultipart('alternative')
        msg_root.attach(msg_alt)

        # Personalize the HTML body
        personalized_html = HTML_TEMPLATE.format(name=name)
        msg_html = MIMEText(personalized_html, 'html')
        msg_alt.attach(msg_html)

        # Attach the inline signature logo
        if signature_img_data:
            img = MIMEImage(signature_img_data)
            # Define the Content-ID matching the HTML src="cid:signature_logo"
            img.add_header('Content-ID', '<signature_logo>')
            img.add_header('Content-Disposition', 'inline')
            msg_root.attach(img)

        # Attach the individual file, if specified and exists
        if pd.notna(attachment_path) and attachment_path:
            if os.path.exists(attachment_path):
                try:
                    with open(attachment_path, "rb") as f:
                        part = MIMEBase('application', 'octet-stream')
                        part.set_payload(f.read())
                    encoders.encode_base64(part)
                    
                    # Extract just the filename from the full path
                    filename = os.path.basename(attachment_path)
                    part.add_header(
                        'Content-Disposition',
                        f'attachment; filename="{filename}"'
                    )
                    msg_root.attach(part)
                except Exception as e:
                    print(f"  -> Error attaching file '{attachment_path}': {e}")
            else:
                print(f"  -> Warning: Attachment '{attachment_path}' not found for {name}.")

        # Send the email
        try:
            server.send_message(msg_root)
            print(f"  -> Successfully sent to {recipient_email}")
            success_count += 1
        except Exception as e:
            print(f"  -> Failed to send to {recipient_email}: {e}")

    # Close the SMTP server connection
    server.quit()
    print(f"\nFinished! Successfully sent {success_count} out of {len(df)} emails.")

if __name__ == "__main__":
    send_bulk_emails()