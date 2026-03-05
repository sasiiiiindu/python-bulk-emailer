Bulk Email Sender

A Python script designed to automate sending customized bulk emails with individual file attachments. This is especially useful for event management, sending out certificates, customized reports, or specific documents to a list of participants.s

Features

Excel Integration: Reads contact names, email addresses, and specific attachment paths from an Excel (.xlsx) file.

Customizable HTML Body: Supports personalized HTML email bodies (e.g., dynamically inserting the recipient's name).

Inline Images/Logos: Embeds a signature logo directly into the email body so it doesn't appear as a downloadable attachment.

Individual Attachments: Attaches a unique file for each recipient based on the path provided in the Excel sheet.

Single SMTP Connection: Connects to the email server once and sends all emails sequentially, making it fast and preventing account lockouts.

Prerequisites

Python 3.x installed on your system.

Required Python libraries: pandas and openpyxl.

You can install the required libraries using pip:

pip install pandas openpyxl


Setup & Configuration

Excel File (contacts.xlsx):
Create an Excel file in the same directory as the script. It must contain the following exact column headers in the first row:

Name: The recipient's name.

Email: The recipient's email address.

AttachmentPath: The relative or absolute path to the file to attach (e.g., documents/report_john.pdf). Leave blank if no attachment is needed for that user.

Signature Logo (logo.png):
Place your organization or event logo in the same directory and name it logo.png (or update the SIGNATURE_LOGO_PATH in the script).

Script Configuration:
Open bulk_emailer.py and update the CONFIGURATION section:

SENDER_EMAIL: Your email address.

SENDER_PASSWORD: Your email App Password (see note below).

SUBJECT: The subject line of your email.

HTML_TEMPLATE: Customize the HTML body to fit your message. Keep {name} where you want the recipient's name to appear.

⚠️ Security Note on Passwords

If you are using Gmail, you cannot use your standard account password. You must generate a 16-character App Password:

Go to your Google Account > Security.

Ensure 2-Step Verification is turned on.

Search for "App Passwords" and create a new one. Paste that 16-character string into SENDER_PASSWORD.

Usage

Once configured, run the script via your terminal or command prompt:

python bulk_emailer.py


The script will output its progress to the console, detailing successful sends and any errors (like missing attachments or invalid email addresses).