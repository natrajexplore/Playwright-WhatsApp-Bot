# Playwright-WhatsApp-Bot
WhatsApp Bot using Playwright

A browser automation script that logs into WhatsApp Web with Playwright, sends a message read from an Excel file, confirms it was delivered, and exports a report of the conversation to JSON and XLSX.

Built as a Playwright practice assignment covering the core skills: launching a browser, locating elements with XPath, filling inputs, waiting on dynamic state, capturing screenshots, and reading/writing Excel with openpyxl.

What it does
Launches Chromium (non-headless) and opens https://web.whatsapp.com/
Pauses 30 seconds so you can scan the QR code with your phone
Waits for the chat list to load
Reads the contact name and message text from contacts.xlsx
Searches for the contact, opens the chat, types the message, and sends it
Waits for the Sent or Delivered tick to appear before continuing
Saves a screenshot as contact1Msg.png
Scrapes the last four messages in the thread
Writes whatsapp_report_YYYY-MM-DD.json and whatsapp_report_YYYY-MM-DD.xlsx
Requirements
Python 3.10 or newer
A WhatsApp account on your phone (for the QR scan)
Setup
bash
git clone https://github.com/natrajexplore/Playwright-WhatsApp-Bot.git
cd Playwright-WhatsApp-Bot

python -m venv venv
# Windows
venv\Scripts\activate
# macOS / Linux
source venv/bin/activate

pip install playwright openpyxl
playwright install chromium
Input file

contacts.xlsx drives the run. The script reads row 2 of Sheet1:

Cell	Meaning	Example
A2	Contact name, exactly as it appears in your WhatsApp chat list	Thiru SE Coach
C2	Message text to send	Hi Thiru Bro, thanks for solving this error.

Column B is unused. The name in A2 must match the contact's display name character for character — the script clicks the chat by //span[@title='<name>'], so a mismatch will fail to find the chat.

Running it
bash
python playwright_assign.py

A Chromium window opens on WhatsApp Web. Scan the QR code with your phone within 30 seconds. The rest runs unattended.

Output
File	Contents
contact1Msg.png	Screenshot of the chat after the message is delivered
whatsapp_report_YYYY-MM-DD.json	Contact name, sent message, and the last four messages in the thread
whatsapp_report_YYYY-MM-DD.xlsx	Same data in a Test Results sheet

Sample JSON:

json
{
    "contactName1": "Thiru SE Coach",
    "message": "Hi Thiru Bro, thanks for solving this error.",
    "lastThreeMessages": [
        "Hi Thiru Bro, thanks for solving this error.",
        "Sure thanks",
        "join here",
        "I haven't received the call"
    ]
}
Project structure
Playwright-WhatsApp-Bot/
├── playwright_assign.py    # The automation script
├── contacts.xlsx           # Input: contact name and message
├── contact1Msg.png         # Sample output screenshot
├── whatsapp_report_*.json  # Sample output
├── whatsapp_report_*.xlsx  # Sample output
└── README.md
Notes and limitations
Session is not persisted. Every run needs a fresh QR scan. Using a Playwright persistent browser context would keep you logged in between runs.
Fixed waits. The script uses time.sleep() in several places. Playwright's expect and auto-waiting locators are more reliable when the network is slow.
Single contact only. It reads one row. Looping over all rows in the sheet would let it message a list.
Selectors are brittle. WhatsApp Web changes its DOM regularly; the data-testid and aria-label XPaths may need updating if the script stops finding elements.
Use responsibly. WhatsApp's Terms of Service prohibit automated and bulk messaging. This is a learning exercise for automating your own account — do not use it to send unsolicited messages.
Possible next steps
Loop through every row in contacts.xlsx to message multiple contacts
Replace time.sleep() with explicit Playwright waits
Persist the login session with launch_persistent_context()
Add try/except around each step so one failed contact doesn't stop the run
Log per-contact success/failure status into the Excel report.
