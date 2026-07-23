from playwright.sync_api   import sync_playwright
import json
from datetime import date, datetime
import time
from openpyxl import Workbook, load_workbook

with sync_playwright() as p:
    browser = p.chromium.launch(headless=False)
    page = browser.new_page()
    page.goto("https://web.whatsapp.com/")
    time.sleep(30)  # Wait for the user to scan the QR code
    page.wait_for_selector("//div[@id='side']")  # Wait for the chat list to load

    #excel read in python
    workbook = load_workbook("contacts.xlsx")
    sheet = workbook["Sheet1"]
    contactName1 = sheet["A2"].value
    message = sheet["C2"].value 


    page.locator("//input[@aria-label='Search or start a new chat']").fill(contactName1)
    time.sleep(2)
    page.locator("//span[@title='" + contactName1 + "']").click()
    time.sleep(2)
    page.locator("//div[@contenteditable='true']").fill(message)
    time.sleep(2)
    page.locator("//button[@type='button' and @aria-label='Send']").click()
    page.wait_for_selector("//span[text()='" + message + "']/../../../following-sibling::div//span[@aria-label=' Delivered ' or @aria-label=' Sent ']")
    page.screenshot(path="contact1Msg.png")

    msg1=page.locator("(//span[@data-testid='selectable-text'])[last()]").text_content()
    msg2=page.locator("(//span[@data-testid='selectable-text'])[last()-1]").text_content()
    msg3=page.locator("(//span[@data-testid='selectable-text'])[last()-2]").text_content()
    msg4=page.locator("(//span[@data-testid='selectable-text'])[last()-3]").text_content()

    #store data into JSON file
    data = {
        "contactName1": contactName1,
        "message": message,
        "lastThreeMessages": [msg1, msg2, msg3, msg4]
    }
    with open("whatsapp_report_" + datetime.now().strftime("%Y-%m-%d") + ".json", "w") as f:
        json.dump(data, f, indent=4)


    # Create workbook
    wb = Workbook()
    sheet = wb.active
    sheet.title = "Test Results"

    # Write headers
    sheet["A1"] = "contactName1: "
    # Write data
    sheet["A2"] = "Last 4 msgs"
    sheet["B1"] = contactName1
    sheet["B2"] = msg1 + "," + msg2 + "," + msg3 + "," + msg4

    # Save file
    wb.save("whatsapp_report_" + datetime.now().strftime("%Y-%m-%d") + ".xlsx")



