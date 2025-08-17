import win32com.client
import pyautogui
import pygetwindow as gw
import time
from docx import Document
from docx.shared import Inches
import os

# Create Word document
doc = Document()

# Connect to SAP GUI
SapGuiAuto = win32com.client.GetObject("SAPGUI")
application = SapGuiAuto.GetScriptingEngine
connection = application.Children(0)
session = connection.Children(0)

# List of Transactions you want screenshots for
transactions = ["SE38", "SM37", "ST22"]   # <--- change as needed

# Folder to save temporary screenshots
if not os.path.exists("screenshots"):
    os.mkdir("screenshots")

for tcode in transactions:
    print(f"Opening {tcode}...")
    session.StartTransaction(tcode)
    time.sleep(3)  # wait for SAP to load
    
    # Bring SAP Logon window to the front
    try:
        sap_window = [w for w in gw.getWindowsWithTitle("SAP Logon 800") if w.isVisible][0]
        sap_window.activate()
        time.sleep(1)
    except:
        print("⚠ Could not find SAP window, screenshot may not be correct")
    
    # Take screenshot of full desktop
    screenshot = pyautogui.screenshot()
    filename = f"screenshots/{tcode}.png"
    screenshot.save(filename)
    
    # Add to Word
    doc.add_paragraph(f"Screenshot for {tcode}")
    doc.add_picture(filename, width=Inches(6))
    doc.add_page_break()

# Save Word document (make sure it's not already open)
doc.save("SAP_Screenshots.docx")
print("✅ All screenshots saved to SAP_Screenshots.docx")
