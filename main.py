import logging
import pandas as pd
import openpyxl
import os
from logging.handlers import TimedRotatingFileHandler
from datetime import datetime

class stud:
    def __init__(self, name, number, mail_id, address):
        self.name=name
        self.number=number
        self.mail=mail_id
        self.address=address
    def stud_details_show(self):

        print(f"name of the stud : {self.name} ... stud number : {self.number}....stud mail id :{self.mail}...stud address : {self.address} ")


# Create a logger
logger = logging.getLogger("studentLogger")
logger.setLevel(logging.INFO)
if not  logger.handlers:

    log_handler=TimedRotatingFileHandler(
        filename="stud_log",                    # base name
        when="midnight",                  # rotate at midnight
        interval=1,                       # every 1 day
        backupCount=30,                   # keep last 30 days
        encoding="utf-8"
    )

    # File name format (e.g., log_2025-08-05.log)
    log_handler.suffix = "%Y-%m-%d.log"

    # Log format
    formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
    log_handler.setFormatter(formatter)

    # Add handler to logger
    logger.addHandler(log_handler)


file_name = "students.xlsx"

# ---------- Step 1: Check if a file exists, else create ----------
if not os.path.exists("students.xlsx"):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "students"
    sheet.append(["Name", "number", "Mail_id","address"])
    workbook.save("students.xlsx")
    print(f"📄 Created new file: {file_name}")

# ---------- Step 2: Load the file ----------
workbook = openpyxl.load_workbook("students.xlsx")
sheet = workbook["students"]

if __name__=="__main__":
    name = input("Enter your name: ")
    number = int(input("Enter the number: "))
    mail_id = input("Enter the mail: ")
    address = input("Enter the address: ")

    # Create a student object
    stde = stud(name, number, mail_id, address)

    # Save to Excel
    sheet.append([name, number, mail_id, address])
    workbook.save("students.xlsx")

    # Log the entry
    logger.info(f"Student Added → {stde.stud_details_show()}")

    # Print result
    print("\n✅ Student details saved successfully!")
    print("📌 Details:", stde.stud_details_show())
    '''stde=stud(name=input("enter u r name..."),number=int(input("enter the  number ")),mail_id=input("enter the mail"),address=(input("enter tghe adress")))
    print(stde.stud_details_show())
    sheet.append([stde.name,stde.number,stde.mail,stde.address] )
    workbook.save(file_name)
    stde = stud(name, number, mail_id, address)
    print("✅ Student details saved successfully.")



    logger.info(f"Student added: {stde.name}, {stde.number}, {stde.mail}, {stde.address}")
    print("✅ Student details saved successfully.")
'''



