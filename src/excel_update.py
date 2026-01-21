import openpyxl
import json
import tkinter as tk
from tkinter import filedialog
from tkinter import simpledialog
from pathlib import Path
import email.utils
import uuid
from json_creator import create_json, save_json
 
 
def main():
    root = tk.Tk()
    root.withdraw()  # hide tkinter window
    json_type = simpledialog.askstring("JSON Type", "Enter the JSON type, it should be either serviceTypeRule or customerexceptionsrule or fieldsettingsrule or cargoloadplanningrules: ")
    # json_type = input("Enter the JSON type, it should be either serviceTypeRule or customerexceptionsrule or fieldsettingsrule: ")
    if json_type not in ["serviceTypeRule", "customerexceptionsrule", "fieldsettingsrule","cargoloadplanningrules"]:
        print("❌ Invalid JSON type. Exiting.")
        return
    data = create_json(json_type)
    save_json(data, json_type)
    # 1️⃣ Select existing Excel file
    excel_path = filedialog.askopenfilename(
        title="Select the existing Excel (.xlsx) file",
        filetypes=[("Excel files", "*.xlsx")]
    )
    if not excel_path:
        print("❌ No Excel file selected. Exiting.")
        return
 
    # 2️⃣ Select JSON file
    json_path = filedialog.askopenfilename(
        title="Select the JSON file with array of objects",
        filetypes=[("JSON files", "*.json")]
    )
    if not json_path:
        print("❌ No JSON file selected. Exiting.")
        return
 
    # 3️⃣ Load workbook
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active
 
    # 4️⃣ Load JSON data
    with open(json_path, 'r', encoding='utf-8') as f:
        data = json.load(f)
 
    if not isinstance(data, list) or not all(isinstance(item, dict) for item in data):
        print("❌ JSON must be a list of objects.")
        return
 
    # 5️⃣ Read headers from row 10
    headers = [c.value for c in ws[10] if c.value]
 
    # 6️⃣ Start NAME counter from 400
    name_counter = 3
 
    # 7️⃣ Append data rows after the existing data
    for item in data:
        row = []
        for header in headers:
            if header == "Last Updated On":
                row.append(email.utils.formatdate(localtime=False, usegmt=True))
            elif header == "UNIQUE_RULE_IDENTIFIER":
                row.append(str(uuid.uuid4()))
            elif header == "NAME":
                if json_type == "serviceTypeRule":
                    row.append(f"servicetyperule_rule{name_counter}")
                elif json_type == "customerexceptionsrule":
                    row.append(f"customerexceptionsrule_rule{name_counter}")
                elif json_type == "fieldsettingsrule":
                    row.append(f"clpfieldsettingrules_rule{name_counter}")
                elif json_type == "cargoloadplanningexception":
                    row.append(f"cargoloadplanningrules_rule{name_counter}")
                elif json_type == "cargoloadplanningrules":
                    row.append(f"customerloadplanningrules_rule{name_counter}")
                name_counter += 1
            else:
                row.append(item.get(header, ""))
        ws.append(row)
 
    # 8️⃣ Save to new file
    new_path = str(Path(excel_path).with_stem(Path(excel_path).stem + "-updated"))
    wb.save(new_path)
 
    print(f"✅ Appended {len(data)} rows. Saved as: {new_path}")
 
if __name__ == "__main__":
    main()
 