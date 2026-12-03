from datetime import datetime
from pathlib import Path
from openpyxl import load_workbook, Workbook
import difflib

# Access worksheet
wb = load_workbook(r"Inventory List Master Sheet.xlsx")
ws = wb.active

# Dictionaries to work from 2 seperate groups of columns
data_dict1 = {}
data_dict2 = {}

# Iterate through worksheet and add it to the different dictionaries
for row in ws.iter_rows(min_row=3, values_only=True):
    key = row[1]
    value = row[4]
    if key is not None:
        data_dict1[key] = value

for row in ws.iter_rows(min_row=3, values_only=True):
    key = row[7]
    value = row[10]
    if key is not None:
        data_dict2[key] = value

# While loop with logic to change flag to exit loop
print("Input an item name to change order amount. Type 'quit' when done.")
print()
flag = True
while flag == True:
# Update dictionaries based on user input
    user_input = input("Input the item to update order amount: ")

    # Store suggestions based on the user input if they are not found in either dictionary
    suggestions1 = difflib.get_close_matches(user_input, data_dict1.keys(), n=3, cutoff=0.6)
    suggestions2 = difflib.get_close_matches(user_input, data_dict2.keys(), n=3, cutoff=0.6)

    if user_input == 'quit':
        flag = False
    elif user_input in data_dict1:
        new_value = input(f"Enter new value to update order amount for {user_input}: ")
        data_dict1[user_input] = new_value
    elif user_input in data_dict2:
        new_value = input(f"Enter new value to update order amount for {user_input}: ")
        data_dict2[user_input] = new_value

    # Logic for suggestions based on if input is not found in dictionaries
    elif suggestions1:
        print(f"{user_input} not found")
        print(f"Did you mean: {', '.join(f"'{s}'" for s in suggestions1)}?")
        choice = input("Type one of the suggestions from above: ")
        if choice in data_dict1:
            new_value = input(f"Enter new value to update order amount for {choice}: ")
            data_dict1[choice] = new_value
        else:
            print("Choice invalid, continue entering items or type 'quit")
    elif suggestions2:
        print(f"{user_input} not found")
        print(f"Did you mean: {', '.join(f"'{s}'" for s in suggestions2)}?")
        choice = input("Type one of the suggestions from above: ")
        if choice in data_dict2:
            new_value = input(f"Enter new value to update order amount for {choice}: ")
            data_dict2[choice] = new_value

# Change data in spreadsheet based off the dictionaries
for row in ws.iter_rows(min_row=3, min_col=2, max_col=5):
    cell_key = row[0].value
    if cell_key in data_dict1:
        row[3].value = data_dict1[cell_key]

for row in ws.iter_rows(min_row=3, min_col=8, max_col=11):
    cell_key = row[0].value
    if cell_key in data_dict2:
        row[3].value = data_dict2[cell_key]

# Convert cell data into integers if they are numbers
target_columns = ["E", "K"]

for row in range(2, ws.max_row + 1):
    for col in target_columns:
        cell = ws[f"{col}{row}"]

        if cell.value is not None and isinstance(cell.value, str):
            try:
                cell.value = int(cell.value.strip())
            except ValueError:
                pass

# Save new worksheet to specific file with specific filename
target_directory = Path(r"Saved Inventory Sheets")
base_filename = "Inventory order"
current_date = datetime.now().strftime("%m.%d.%y")
final_filename = f"{base_filename} {current_date}.xlsx"
save_path = target_directory / final_filename

wb.save(save_path)
print()
print(f"File successfully saved to: {save_path}")