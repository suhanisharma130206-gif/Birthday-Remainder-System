import  tkinter as tk 
from tkinter import ttk, messagebox
from datetime import datetime, timedelta
from openpyxl import Workbook, load_workbook
import os

# Excel File
FILE_NAME = "Birthday_Reminder.xlsx"

# Main Window
root = tk.Tk()
root.title("Birthday Reminder System")
root.geometry("900x650")
root.config(bg="#EAF2F8")

shown_reminders = set()


# Create Excel File
def create_excel():

    if not os.path.exists(FILE_NAME):
        wb = Workbook()
        ws = wb.active
        ws.title = "Birthdays"
        ws.append(["Name", "Birthdate", "Contact"])
        wb.save(FILE_NAME)
        wb.close()


# Get Records
def get_records():

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    records = []

    for row in ws.iter_rows(min_row=2, values_only=True):

        if row[0] is not None:
            records.append((
                str(row[0]),
                str(row[1]),
                str(row[2])
            ))

    wb.close()
    return records


# Refresh Table
def refresh_table():

    for item in tree.get_children():
        tree.delete(item)

    for row in get_records():
        tree.insert("", tk.END, values=row)


# Clear Fields
def clear_fields():

    name_entry.delete(0, tk.END)
    birth_entry.delete(0, tk.END)
    contact_entry.delete(0, tk.END)


# Add Record
def add_record():

    name = name_entry.get().strip()
    birthday = birth_entry.get().strip()
    contact = contact_entry.get().strip()

    if not name or not birthday or not contact:
        messagebox.showwarning(
            "Warning", "Please fill all fields"
        )
        return

    try:
        datetime.strptime(birthday, "%d/%m/%Y")
    except ValueError:
        messagebox.showerror(
            "Error", "Enter date in DD/MM/YYYY format"
        )
        return

    records = get_records()

    if any(r[2] == contact for r in records):
        messagebox.showwarning(
            "Warning", "Contact already exists"
        )
        return

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    ws.append([name, birthday, contact])

    wb.save(FILE_NAME)
    wb.close()

    refresh_table()
    clear_fields()

    messagebox.showinfo(
        "Success", "Birthday Record Added Successfully!"
    )

    check_reminders()


# Select Record
def select_record(event):

    selected = tree.focus()

    if selected:

        values = tree.item(selected, "values")

        clear_fields()

        name_entry.insert(0, values[0])
        birth_entry.insert(0, values[1])
        contact_entry.insert(0, values[2])


# Update Record
def update_record():

    selected = tree.focus()

    if not selected:
        messagebox.showwarning(
            "Warning", "Please select a record"
        )
        return

    old_values = tuple(tree.item(selected, "values"))

    name = name_entry.get().strip()
    birthday = birth_entry.get().strip()
    contact = contact_entry.get().strip()

    if not name or not birthday or not contact:
        messagebox.showwarning(
            "Warning", "Please fill all fields"
        )
        return

    try:
        datetime.strptime(birthday, "%d/%m/%Y")
    except ValueError:
        messagebox.showerror(
            "Error", "Enter date in DD/MM/YYYY format"
        )
        return

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    for row in range(2, ws.max_row + 1):

        current = tuple(
            str(ws.cell(row, col).value)
            for col in range(1, 4)
        )

        if current == old_values:

            ws.cell(row, 1).value = name
            ws.cell(row, 2).value = birthday
            ws.cell(row, 3).value = contact
            break

    wb.save(FILE_NAME)
    wb.close()

    refresh_table()
    clear_fields()

    messagebox.showinfo(
        "Success", "Record Updated Successfully!"
    )

    check_reminders()


# Delete Record
def delete_record():

    selected = tree.focus()

    if not selected:
        messagebox.showwarning(
            "Warning", "Please select a record"
        )
        return

    values = tuple(tree.item(selected, "values"))

    answer = messagebox.askyesno(
        "Confirm", "Do you want to delete this record?"
    )

    if not answer:
        return

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    for row in range(2, ws.max_row + 1):

        current = tuple(
            str(ws.cell(row, col).value)
            for col in range(1, 4)
        )

        if current == values:
            ws.delete_rows(row, 1)
            break

    wb.save(FILE_NAME)
    wb.close()

    refresh_table()
    clear_fields()

    messagebox.showinfo(
        "Success", "Record Deleted Successfully!"
    )


# Search Record
def search_record():

    query = name_entry.get().strip().lower()

    if not query:
        messagebox.showwarning(
            "Warning", "Enter Name or Contact in Search Box"
        )
        return

    for item in tree.get_children():
        tree.delete(item)

    for row in get_records():

        if (query in row[0].lower()
                or query in row[2].lower()):

            tree.insert("", tk.END, values=row)


# Beautiful Birthday Popup
def show_birthday_popup(name, is_today):

    popup = tk.Toplevel(root)
    popup.title("Birthday Celebration")
    popup.geometry("650x450")
    popup.configure(bg="#241747")
    popup.resizable(False, False)
    popup.transient(root)

    if is_today:

        heading = "HAPPY BIRTHDAY!"
        message = f"Today is {name}'s Birthday!"
        wish = "Wishing you lots of happiness, success and smiles!"

    else:

        heading = "UPCOMING BIRTHDAY!"
        message = f"Tomorrow is {name}'s Birthday!"
        wish = "Get ready for a wonderful celebration!"

    tk.Label(
        popup,
        text="🎉  🎂  🎉",
        font=("Arial", 35),
        bg="#241747",
        fg="gold"
    ).pack(pady=20)

    tk.Label(
        popup,
        text=heading,
        font=("Arial", 27, "bold"),
        bg="#241747",
        fg="#FFD700"
    ).pack(pady=10)

    tk.Label(
        popup,
        text=name,
        font=("Arial", 25, "bold"),
        bg="#241747",
        fg="white"
    ).pack(pady=10)

    tk.Label(
        popup,
        text=message,
        font=("Arial", 19),
        bg="#241747",
        fg="white"
    ).pack(pady=10)

    tk.Label(
        popup,
        text=wish,
        font=("Arial", 14),
        bg="#241747",
        fg="#FDE68A",
        wraplength=550
    ).pack(pady=15)

    ttk.Button(
        popup,
        text="Thank You!",
        command=popup.destroy
    ).pack(pady=20)

    popup.lift()
    popup.focus_force()


# Check Birthday
def check_reminders():

    today = datetime.now().date()
    tomorrow = today + timedelta(days=1)

    for row in get_records():

        name = row[0]
        birthday = row[1]

        try:

            bday = datetime.strptime(
                birthday, "%d/%m/%Y"
            ).date()

            if (bday.month, bday.day) == (
                today.month, today.day
            ):

                key = (name, birthday, today, "today")

                if key not in shown_reminders:

                    shown_reminders.add(key)

                    show_birthday_popup(name, True)

            elif (bday.month, bday.day) == (
                tomorrow.month, tomorrow.day
            ):

                key = (name, birthday, today, "tomorrow")

                if key not in shown_reminders:

                    shown_reminders.add(key)

                    show_birthday_popup(name, False)

        except ValueError:
            continue


# Automatic Reminder
def automatic_reminder():

    check_reminders()

    root.after(60000, automatic_reminder)


# Heading
heading = tk.Label(
    root,
    text="🎂 Birthday Reminder System 🎂",
    font=("Arial", 24, "bold"),
    bg="#EAF2F8",
    fg="#243B64"
)
heading.pack(pady=20)


# Input Frame
input_frame = tk.Frame(root, bg="#EAF2F8")
input_frame.pack(pady=10)


# Name
tk.Label(
    input_frame,
    text="Name",
    font=("Arial", 13, "bold"),
    bg="#EAF2F8"
).grid(row=0, column=0, padx=15, pady=10)

name_entry = tk.Entry(
    input_frame,
    font=("Arial", 13),
    width=28
)
name_entry.grid(row=0, column=1, padx=10)


# Birthdate
tk.Label(
    input_frame,
    text="Birthdate (DD/MM/YYYY)",
    font=("Arial", 13, "bold"),
    bg="#EAF2F8"
).grid(row=1, column=0, padx=15, pady=10)

birth_entry = tk.Entry(
    input_frame,
    font=("Arial", 13),
    width=28
)
birth_entry.grid(row=1, column=1, padx=10)


# Contact
tk.Label(
    input_frame,
    text="Contact",
    font=("Arial", 13, "bold"),
    bg="#EAF2F8"
).grid(row=2, column=0, padx=15, pady=10)

contact_entry = tk.Entry(
    input_frame,
    font=("Arial", 13),
    width=28
)
contact_entry.grid(row=2, column=1, padx=10)


# Button Frame
button_frame = tk.Frame(root, bg="#EAF2F8")
button_frame.pack(pady=20)


# Buttons
ttk.Button(
    button_frame,
    text="Add",
    command=add_record
).grid(row=0, column=0, padx=10, pady=10)

ttk.Button(
    button_frame,
    text="Update",
    command=update_record
).grid(row=0, column=1, padx=10, pady=10)

ttk.Button(
    button_frame,
    text="Delete",
    command=delete_record
).grid(row=0, column=2, padx=10, pady=10)

ttk.Button(
    button_frame,
    text="Search",
    command=search_record
).grid(row=1, column=0, padx=10, pady=10)

ttk.Button(
    button_frame,
    text="Clear",
    command=clear_fields
).grid(row=1, column=1, padx=10, pady=10)

ttk.Button(
    button_frame,
    text="Refresh",
    command=refresh_table
).grid(row=1, column=2, padx=10, pady=10)


# Table Frame
table_frame = tk.Frame(root)
table_frame.pack(
    fill="both",
    expand=True,
    padx=25,
    pady=15
)


# Table
columns = ("Name", "Birthdate", "Contact")

tree = ttk.Treeview(
    table_frame,
    columns=columns,
    show="headings",
    height=12
)

tree.heading("Name", text="Name")
tree.heading("Birthdate", text="Birthdate")
tree.heading("Contact", text="Contact")

tree.column("Name", width=250)
tree.column("Birthdate", width=250)
tree.column("Contact", width=250)

tree.pack(fill="both", expand=True)

tree.bind("<<TreeviewSelect>>", select_record)


# Run Program
create_excel()
refresh_table()

root.after(1000, automatic_reminder)

root.mainloop()
