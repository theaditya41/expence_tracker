import tkinter as tk
from tkinter import ttk, messagebox
import csv
import os
import matplotlib.pyplot as plt
from openpyxl import Workbook

# CSV file to store expenses
FILE_NAME = "expenses.csv"

# Create CSV if not exists
if not os.path.exists(FILE_NAME):
    with open(FILE_NAME, "w", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["Date", "Category", "Amount", "Note"])

# Add new expense
def add_expense():
    date = date_entry.get()
    category = category_entry.get()
    amount = amount_entry.get()
    note = note_entry.get()

    if not (date and category and amount):
        messagebox.showerror("Error", "Please fill all required fields.")
        return

    try:
        float(amount)
    except ValueError:
        messagebox.showerror("Error", "Amount must be a number.")
        return

    with open(FILE_NAME, "a", newline="") as f:
        writer = csv.writer(f)
        writer.writerow([date, category, amount, note])

    messagebox.showinfo("Saved", "Expense added successfully.")
    clear_entries()
    load_expenses()

# Clear input fields
def clear_entries():
    date_entry.delete(0, tk.END)
    category_entry.delete(0, tk.END)
    amount_entry.delete(0, tk.END)
    note_entry.delete(0, tk.END)

# Load expenses into table
def load_expenses():
    for row in tree.get_children():
        tree.delete(row)

    total = 0
    with open(FILE_NAME, "r") as f:
        reader = csv.reader(f)
        next(reader)
        for row in reader:
            tree.insert("", tk.END, values=row)
            total += float(row[2])

    total_label.config(text=f"Total Spent: ₹{total}")

# Show pie chart by category
def show_chart():
    categories = {}
    with open(FILE_NAME, "r") as f:
        reader = csv.reader(f)
        next(reader)
        for row in reader:
            cat = row[1]
            amt = float(row[2])
            categories[cat] = categories.get(cat, 0) + amt

    if categories:
        plt.figure(figsize=(6, 6))
        plt.pie(categories.values(), labels=categories.keys(), autopct='%1.1f%%')
        plt.title("Expenses by Category")
        plt.show()
    else:
        messagebox.showinfo("No Data", "No expenses to show in chart.")

# Export CSV data to Excel
def export_to_excel():
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "Expenses"

        with open(FILE_NAME, "r") as f:
            reader = csv.reader(f)
            for row in reader:
                ws.append(row)

        wb.save("expenses.xlsx")
        messagebox.showinfo("Success", "Data exported to expenses.xlsx successfully!")
    except Exception as e:
        messagebox.showerror("Error", f"Failed to export: {str(e)}")

# GUI setup
root = tk.Tk()
root.title("Advanced Expense Tracker")
root.geometry("750x600")
root.config(bg="white")

# ----- Input Section -----
tk.Label(root, text="Date (DD-MM-YYYY)", bg="white").pack()
date_entry = tk.Entry(root, width=40)
date_entry.pack()

tk.Label(root, text="Category", bg="white").pack()
category_entry = tk.Entry(root, width=40)
category_entry.pack()

tk.Label(root, text="Amount (₹)", bg="white").pack()
amount_entry = tk.Entry(root, width=40)
amount_entry.pack()

tk.Label(root, text="Note (Optional)", bg="white").pack()
note_entry = tk.Entry(root, width=40)
note_entry.pack()

tk.Button(root, text="Add Expense", command=add_expense, bg="green", fg="white", width=20).pack(pady=10)

# ----- Expense Table -----
tree = ttk.Treeview(root, columns=("Date", "Category", "Amount", "Note"), show="headings")
for col in ("Date", "Category", "Amount", "Note"):
    tree.heading(col, text=col)
    tree.column(col, width=150)
tree.pack(fill=tk.BOTH, expand=True)

# ----- Total & Buttons -----
total_label = tk.Label(root, text="Total Spent: ₹0", font=("Arial", 12, "bold"), bg="white")
total_label.pack(pady=10)

btn_frame = tk.Frame(root, bg="white")
btn_frame.pack()

tk.Button(btn_frame, text="Show Pie Chart", command=show_chart, bg="blue", fg="white", width=20).grid(row=0, column=0, padx=10)
tk.Button(btn_frame, text="Export to Excel", command=export_to_excel, bg="orange", fg="white", width=20).grid(row=0, column=1, padx=10)

# Load initial data
load_expenses()

root.mainloop()
