import tkinter as tk
from tkinter import messagebox
import pandas as pd
import os
import json
from datetime import datetime

FILE_NAME = "task.xlsx"
CONFIG_FILE = "config.json"

# Ensure file exists with headers
if not os.path.exists(FILE_NAME):
    df = pd.DataFrame(columns=["task_name", "due_date", "assigned_to", "email", "template"])
    df.to_excel(FILE_NAME, index=False)

def save_task():
    task_name = entry_task.get()
    due_date = entry_due_date.get()
    assigned_to = entry_assigned.get()
    email = entry_email.get()
    template = entry_template.get("1.0", tk.END).strip()

    if not task_name or not due_date or not email:
        messagebox.showerror("Error", "Task Name, Due Date, and Email are required!")
        return

    # Validate date
    try:
        datetime.strptime(due_date, "%Y-%m-%d")
    except ValueError:
        messagebox.showerror("Error", "Due Date must be in YYYY-MM-DD format!")
        return

    # Append to Excel
    df = pd.read_excel(FILE_NAME)
    new_row = {
        "task_name": task_name,
        "due_date": due_date,
        "assigned_to": assigned_to,
        "email": email,
        "template": template
    }
    df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)

    with pd.ExcelWriter(FILE_NAME, engine="openpyxl", mode="w") as writer:
        df.to_excel(writer, index=False)

    messagebox.showinfo("Success", "Task Saved Successfully!")
    clear_fields()

def clear_fields():
    entry_task.delete(0, tk.END)
    entry_due_date.delete(0, tk.END)
    entry_assigned.delete(0, tk.END)
    entry_email.delete(0, tk.END)
    entry_template.delete("1.0", tk.END)

def save_smtp():
    config = {
        "SMTP_SERVER": entry_server.get(),
        "SMTP_PORT": int(entry_port.get()),
        "SMTP_EMAIL": entry_smtp_email.get(),
        "SMTP_PASSWORD": entry_password.get()
    }
    with open(CONFIG_FILE, "w") as f:
        json.dump(config, f)
    messagebox.showinfo("Success", "SMTP Settings Saved!")

# Tkinter window
root = tk.Tk()
root.title("Task Reminder - Add Task & SMTP Settings")
root.geometry("450x600")

# ---- Task Entry Section ----
tk.Label(root, text="Task Name").pack()
entry_task = tk.Entry(root, width=40)
entry_task.pack()

tk.Label(root, text="Due Date (YYYY-MM-DD)").pack()
entry_due_date = tk.Entry(root, width=40)
entry_due_date.pack()

tk.Label(root, text="Assigned To").pack()
entry_assigned = tk.Entry(root, width=40)
entry_assigned.pack()

tk.Label(root, text="Email").pack()
entry_email = tk.Entry(root, width=40)
entry_email.pack()

tk.Label(root, text="Template (Use {task_name}, {due_date}, {days_left}, {assigned_to})").pack()
entry_template = tk.Text(root, width=40, height=6)
entry_template.pack()

tk.Button(root, text="Save Task", command=save_task).pack(pady=5)
tk.Button(root, text="Clear", command=clear_fields).pack(pady=5)

# ---- SMTP Section ----
tk.Label(root, text="SMTP Server").pack()
entry_server = tk.Entry(root, width=40)
entry_server.pack()
entry_server.insert(0, "smtp.gmail.com")

tk.Label(root, text="SMTP Port").pack()
entry_port = tk.Entry(root, width=40)
entry_port.pack()
entry_port.insert(0, "587")

tk.Label(root, text="SMTP Email").pack()
entry_smtp_email = tk.Entry(root, width=40)
entry_smtp_email.pack()

tk.Label(root, text="SMTP Password (App Password)").pack()
entry_password = tk.Entry(root, width=40, show="*")
entry_password.pack()

tk.Button(root, text="Save SMTP Settings", command=save_smtp).pack(pady=10)

root.mainloop()
