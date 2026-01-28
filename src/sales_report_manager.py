import os
import json
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, Toplevel, Listbox, Scrollbar, Button


PROFILES_FILE = "profiles.json"


def main():
    channel = choose_channel()
    excel_file = select_excel_file()
    if not excel_file:
        return

    df = pd.read_excel(excel_file)
    headers = list(df.columns)

    show_headers_gui(headers, lambda: process_headers(df, headers, channel))


# ---------------- UI HELPERS ----------------

def choose_channel():
    root = tk.Tk()
    root.withdraw()
    channel = tk.simpledialog.askstring(
        "Sales Channel",
        "Enter sales channel (Channel_A / Channel_B):"
    )
    return channel or "Channel_A"


def select_excel_file():
    root = tk.Tk()
    root.withdraw()
    return filedialog.askopenfilename(
        title="Select Sales Excel File",
        filetypes=[("Excel files", "*.xlsx")]
    )


def show_headers_gui(headers, callback):
    root = tk.Tk()
    root.title("Available Headers")

    frame = Toplevel(root)
    frame.geometry("400x400")

    scrollbar = Scrollbar(frame)
    scrollbar.pack(side="right", fill="y")

    listbox = Listbox(frame, yscrollcommand=scrollbar.set)
    for h in headers:
        listbox.insert(tk.END, h)
    listbox.pack(side="left", fill="both", expand=True)

    scrollbar.config(command=listbox.yview)
    Button(frame, text="Continue", command=lambda: (callback(), root.destroy())).pack(pady=20)

    root.mainloop()


# ---------------- CORE LOGIC ----------------

def process_headers(df, headers, channel):
    choice = tk.messagebox.askyesno(
        "Filter",
        "Do you want to filter the report by selected headers?"
    )
    if not choice:
        return

    profiles = load_profiles()
    use_existing = tk.messagebox.askyesno(
        "Profiles",
        "Use an existing header profile?"
    )

    if use_existing and channel in profiles and profiles[channel]:
        profile_name = list(profiles[channel].keys())[0]
        preselected = profiles[channel][profile_name]
        selected = select_headers_gui(headers, preselected)
    else:
        selected = select_headers_gui(headers)
        profile_name = f"profile_{len(profiles.get(channel, {})) + 1}"
        profiles.setdefault(channel, {})[profile_name] = selected
        save_profiles(profiles)

    if not selected:
        messagebox.showerror("Error", "No headers selected")
        return

    filtered_df = df[selected]
    save_excel(filtered_df, "filtered_sales.xlsx")

    map_and_aggregate(filtered_df)


def select_headers_gui(headers, preselected=None):
    root = tk.Tk()
    frame = Toplevel(root)
    frame.geometry("400x400")

    scrollbar = Scrollbar(frame)
    scrollbar.pack(side="right", fill="y")

    listbox = Listbox(frame, selectmode="multiple", yscrollcommand=scrollbar.set)
    for h in headers:
        listbox.insert(tk.END, h)
        if preselected and h in preselected:
            listbox.selection_set(tk.END)

    listbox.pack(side="left", fill="both", expand=True)
    scrollbar.config(command=listbox.yview)

    result = []

    def submit():
        nonlocal result
        result = [listbox.get(i) for i in listbox.curselection()]
        root.destroy()

    Button(frame, text="Submit", command=submit).pack(pady=20)
    root.mainloop()
    return result


def map_and_aggregate(df):
    columns = df.columns.tolist()

    brand = select_single_column(columns, "Select Category Column")
    product = select_single_column(columns, "Select Product Column")
    value = select_single_column(columns, "Select Sales Value Column")

    show_unique_summary(df, brand, product, value)


def select_single_column(columns, title):
    root = tk.Tk()
    frame = Toplevel(root)
    frame.geometry("300x300")

    listbox = Listbox(frame)
    for c in columns:
        listbox.insert(tk.END, c)
    listbox.pack(fill="both", expand=True)

    selected = None

    def submit():
        nonlocal selected
        selected = listbox.get(tk.ACTIVE)
        root.destroy()

    Button(frame, text="Select", command=submit).pack(pady=10)
    root.mainloop()
    return selected


def show_unique_summary(df, col1, col2, value_col):
    for col in [col1, col2]:
        unique_vals = df[col].unique()
        for val in unique_vals:
            total = df[df[col] == val][value_col].sum()
            print(f"{col} = {val} → Total {value_col}: {total}")


# ---------------- FILE UTILS ----------------

def save_excel(df, filename):
    df.to_excel(filename, index=False)
    messagebox.showinfo("Saved", f"File saved as {filename}")


def load_profiles():
    if os.path.exists(PROFILES_FILE):
        with open(PROFILES_FILE, "r") as f:
            return json.load(f)
    return {}


def save_profiles(data):
    with open(PROFILES_FILE, "w") as f:
        json.dump(data, f, indent=4)


if __name__ == "__main__":
    main()
