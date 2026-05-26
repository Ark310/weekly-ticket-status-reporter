import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
import os

# ============================================================
# CONFIGURATION
# ============================================================
# Name/keyword used to identify internal org tickets to exclude from reports.
# Rows where the Org column contains this string (case-insensitive) are filtered out.
INTERNAL_ORG_FILTER = "Contoso"


# ============================================================
# FILE LOADER
# ============================================================

def load_file(path):
    ext = os.path.splitext(path)[1].lower()

    if ext == ".csv":
        try:
            return pd.read_csv(path, encoding="utf-8")
        except Exception:
            try:
                return pd.read_csv(path, encoding="latin1")
            except Exception:
                return pd.read_csv(path, encoding="cp1252")

    if ext in [".xlsx", ".xlsm"]:
        return pd.read_excel(path, engine="openpyxl")

    if ext == ".xls":
        return pd.read_excel(path, engine="xlrd")

    raise Exception("Unsupported file type")


# ============================================================
# BUCKET LOGIC
# ============================================================

def bucket_days(val):
    if pd.isna(val):
        return "No Internal Target Date"
    if val <= 0:
        return "A 0 On Track"
    elif val <= 14:
        return "B 1 - 14 Days Delayed"
    elif val <= 30:
        return "C 15 - 30 Days Delayed"
    elif val <= 60:
        return "D 31 - 60 Days Delayed"
    elif val <= 90:
        return "E 61 - 90 Days Delayed"
    elif val <= 120:
        return "F 91 - 150 Days Delayed"
    elif val <= 200:
        return "G 151 - 200 Days Delayed"
    else:
        return "H 201+ Days Delayed"


DELAY_BUCKETS = [
    "B 1 - 14 Days Delayed",
    "C 15 - 30 Days Delayed",
    "D 31 - 60 Days Delayed",
    "E 61 - 90 Days Delayed",
    "F 91 - 150 Days Delayed",
    "G 151 - 200 Days Delayed",
    "H 201+ Days Delayed",
]

STATUS_REMOVE = [
    "01 - New",
    "20 - Pending Client UAT",
    "03 - Clarification Required",
    "08 - Pending Client Approval"
]

SCOPING = [
    "04 - Scoping",
    "06 - Extensive Scoping",
    "07 - Estimating Effort"
]


# ============================================================
# REPORT GENERATION
# ============================================================

def run_report():

    try:
        if not file1_path.get() or not file2_path.get():
            messagebox.showerror("Error", "Select both files first")
            return

        df = load_file(file1_path.get())

        # Remove parked tickets (column AA = "Y")
        df = df[df.iloc[:, 26] != "Y"]

        # Internal Target Date = column Z
        itd   = pd.to_datetime(df.iloc[:, 25], errors="coerce")
        today = pd.Timestamp.today().normalize()
        df["DaysDelayed"] = (today - itd).dt.days

        df["Bucket"]  = df["DaysDelayed"].apply(bucket_days)
        df["Project"] = df.iloc[:, 3]
        df["Status"]  = df.iloc[:, 10]
        df["Org"]     = df.iloc[:, 4]

        base = df[
            (~df["Status"].isin(STATUS_REMOVE)) &
            (~df["Org"].str.contains(INTERNAL_ORG_FILTER, case=False, na=False))
        ]

        open_total = len(base)
        counts     = base["Bucket"].value_counts()

        on_time = counts.get("A 0 On Track", 0)
        delayed = sum(counts.get(b, 0) for b in DELAY_BUCKETS)

        no_date_all = counts.get("No Internal Target Date", 0)

        no_date_after_scoping = len(
            base[
                (base["Bucket"] == "No Internal Target Date") &
                (~base["Status"].isin(SCOPING))
            ]
        )

        pending = no_date_all - no_date_after_scoping

        now_vals = [delayed, on_time, pending, no_date_after_scoping, open_total]

        last_vals = [
            int(e_delayed.get() or 0),
            int(e_ontime.get()  or 0),
            int(e_pending.get() or 0),
            int(e_nodate.get()  or 0),
            int(e_total.get()   or 0),
        ]

        names = [
            "Delayed Tickets",
            "On time",
            "Tickets Pending Assignment",
            "Tickets with No date",
            "Total"
        ]

        rows = []
        for name, last, now in zip(names, last_vals, now_vals):
            pct       = ((now - last) / last * 100) if last else 0
            pct_total = (now / open_total * 100) if open_total else 0
            rows.append([name, last, now, pct, pct_total])

        part1 = pd.DataFrame(rows,
            columns=["Name", "OG Amount", "New Amt", "% change", "% out of total"]
        )

        # Project breakdown
        pvt = base.pivot_table(
            index="Project",
            columns="Bucket",
            aggfunc="size",
            fill_value=0
        )

        pvt["On Track"] = pvt.get("A 0 On Track", 0)
        pvt["Delayed"]  = pvt[DELAY_BUCKETS].sum(axis=1)
        pvt["No Date"]  = pvt.get("No Internal Target Date", 0)

        part2 = pvt[["On Track", "Delayed", "No Date"]]

        # Organization summary
        part3 = base.groupby("Org").size().reset_index(name="Total")

        # Status distribution from overdue file
        df2       = load_file(file2_path.get())
        df2["Status"] = df2.iloc[:, 10]
        part4     = df2["Status"].value_counts()

        out = filedialog.asksaveasfilename(defaultextension=".xlsx")

        with pd.ExcelWriter(out, engine="openpyxl") as w:
            part1.to_excel(w, sheet_name="Weekly Metrics", index=False)
            part2.to_excel(w, sheet_name="Project Breakdown")
            part3.to_excel(w, sheet_name="By Organization", index=False)
            part4.to_excel(w, sheet_name="Status Distribution")

        messagebox.showinfo("Done", "Report Generated Successfully")

    except Exception as e:
        messagebox.showerror("Error", str(e))


# ============================================================
# GUI
# ============================================================

root = tk.Tk()
root.title("Weekly Ticket Status Reporter")

file1_path = tk.StringVar()
file2_path = tk.StringVar()

tk.Button(root, text="Select File 1 (Main Report File)",
          command=lambda: file1_path.set(filedialog.askopenfilename())
).pack()

tk.Label(root, textvariable=file1_path, wraplength=500).pack()

tk.Button(root, text="Select File 2 (Overdue File)",
          command=lambda: file2_path.set(filedialog.askopenfilename())
).pack()

tk.Label(root, textvariable=file2_path, wraplength=500).pack()

tk.Label(root, text="Enter LAST WEEK values").pack(pady=10)

tk.Label(root, text="Delayed Tickets").pack()
e_delayed = tk.Entry(root); e_delayed.pack()

tk.Label(root, text="On Time Tickets").pack()
e_ontime = tk.Entry(root); e_ontime.pack()

tk.Label(root, text="Tickets Pending Assignment").pack()
e_pending = tk.Entry(root); e_pending.pack()

tk.Label(root, text="Tickets With No Date").pack()
e_nodate = tk.Entry(root); e_nodate.pack()

tk.Label(root, text="Total Open Tickets").pack()
e_total = tk.Entry(root); e_total.pack()

tk.Button(root, text="Run Report", command=run_report).pack(pady=15)

root.mainloop()
