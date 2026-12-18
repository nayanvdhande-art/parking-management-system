import os
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime

from openpyxl import Workbook, load_workbook   # pip install openpyxl

# ------------------------------------------------------------------
# SETTINGS
# ------------------------------------------------------------------
# Excel file location:  <your home folder>/ParkingData/parking_records.xlsx
#   Windows example:  C:\Users\<you>\ParkingData\parking_records.xlsx
DATA_FOLDER = os.path.join(os.path.expanduser("~"), "ParkingData")
EXCEL_FILE = os.path.join(DATA_FOLDER, "parking_records.xlsx")

TIME_FMT = "%d-%m-%Y %I:%M:%S %p"
HEADERS = ["Vehicle No", "Owner Name", "Entry Time", "Exit Time"]


class ParkingApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Parking Management System")
        self.root.geometry("840x540")

        os.makedirs(DATA_FOLDER, exist_ok=True)

        tk.Label(root, text="Parking Management System",
                 font=("Arial", 18, "bold")).pack(pady=8)

        # ---------- Input frame ----------
        form = tk.Frame(root)
        form.pack(pady=5)

        tk.Label(form, text="Vehicle No:", font=("Arial", 11)).grid(row=0, column=0, padx=5, pady=5)
        self.vehicle_var = tk.StringVar()
        tk.Entry(form, textvariable=self.vehicle_var, width=20).grid(row=0, column=1, padx=5)

        tk.Label(form, text="Owner Name:", font=("Arial", 11)).grid(row=0, column=2, padx=5)
        self.owner_var = tk.StringVar()
        tk.Entry(form, textvariable=self.owner_var, width=20).grid(row=0, column=3, padx=5)

        # ---------- Buttons ----------
        btns = tk.Frame(root)
        btns.pack(pady=8)
        tk.Button(btns, text="Vehicle Entry", width=14, bg="#4CAF50", fg="white",
                  command=self.vehicle_entry).grid(row=0, column=0, padx=6)
        tk.Button(btns, text="Vehicle Exit", width=14, bg="#f44336", fg="white",
                  command=self.vehicle_exit).grid(row=0, column=1, padx=6)
        tk.Button(btns, text="Delete Record", width=14,
                  command=self.delete_record).grid(row=0, column=2, padx=6)
        tk.Button(btns, text="Clear Fields", width=14,
                  command=self.clear_fields).grid(row=0, column=3, padx=6)

        # ---------- Output table ----------
        table_frame = tk.Frame(root)
        table_frame.pack(fill="both", expand=True, padx=10, pady=5)

        cols = ("vehicle", "owner", "entry", "exit")
        self.table = ttk.Treeview(table_frame, columns=cols, show="headings", height=14)
        for col, text, w in (("vehicle", "Vehicle No", 150),
                             ("owner", "Owner Name", 200),
                             ("entry", "Entry Time", 210),
                             ("exit", "Exit Time", 210)):
            self.table.heading(col, text=text)
            self.table.column(col, width=w, anchor="center")

        scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.table.yview)
        self.table.configure(yscrollcommand=scroll.set)
        self.table.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        # ---------- Excel file location ----------
        tk.Label(root, text="Excel file location:", font=("Arial", 9, "bold")).pack(anchor="w", padx=10)
        loc = tk.Entry(root, font=("Arial", 9), fg="blue")
        loc.insert(0, EXCEL_FILE)
        loc.config(state="readonly")
        loc.pack(fill="x", padx=10, pady=(0, 10))

        self.load_from_excel()

    # ---------------- Excel handling ----------------
    def save_to_excel(self):
        """Write every row of the table to the Excel file (auto-save)."""
        wb = Workbook()
        ws = wb.active
        ws.title = "Parking Records"
        ws.append(HEADERS)
        for item in self.table.get_children():
            ws.append(list(self.table.item(item, "values")))

        for col, width in zip("ABCD", (18, 24, 24, 24)):
            ws.column_dimensions[col].width = width

        try:
            wb.save(EXCEL_FILE)
            try:
                os.chmod(EXCEL_FILE, 0o600)   # owner-only access (Linux/Mac)
            except OSError:
                pass
        except PermissionError:
            messagebox.showerror(
                "Save Error",
                "Could not save the Excel file.\nClose it in Excel and try again.")

    def load_from_excel(self):
        if not os.path.exists(EXCEL_FILE):
            self.save_to_excel()
            return
        try:
            ws = load_workbook(EXCEL_FILE).active
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row and row[0]:
                    self.table.insert("", "end", values=tuple(str(c) if c else "-" for c in row[:4]))
        except Exception as e:
            messagebox.showerror("Load Error", f"Could not read Excel file:\n{e}")

    # ---------------- Actions ----------------
    def vehicle_entry(self):
        vehicle = self.vehicle_var.get().strip().upper()
        owner = self.owner_var.get().strip().title()

        if not vehicle or not owner:
            messagebox.showwarning("Missing Data", "Enter vehicle number and owner name.")
            return

        for item in self.table.get_children():
            v, _, _, ex = self.table.item(item, "values")
            if v == vehicle and ex == "-":
                messagebox.showerror("Error", f"{vehicle} is already parked.")
                return

        entry_time = datetime.now().strftime(TIME_FMT)
        self.table.insert("", "end", values=(vehicle, owner, entry_time, "-"))
        self.save_to_excel()
        self.clear_fields()

    def vehicle_exit(self):
        selected = self.table.selection()
        if not selected:
            messagebox.showwarning("Select", "Select a vehicle row from the table first.")
            return

        item = selected[0]
        vehicle, owner, entry, exit_time = self.table.item(item, "values")
        if exit_time != "-":
            messagebox.showinfo("Info", "This vehicle has already exited.")
            return

        exit_time = datetime.now().strftime(TIME_FMT)
        self.table.item(item, values=(vehicle, owner, entry, exit_time))
        self.save_to_excel()

        duration = datetime.strptime(exit_time, TIME_FMT) - datetime.strptime(entry, TIME_FMT)
        messagebox.showinfo("Exit Done", f"{vehicle} exited.\nParked for: {duration}")

    def delete_record(self):
        selected = self.table.selection()
        if not selected:
            messagebox.showwarning("Select", "Select a row to delete.")
            return
        if messagebox.askyesno("Confirm", "Delete selected record?"):
            self.table.delete(selected[0])
            self.save_to_excel()

    def clear_fields(self):
        self.vehicle_var.set("")
        self.owner_var.set("")


if __name__ == "__main__":
    root = tk.Tk()
    ParkingApp(root)
    root.mainloop()
