import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox

INPUT_EXCEL = "parts_input.xlsx"
PART_COLUMN = "Supplier's Part No"
OUTPUT_EXCEL = "mouser_manual_output.xlsx"


class FastMouserHelper:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Fast Mouser Description & Stock Helper")
        self.root.geometry("680x500")

        df = pd.read_excel(INPUT_EXCEL)
        if PART_COLUMN in df.columns:
            series = df[PART_COLUMN]
        else:
            series = df.iloc[:, 0]

        self.parts = series.dropna().astype(str).str.strip().tolist()
        self.records = {
            p: {
                "Searched Part #": p,
                "Description": "",
                "Stock Status": "UNKNOWN",
                "Status": "PENDING",
            }
            for p in self.parts
        }
        self.idx = 0
        self.last_clip = self.get_clipboard()

        self.build_ui()
        self.bind_shortcuts()
        self.load_part(0)
        self.poll_clipboard()

    def get_clipboard(self) -> str:
        try:
            return self.root.clipboard_get().strip()
        except Exception:
            return ""

    def set_clipboard(self, text: str):
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.last_clip = text

    def build_ui(self):
        top = ttk.Frame(self.root, padding=12)
        top.pack(fill="x")

        self.lbl_progress = ttk.Label(top, text="", font=("Segoe UI", 10, "bold"))
        self.lbl_progress.pack(anchor="w")

        part_row = ttk.Frame(top)
        part_row.pack(fill="x", pady=(4, 2))

        self.lbl_part = ttk.Label(
            part_row, text="", font=("Segoe UI", 14, "bold"), foreground="#0b5394"
        )
        self.lbl_part.pack(side="left")

        ttk.Button(
            part_row, text="📋 Copy Part # (F2)", command=self.copy_current_part
        ).pack(side="right")

        ttk.Label(
            top,
            text=(
                "Shortcuts ->  F2: Copy Part #   |   Alt+I: In Stock   |   "
                "Alt+O: Out of Stock   |   Alt+N: Not Available   |   Ctrl+S: Save & Next"
            ),
            font=("Segoe UI", 9, "bold"),
            foreground="#444444",
        ).pack(anchor="w", pady=(6, 4))

        mid = ttk.Frame(self.root, padding=(12, 0))
        mid.pack(fill="both", expand=True)

        header_row = ttk.Frame(mid)
        header_row.pack(fill="x")

        ttk.Label(header_row, text="Captured Description:", font=("Segoe UI", 9, "bold")).pack(
            side="left"
        )
        ttk.Button(header_row, text="Clear Box", command=self.clear_box).pack(side="right")

        self.txt_desc = tk.Text(mid, height=5, wrap="word", font=("Segoe UI", 10))
        self.txt_desc.pack(fill="both", expand=True, pady=6)

        stock_row = ttk.Frame(mid)
        stock_row.pack(fill="x", pady=(4, 6))

        ttk.Label(stock_row, text="Stock:", font=("Segoe UI", 9, "bold")).pack(
            side="left", padx=(0, 8)
        )

        self.btn_in_stock = ttk.Button(
            stock_row, text="✅ In Stock (Alt+I)", command=lambda: self.set_stock("IN STOCK")
        )
        self.btn_in_stock.pack(side="left", padx=4)

        self.btn_out_stock = ttk.Button(
            stock_row,
            text="❌ Out of Stock (Alt+O)",
            command=lambda: self.set_stock("OUT OF STOCK"),
        )
        self.btn_out_stock.pack(side="left", padx=4)

        self.btn_not_avail = ttk.Button(
            stock_row,
            text="⚠️ Not Available (Alt+N)",
            command=lambda: self.set_stock("NOT AVAILABLE"),
        )
        self.btn_not_avail.pack(side="left", padx=4)

        self.lbl_stock_val = ttk.Label(
            stock_row, text="Selected: IN STOCK", font=("Segoe UI", 9, "bold"), foreground="#0b5394"
        )
        self.lbl_stock_val.pack(side="right")

        self.lbl_status = ttk.Label(mid, text="", font=("Segoe UI", 9), foreground="#2e7d32")
        self.lbl_status.pack(anchor="w")

        btns = ttk.Frame(self.root, padding=12)
        btns.pack(fill="x")

        ttk.Button(btns, text="⬅ Prev", command=self.prev_part).pack(side="left")
        ttk.Button(btns, text="Skip (Not Found)", command=self.skip_part).pack(
            side="left", padx=6
        )
        ttk.Button(btns, text="Save & Next ➡ (Ctrl+S)", command=self.save_and_next).pack(
            side="right"
        )
        ttk.Button(btns, text="Export Now", command=lambda: self.export_excel(False)).pack(
            side="right", padx=6
        )

    def bind_shortcuts(self):
        self.root.bind("<F2>", lambda e: self.copy_current_part())
        self.root.bind("<Alt-i>", lambda e: self.set_stock("IN STOCK"))
        self.root.bind("<Alt-I>", lambda e: self.set_stock("IN STOCK"))
        self.root.bind("<Alt-o>", lambda e: self.set_stock("OUT OF STOCK"))
        self.root.bind("<Alt-O>", lambda e: self.set_stock("OUT OF STOCK"))
        self.root.bind("<Alt-n>", lambda e: self.set_stock("NOT AVAILABLE"))
        self.root.bind("<Alt-N>", lambda e: self.set_stock("NOT AVAILABLE"))
        self.root.bind("<Control-s>", lambda e: self.save_and_next())
        self.root.bind("<Control-S>", lambda e: self.save_and_next())

    def set_stock(self, status_val: str):
        part = self.parts[self.idx]
        self.records[part]["Stock Status"] = status_val
        self.lbl_stock_val.config(text=f"Selected: {status_val}")
        self.lbl_status.config(text=f"Stock set to {status_val}")

    def copy_current_part(self):
        part = self.parts[self.idx]
        self.set_clipboard(part)
        self.lbl_status.config(text=f"Copied '{part}' to clipboard! (F2)")

    def clear_box(self):
        self.txt_desc.delete("1.0", "end")
        self.lbl_status.config(text="Box cleared.")

    def load_part(self, index: int):
        self.idx = max(0, min(index, len(self.parts) - 1))
        part = self.parts[self.idx]
        rec = self.records[part]
        current_stock = rec["Stock Status"] if rec["Stock Status"] != "UNKNOWN" else "IN STOCK"
        rec["Stock Status"] = current_stock

        self.lbl_progress.config(text=f"Item {self.idx + 1} of {len(self.parts)}")
        self.lbl_part.config(text=f"Part #: {part}")
        self.txt_desc.delete("1.0", "end")
        self.txt_desc.insert("1.0", rec["Description"])
        self.lbl_stock_val.config(text=f"Selected: {current_stock}")
        self.lbl_status.config(text=f"Current Status: {rec['Status']}")

    def poll_clipboard(self):
        curr = self.get_clipboard()
        if curr and curr != self.last_clip:
            self.last_clip = curr
            if curr.strip().upper() != self.parts[self.idx].strip().upper():
                self.txt_desc.delete("1.0", "end")
                self.txt_desc.insert("1.0", curr)
                self.lbl_status.config(text="Auto-captured description from clipboard!")
        self.root.after(350, self.poll_clipboard)

    def save_current(self, status: str = "VERIFIED"):
        part = self.parts[self.idx]
        desc = self.txt_desc.get("1.0", "end").strip()
        self.records[part]["Description"] = desc
        if self.records[part]["Stock Status"] == "UNKNOWN":
            self.records[part]["Stock Status"] = "IN STOCK"
        self.records[part]["Status"] = status if desc else "PENDING"
        self.export_excel(silent=True)

    def save_and_next(self):
        self.save_current("VERIFIED")
        if self.idx + 1 < len(self.parts):
            self.load_part(self.idx + 1)
        else:
            self.export_excel(silent=False)
            messagebox.showinfo("Completed", "Okkom parts tika save kala!")

    def skip_part(self):
        part = self.parts[self.idx]
        self.records[part]["Stock Status"] = "NOT AVAILABLE"
        self.records[part]["Status"] = "NOT FOUND"
        self.export_excel(silent=True)
        if self.idx + 1 < len(self.parts):
            self.load_part(self.idx + 1)

    def prev_part(self):
        self.save_current("VERIFIED")
        self.load_part(self.idx - 1)

    def export_excel(self, silent: bool = False):
        rows = [self.records[p] for p in self.parts]
        pd.DataFrame(rows).to_excel(OUTPUT_EXCEL, index=False)
        if not silent:
            messagebox.showinfo("Saved", f"Saved to {OUTPUT_EXCEL}")


if __name__ == "__main__":
    root = tk.Tk()
    app = FastMouserHelper(root)
    root.mainloop()