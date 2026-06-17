import os
import tkinter as tk
from tkinter import filedialog, messagebox

import pandas as pd

import casparser

from cams_converter_core import CAMSCASConverter


class CAMSCASConverterGUI(CAMSCASConverter):
    """Desktop (tkinter) wrapper around the shared CAMSCASConverter logic."""

    def __init__(self, root):
        super().__init__()
        self.root = root
        self.root.title("CAMS CAS → Professional Portfolio Excel")
        self.root.geometry("700x480")

        tk.Label(
            root,
            text="CAMS CAS Portfolio Converter",
            font=("Arial", 18, "bold"),
        ).pack(pady=15)

        tk.Button(
            root,
            text="Select CAMS CAS PDF",
            width=45,
            command=self.select_file,
        ).pack(pady=10)

        self.lbl = tk.Label(root, text="No file selected", wraplength=600)
        self.lbl.pack(pady=5)

        tk.Label(root, text="PDF Password (leave blank if none)").pack(pady=5)
        self.password = tk.Entry(root, show="*", width=45)
        self.password.pack()

        tk.Button(
            root,
            text="Generate Professional Excel",
            width=45,
            command=self.convert,
            bg="#1F4E79",
            fg="white",
        ).pack(pady=25)

        self.status = tk.Label(root, text="", fg="blue")
        self.status.pack()

    def select_file(self):
        self.file = filedialog.askopenfilename(filetypes=[("PDF Files", "*.pdf")])
        if self.file:
            self.lbl.config(text=os.path.basename(self.file))

    def convert(self):
        try:
            if not self.file:
                raise ValueError("Please select a PDF file")

            self.status.config(text="Parsing PDF... Please wait")
            self.root.update_idletasks()

            pwd = self.password.get().strip() or None
            data = casparser.read_cas_pdf(self.file, password=pwd)
            frames = self.build_dataframes(data)

            output = os.path.splitext(self.file)[0] + "_PROFESSIONAL_Portfolio.xlsx"
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                for sheet_name, df in frames.items():
                    df.to_excel(writer, sheet_name=sheet_name, index=False)

            self.format_excel(output)
            self.status.config(text="Completed!")
            messagebox.showinfo("Success", f"Professional Excel generated!\n\n{output}")

            if os.name == "nt":
                os.startfile(output)

        except Exception as exc:
            self.status.config(text="")
            messagebox.showerror("Error", f"Failed:\n{exc}")


if __name__ == "__main__":
    root = tk.Tk()
    app = CAMSCASConverterGUI(root)
    root.mainloop()
