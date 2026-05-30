import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from reportlab.platypus import (
    SimpleDocTemplate,
    Table,
    TableStyle,
    Paragraph,
    Spacer,
    PageBreak
)
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.pagesizes import A4
import os


class DairyPDFGenerator:

    def __init__(self, root):

        self.root = root
        self.root.title("Dairy PDF Generator")
        self.root.geometry("500x350")

        self.file_path = ""

        title = tk.Label(
            root,
            text="Dairy Excel → PDF Generator",
            font=("Arial", 18, "bold")
        )

        title.pack(pady=20)

        self.status_label = tk.Label(
            root,
            text="No file selected",
            font=("Arial", 10),
            fg="gray"
        )

        self.status_label.pack(pady=10)

        select_btn = tk.Button(
            root,
            text="Select Excel File",
            command=self.select_file,
            bg="blue",
            fg="white",
            padx=20,
            pady=10
        )

        select_btn.pack(pady=10)

        generate_btn = tk.Button(
            root,
            text="Generate PDF",
            command=self.generate_pdf,
            bg="green",
            fg="white",
            padx=20,
            pady=10
        )

        generate_btn.pack(pady=20)

    def select_file(self):

        file_path = filedialog.askopenfilename(
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )

        if file_path:

            self.file_path = file_path

            self.status_label.config(
                text=os.path.basename(file_path),
                fg="green"
            )

    def generate_pdf(self):

        if not self.file_path:

            messagebox.showerror(
                "Error",
                "Please select an Excel file first"
            )

            return

        try:

            excel_data = pd.read_excel(self.file_path)

            required_columns = [
                "Date",
                "Shift",
                "CODE",
                "QTY",
                "FAT",
                "Rate",
                "Amount"
            ]

            for col in required_columns:

                if col not in excel_data.columns:

                    messagebox.showerror(
                        "Missing Column",
                        f"Column '{col}' not found"
                    )

                    return

            grouped = excel_data.groupby("CODE")

            output_pdf = os.path.join(
                os.path.dirname(self.file_path),
                "Dairy_Reports.pdf"
            )

            doc = SimpleDocTemplate(
                output_pdf,
                pagesize=A4,
                rightMargin=20,
                leftMargin=20,
                topMargin=20,
                bottomMargin=20
            )

            styles = getSampleStyleSheet()

            elements = []

            # =========================
            # SUMMARY PAGE DATA
            # =========================

            summary_data = [[
                "Code",
                "Name",
                "Total QTY",
                "Total Amount",
                "Signature"
            ]]

            grand_qty = 0
            grand_amount = 0

            customer_sections = []

            total_groups = len(grouped)

            # =========================
            # CUSTOMER PAGES
            # =========================

            for index, (code, group) in enumerate(grouped):

                total_qty = 0
                total_amount = 0

                title = Paragraph(
                    f"<b>Customer Code: {code}</b>",
                    styles["Title"]
                )

                customer_sections.append(title)
                customer_sections.append(Spacer(1, 12))

                table_data = [[
                    "Date",
                    "Shift",
                    "QTY",
                    "FAT",
                    "Rate",
                    "Amount"
                ]]

                for _, row in group.iterrows():
                    if str(row["Date"]).strip().lower() == "total":
                        continue

                    # DATE
                    date_value = row["Date"]

                    if pd.notna(date_value):

                        try:
                            date_value = pd.to_datetime(
                                date_value
                            ).strftime("%d-%m-%Y")

                        except:
                            date_value = str(date_value)

                    else:
                        date_value = ""

                    # VALUES
                    qty = float(row["QTY"]) if pd.notna(row["QTY"]) else 0

                    amount = float(row["Amount"]) if pd.notna(row["Amount"]) else 0

                    total_qty += qty
                    total_amount += amount

                    # ROWS
                    table_data.append([
                        str(date_value),
                        str(row["Shift"]),
                        f"{qty:.2f}",
                        str(row["FAT"]),
                        str(row["Rate"]),
                        f"{amount:.2f}"
                    ])

                # TOTAL ROW
                table_data.append([
                    "TOTAL",
                    "",
                    f"{total_qty:.2f}",
                    "",
                    "",
                    f"{total_amount:.2f}"
                ])

                # SUMMARY PAGE VALUES
                customer_name = ""

                if "Name" in group.columns:

                    customer_name = str(
                        group.iloc[0]["Name"]
                    )

                if str(code).strip().lower() != "total":

                    summary_data.append([
                        str(code),
                        customer_name,
                        f"{total_qty:.2f}",
                        f"{total_amount:.2f}",
                        ""
                    ])

                    grand_qty += total_qty
                    grand_amount += total_amount

                    

                # TABLE
                table = Table(
                    table_data,
                    colWidths=[100, 60, 60, 60, 60, 80]
                )

                table.setStyle(TableStyle([

                    ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),

                    ("LINEBELOW", (0, 0), (-1, 0), 1, colors.black),

                    ("LINEABOVE", (0, -1), (-1, -1), 1, colors.black),

                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),

                    ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),

                    ("FONTSIZE", (0, 0), (-1, -1), 7),

                    ("LEADING", (0, 0), (-1, -1), 8),
                
                    ("TOPPADDING", (0, 0), (-1, -1), 1),

                    ("BOTTOMPADDING", (0, 0), (-1, -1), 1),

                    ("LEFTPADDING", (0, 0), (-1, -1), 2),

                    ("RIGHTPADDING", (0, 0), (-1, -1), 2)

                 ]))

                customer_sections.append(table)

                # PAGE BREAK
                if index != total_groups - 1:

                    customer_sections.append(PageBreak())

            # =========================
            # GRAND TOTAL ROW
            # =========================

            summary_data.append([
                "TOTAL",
                "",
                f"{grand_qty:.2f}",
                f"{grand_amount:.2f}",
                ""
            ])

            # =========================
            # SUMMARY PAGE
            # =========================

            summary_title = Paragraph(
                "<b>Customer Summary Report</b>",
                styles["Title"]
            )

            summary_table = Table(
                summary_data,
                colWidths=[80, 140, 100, 120, 100]
            )

            summary_table.setStyle(TableStyle([

                ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),

                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),

                ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),

                ("GRID", (0, 0), (-1, -1), 1, colors.black),

                ("BOTTOMPADDING", (0, 0), (-1, 0), 10)

            ]))

            elements.append(summary_title)

            elements.append(Spacer(1, 20))

            elements.append(summary_table)

            elements.append(PageBreak())

            # CUSTOMER PAGES
            elements.extend(customer_sections)

            # BUILD PDF
            doc.build(elements)

            messagebox.showinfo(
                "Success",
                f"PDF generated successfully!\n\nSaved at:\n{output_pdf}"
            )

        except Exception as e:

            messagebox.showerror(
                "Error",
                str(e)
            )


# =========================
# START APP
# =========================

root = tk.Tk()

app = DairyPDFGenerator(root)

root.mainloop()