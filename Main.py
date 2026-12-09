
import tkinter as tk
from tkinter import filedialog, messagebox
import pdfplumber
import os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill


class PDFReaderApp:
    def __init__(self, parent):
        self.root = parent
        self.root.title("Steel Sight")
        self.root.geometry("700x550")

        # Store extracted PDF information
        self.extracted_text = ""
        self.page_texts = []
        self.pdf_name = ""

        # Create Top Frame for Buttons
        self.button_frame = tk.Frame(self.root)
        self.button_frame.pack(fill=tk.X, padx=10, pady=10)

        # Open File Button
        self.open_btn = tk.Button(
            self.button_frame,
            text="Open PDF",
            command=self.load_pdf
        )
        self.open_btn.pack(side=tk.LEFT, padx=5)

        # Export TXT Button
        self.txt_btn = tk.Button(
            self.button_frame,
            text="Export TXT",
            command=self.export_txt,
            state=tk.DISABLED
        )
        self.txt_btn.pack(side=tk.LEFT, padx=5)

        # Export Excel Button
        self.excel_btn = tk.Button(
            self.button_frame,
            text="Export Excel",
            command=self.export_excel,
            state=tk.DISABLED
        )
        self.excel_btn.pack(side=tk.LEFT, padx=5)

        # Status Label
        self.status_label = tk.Label(
            self.button_frame,
            text="No file loaded",
            fg="gray"
        )
        self.status_label.pack(side=tk.LEFT, padx=10)

        # Create Text Area with Scrollbar
        self.text_frame = tk.Frame(self.root)
        self.text_frame.pack(
            fill=tk.BOTH,
            expand=True,
            padx=10,
            pady=10
        )

        self.scrollbar = tk.Scrollbar(self.text_frame)
        self.scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # Text Widget
        self.text_area = tk.Text(
            self.text_frame,
            wrap=tk.WORD,
            yscrollcommand=self.scrollbar.set
        )
        self.text_area.pack(fill=tk.BOTH, expand=True)

        self.scrollbar.config(command=self.text_area.yview)

    def load_pdf(self):

        file_path = filedialog.askopenfilename(
            filetypes=[
                ("PDF Files", "*.pdf"),
                ("All Files", "*.*")
            ]
        )

        if not file_path:
            return

        # Reset previous extraction
        self.extracted_text = ""
        self.page_texts = []
        self.pdf_name = os.path.splitext(
            os.path.basename(file_path)
        )[0]

        self.txt_btn.config(state=tk.DISABLED)
        self.excel_btn.config(state=tk.DISABLED)

        self.status_label.config(
            text=f"Loading: {os.path.basename(file_path)}",
            fg="blue"
        )

        self.text_area.delete("1.0", tk.END)
        self.root.update_idletasks()

        try:
            # Extract PDF Text
            with pdfplumber.open(file_path) as pdf:

                for page_num, page in enumerate(pdf.pages, start=1):

                    page_text = page.extract_text()

                    if page_text:
                        page_content = page_text
                    else:
                        page_content = "[No readable text found on this page]"

                    self.page_texts.append(
                        (page_num, page_content)
                    )

                    self.extracted_text += (
                        f"--- Page {page_num} ---\n"
                        f"{page_content}\n\n"
                    )

            # Display extracted text
            self.text_area.insert(
                tk.END,
                self.extracted_text
            )

            # Enable export buttons
            self.txt_btn.config(state=tk.NORMAL)
            self.excel_btn.config(state=tk.NORMAL)

            self.status_label.config(
                text="Extraction Complete",
                fg="green"
            )

        except Exception as e:

            self.extracted_text = ""
            self.page_texts = []

            self.txt_btn.config(state=tk.DISABLED)
            self.excel_btn.config(state=tk.DISABLED)

            messagebox.showerror(
                "Error",
                f"Failed to read PDF:\n{str(e)}"
            )

            self.status_label.config(
                text="Error loading file",
                fg="red"
            )

    def export_txt(self):

        if not self.extracted_text:
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            initialfile=self.pdf_name + ".txt",
            filetypes=[("Text Files", "*.txt")]
        )

        if not file_path:
            return

        try:
            with open(
                file_path,
                "w",
                encoding="utf-8"
            ) as file:

                file.write(self.extracted_text)

            self.status_label.config(
                text="TXT Export Complete",
                fg="green"
            )

            messagebox.showinfo(
                "Export Complete",
                f"Text file saved successfully:\n{file_path}"
            )

        except Exception as e:

            messagebox.showerror(
                "Export Error",
                str(e)
            )

    def export_excel(self):

        if not self.page_texts:
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=self.pdf_name + ".xlsx",
            filetypes=[("Excel Files", "*.xlsx")]
        )

        if not file_path:
            return

        try:
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "PDF Extracted Text"

            # Create Headers
            sheet.append([
                "Page Number",
                "Line Number",
                "Extracted Text"
            ])

            # Format Headers
            for cell in sheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(
                    start_color="4472C4",
                    end_color="4472C4",
                    fill_type="solid"
                )

            # Export every page and every individual line
            for page_num, page_text in self.page_texts:

                lines = page_text.splitlines()

                for line_num, line in enumerate(lines, start=1):
                    sheet.append([
                        page_num,
                        line_num,
                        line
                    ])

            # Format Columns
            sheet.column_dimensions["A"].width = 15
            sheet.column_dimensions["B"].width = 15
            sheet.column_dimensions["C"].width = 100

            # Freeze Headers
            sheet.freeze_panes = "A2"

            # Enable Filters
            sheet.auto_filter.ref = sheet.dimensions

            # Save Workbook
            workbook.save(file_path)

            self.status_label.config(
                text="Excel Export Complete",
                fg="green"
            )

            messagebox.showinfo(
                "Export Complete",
                f"Excel file saved successfully:\n{file_path}"
            )

        except Exception as e:

            messagebox.showerror(
                "Export Error",
                str(e)
            )


if __name__ == "__main__":

    root = tk.Tk()
    app = PDFReaderApp(root)
    root.mainloop()
