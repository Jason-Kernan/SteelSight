
import tkinter as tk
from tkinter import filedialog, messagebox
import pdfplumber
import os
import re

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill


class PDFReaderApp:

    def __init__(self, root):
        self.root = root
        self.root.title("Steel Sight v.0002")
        self.root.iconbitmap(r"C:\Users\jtk01\AppData\Local\Programs\Python\Python314\DLLs\pyc.ico")
        self.root.geometry("700x550")


        self.pdf_path = None
        self.page_texts = []
        self.extracted_text = ""
        self.all_annotations = []

        # ORIGINAL GUI LAYOUT

        button_frame = tk.Frame(root)
        button_frame.pack(fill=tk.X, padx=10, pady=10)

        self.load_button = tk.Button(
            button_frame,
            text="Open PDF",
            command=self.load_pdf
        )
        self.load_button.pack(side=tk.LEFT, padx=5)

        self.txt_button = tk.Button(
            button_frame,
            text="Export TXT",
            command=self.export_txt,
            state=tk.DISABLED
        )
        self.txt_button.pack(side=tk.LEFT, padx=5)

        self.excel_button = tk.Button(
            button_frame,
            text="Export Excel",
            command=self.export_excel,
            state=tk.DISABLED
        )
        self.excel_button.pack(side=tk.LEFT, padx=5)

        self.status_label = tk.Label(
            root,
            text="No file loaded",
            fg="gray",
            anchor="w"
        )
        self.status_label.pack(fill=tk.X, padx=10)

        text_frame = tk.Frame(root)
        text_frame.pack(
            fill=tk.BOTH,
            expand=True,
            padx=10,
            pady=10
        )

        scrollbar = tk.Scrollbar(text_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.text_area = tk.Text(
            text_frame,
            wrap=tk.WORD,
            yscrollcommand=scrollbar.set
        )
        self.text_area.pack(
            side=tk.LEFT,
            fill=tk.BOTH,
            expand=True
        )

        scrollbar.config(command=self.text_area.yview)

    # --------------------------------
    # ANNOTATION HELPERS
    # --------------------------------

    def get_annotation_type(self, annotation):

        annotation_type = annotation.get("data", {}).get("Subtype")

        if annotation_type is None:
            annotation_type = annotation.get("subtype", "")

        return str(annotation_type).replace("/", "").strip()

    def line_inside_annotation(self, line, annotation):

        line_center_y = (line["top"] + line["bottom"]) / 2

        horizontal_overlap = (
            line["x1"] > annotation["x0"] and
            line["x0"] < annotation["x1"]
        )

        vertical_inside = (
            annotation["top"] <= line_center_y <= annotation["bottom"]
        )

        return horizontal_overlap and vertical_inside

    def extract_annotations(self, page, page_num, lines):

        annotations = []
        page_annotations = page.annots or []
        annotation_number = 0

        for annotation in page_annotations:

            annotation_type = self.get_annotation_type(annotation)

            if annotation_type.lower() in ("popup", "link", "widget"):
                continue

            x0 = annotation.get("x0")
            x1 = annotation.get("x1")
            top = annotation.get("top")
            bottom = annotation.get("bottom")

            if None in (x0, x1, top, bottom):
                continue

            annotation_number += 1

            bounds = {
                "x0": x0,
                "x1": x1,
                "top": top,
                "bottom": bottom
            }

            matching_lines = []

            for line in lines:
                if self.line_inside_annotation(line, bounds):
                    matching_lines.append(line["text"].strip())

            annotations.append({
                "page": page_num,
                "annotation_number": annotation_number,
                "type": annotation_type,
                "x0": x0,
                "top": top,
                "x1": x1,
                "bottom": bottom,
                "width": x1 - x0,
                "height": bottom - top,
                "text": " | ".join(matching_lines)
            })

        return annotations

    # --------------------------------
    # LOAD PDF
    # --------------------------------

    def load_pdf(self):

        file_path = filedialog.askopenfilename(
            title="Select PDF",
            filetypes=[("PDF Files", "*.pdf")]
        )

        if not file_path:
            return

        self.pdf_path = file_path
        self.page_texts = []
        self.extracted_text = ""
        self.all_annotations = []

        self.text_area.delete("1.0", tk.END)
        self.status_label.config(text="Processing PDF...", fg="gray")

        try:

            with pdfplumber.open(file_path) as pdf:

                for page_num, page in enumerate(pdf.pages, start=1):

                    # Remove overlapping duplicate PDF characters.
                    clean_page = page.dedupe_chars(
                        tolerance=1,
                        extra_attrs=(
                            "fontname",
                            "size",
                            "upright",
                            "text"
                        )
                    )

                    # Extract text lines with their coordinates.
                    lines = clean_page.extract_text_lines(
                        strip=True,
                        return_chars=False
                    )

                    # Detect PDF annotations.
                    annotations = self.extract_annotations(
                        page,
                        page_num,
                        lines
                    )

                    self.all_annotations.extend(annotations)

                    # Build corrected text.
                    page_lines = []
                    has_annotated_delivery_rows = False

                    for line in lines:

                        line_text = line["text"].strip()

                        if not line_text:
                            continue

                        is_delivery_row = bool(
                            re.match(
                                r"^\d{1,2}/\d{1,2}/\d{4}\b",
                                line_text
                            )
                        )

                        is_annotated = any(
                            self.line_inside_annotation(line, annotation)
                            for annotation in annotations
                        )

                        if is_delivery_row and is_annotated:

                            has_annotated_delivery_rows = True

                            if "New Orders" not in line_text:
                                line_text += " New Orders"

                        page_lines.append(line_text)

                    # Remove the standalone New Orders legend
                    # when annotated delivery rows were found.
                    if has_annotated_delivery_rows:

                        page_lines = [
                            text for text in page_lines
                            if text.strip() != "New Orders"
                        ]

                    page_content = "\n".join(page_lines)

                    if not page_content:
                        page_content = "[No readable text found on this page]"

                    self.page_texts.append({
                        "page": page_num,
                        "text": page_content,
                        "lines": lines,
                        "annotations": annotations
                    })

                    self.extracted_text += (
                        f"\n\n===== PAGE {page_num} =====\n\n"
                        f"{page_content}"
                    )

            self.text_area.insert(
                tk.END,
                self.extracted_text.strip()
            )

            self.txt_button.config(state=tk.NORMAL)
            self.excel_button.config(state=tk.NORMAL)

            self.status_label.config(
                text=f"Loaded: {os.path.basename(file_path)}",
                fg="gray"
            )

            messagebox.showinfo(
                "PDF Loaded",
                f"Successfully processed {len(self.page_texts)} pages.\n"
                f"Detected {len(self.all_annotations)} annotations."
            )

        except Exception as e:

            self.status_label.config(
                text="Error loading PDF",
                fg="red"
            )

            messagebox.showerror(
                "Error",
                f"An error occurred while processing the PDF:\n\n{str(e)}"
            )

    # --------------------------------
    # EXPORT TXT
    # --------------------------------

    def export_txt(self):

        if not self.extracted_text:
            messagebox.showwarning("No Data", "Please load a PDF first.")
            return

        save_path = filedialog.asksaveasfilename(
            title="Save Text File",
            defaultextension=".txt",
            filetypes=[("Text Files", "*.txt")]
        )

        if not save_path:
            return

        try:

            with open(save_path, "w", encoding="utf-8") as file:

                file.write(self.extracted_text.strip())

                file.write("\n\n\n===== PDF ANNOTATIONS =====\n\n")

                for annotation in self.all_annotations:

                    file.write(
                        f"Page: {annotation['page']}\n"
                        f"Annotation Number: {annotation['annotation_number']}\n"
                        f"Type: {annotation['type']}\n"
                        f"Coordinates: "
                        f"({annotation['x0']:.2f}, "
                        f"{annotation['top']:.2f}) to "
                        f"({annotation['x1']:.2f}, "
                        f"{annotation['bottom']:.2f})\n"
                        f"Width: {annotation['width']:.2f}\n"
                        f"Height: {annotation['height']:.2f}\n"
                        f"Associated Text: {annotation['text']}\n"
                        f"{'-' * 50}\n"
                    )

            messagebox.showinfo(
                "Export Complete",
                f"Text file saved successfully:\n\n{save_path}"
            )

        except Exception as e:
            messagebox.showerror("Export Error", str(e))

    # --------------------------------
    # EXPORT EXCEL
    # --------------------------------

    def export_excel(self):

        if not self.page_texts:
            messagebox.showwarning("No Data", "Please load a PDF first.")
            return

        save_path = filedialog.asksaveasfilename(
            title="Save Excel File",
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")]
        )

        if not save_path:
            return

        try:

            workbook = Workbook()

            # EXTRACTED TEXT WORKSHEET

            worksheet = workbook.active
            worksheet.title = "PDF Extracted Text"

            headers = [
                "Page Number",
                "Line Number",
                "Extracted Text",
                "Annotated",
                "Annotation Type",
                "Classification"
            ]

            worksheet.append(headers)

            for cell in worksheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(
                    start_color="4472C4",
                    end_color="4472C4",
                    fill_type="solid"
                )
                cell.alignment = Alignment(horizontal="center")

            for page_data in self.page_texts:

                page_num = page_data["page"]
                lines = page_data["lines"]
                annotations = page_data["annotations"]

                line_number = 0

                for line in lines:

                    line_text = line["text"].strip()

                    if not line_text:
                        continue

                    line_number += 1

                    is_delivery_row = bool(
                        re.match(
                            r"^\d{1,2}/\d{1,2}/\d{4}\b",
                            line_text
                        )
                    )

                    matching_annotations = []

                    for annotation in annotations:

                        bounds = {
                            "x0": annotation["x0"],
                            "x1": annotation["x1"],
                            "top": annotation["top"],
                            "bottom": annotation["bottom"]
                        }

                        if self.line_inside_annotation(line, bounds):
                            matching_annotations.append(annotation)

                    annotated = "YES" if matching_annotations else "NO"

                    annotation_types = ", ".join(
                        sorted(set(
                            a["type"] for a in matching_annotations
                        ))
                    )

                    classification = ""

                    if is_delivery_row and matching_annotations:

                        classification = "New Orders"

                        if "New Orders" not in line_text:
                            line_text += " New Orders"

                    worksheet.append([
                        page_num,
                        line_number,
                        line_text,
                        annotated,
                        annotation_types,
                        classification
                    ])

            worksheet.column_dimensions["A"].width = 15
            worksheet.column_dimensions["B"].width = 15
            worksheet.column_dimensions["C"].width = 75
            worksheet.column_dimensions["D"].width = 15
            worksheet.column_dimensions["E"].width = 20
            worksheet.column_dimensions["F"].width = 20

            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for row in worksheet.iter_rows(min_row=2):

                for cell in row:
                    cell.alignment = Alignment(
                        vertical="top",
                        wrap_text=True
                    )

                if row[3].value == "YES":
                    for cell in row:
                        cell.fill = PatternFill(
                            start_color="FFF2CC",
                            end_color="FFF2CC",
                            fill_type="solid"
                        )

            # ANNOTATIONS WORKSHEET

            annotation_sheet = workbook.create_sheet("Annotations")

            annotation_sheet.append([
                "Page Number",
                "Annotation Number",
                "Annotation Type",
                "X0",
                "Top",
                "X1",
                "Bottom",
                "Width",
                "Height",
                "Associated Text"
            ])

            for cell in annotation_sheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(
                    start_color="4472C4",
                    end_color="4472C4",
                    fill_type="solid"
                )
                cell.alignment = Alignment(horizontal="center")

            for annotation in self.all_annotations:

                annotation_sheet.append([
                    annotation["page"],
                    annotation["annotation_number"],
                    annotation["type"],
                    annotation["x0"],
                    annotation["top"],
                    annotation["x1"],
                    annotation["bottom"],
                    annotation["width"],
                    annotation["height"],
                    annotation["text"]
                ])

            widths = {
                "A": 15,
                "B": 20,
                "C": 20,
                "D": 12,
                "E": 12,
                "F": 12,
                "G": 12,
                "H": 12,
                "I": 12,
                "J": 75
            }

            for column, width in widths.items():
                annotation_sheet.column_dimensions[column].width = width

            annotation_sheet.freeze_panes = "A2"
            annotation_sheet.auto_filter.ref = annotation_sheet.dimensions

            for row in annotation_sheet.iter_rows(min_row=2):
                for cell in row:
                    cell.alignment = Alignment(
                        vertical="top",
                        wrap_text=True
                    )

            workbook.save(save_path)

            messagebox.showinfo(
                "Export Complete",
                f"Excel file saved successfully:\n\n{save_path}"
            )

        except Exception as e:
            messagebox.showerror("Export Error", str(e))


if __name__ == "__main__":

    root = tk.Tk()
    app = PDFReaderApp(root)
    root.mainloop()
