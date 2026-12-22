# REPLACE POLE - Enter new pole type and Pole Depth cols should BOTH be populated
# MAKE-READY - Guy and Anchor Standard: populated with Guard???? OR Afer Work is complete - Full Photo: includes insulator changed/new/spec OR guy installed/spec/add OR Before work is complete - Full Photo: suspect insulator
# NO WORK REQUIRED - After Work is complete - Full Photo: includes no work OR not/non suspect

import os
import re
import pymupdf
import openpyxl
import io
from pathlib import Path   # FIXED: needed in iconic_resub_automation
from PIL import Image
from openpyxl.styles import Alignment
import time
from actions import *
from pywinauto.uia_defines import IUIA
from pywinauto.uia_element_info import UIAElementInfo
from pywinauto.controls.uiawrapper import UIAWrapper
from processExcel import load_rows


def pdfExtract():
    pdf_folder = r"C:\Users\ShubhiBhoora\repositories\APEX-automation\pdfs"
    excel_file = os.path.join(pdf_folder, "pole_tracking.xlsx")
    paps_file = os.path.join(pdf_folder, "PAPs.xlsx")

    FIELDS = {
        "Pole Barcode": "information",
        "Feeder ID": "",
        "Op Centre": "",
        "PA": "enterpanumber",
        "PAP": "",
        "Pole Info": "enternewpoletype/information(class2-55',etc.)",
        "Pole Depth": "poledepth",
        "Guy and Anchor": "anchorstandard",
        "Before Work Full": "beforeworkiscomplete-fullphotoofoldpole/assets",
        "After Work Full": "afterworkiscomplete-fullphotoofnewpole/assets",
        "After Work - New Barcode": "afterworkiscomplete-barcodephoto(ensurebarcodetextislegible/notblurry/noglare)",
    }
    LABEL_TO_COL = {v: k for k, v in FIELDS.items()}

    SKIP = ["Telecom Transferred", "INFO REQUIRED", "*INFO/PHOTOS REQUIRED"]

    # FIXED: load PAPs lookup ONCE, before the PDF loop
    paps_wb = openpyxl.load_workbook(paps_file, data_only=True)
    paps_ws = paps_wb.active

    header = [str(c.value).strip() if c.value is not None else "" for c in paps_ws[1]]
    pa_col = header.index("PA")
    pap_col = header.index("PAP")

    PA_TO_PAP = {}
    for r in paps_ws.iter_rows(min_row=2, values_only=True):
        pa = r[pa_col]
        if pa is not None:
            PA_TO_PAP[str(pa).strip().upper()] = r[pap_col]

    headers = ["PDF File"] + list(FIELDS)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(headers)

    for pdf_name in os.listdir(pdf_folder):
        if not pdf_name.lower().endswith(".pdf"):
            continue
        file = os.path.join(pdf_folder, pdf_name)
        print("=====", pdf_name)

        row = {col: "" for col in FIELDS}

        output_folder = os.path.splitext(file)[0]
        os.makedirs(output_folder, exist_ok=True)

        pdf_file = pymupdf.open(file)
        beforeFull = beforeBarcode = afterFull = next = poleBarcode = False

        for page_index in range(len(pdf_file)):
            page = pdf_file.load_page(page_index)

            blocks = page.get_text("dict", sort=True)["blocks"]

            image_index = 0
            for block in blocks:
                if block["type"] == 0:

                    text = "\n".join(
                        "".join(span["text"] for span in line["spans"])
                        for line in block["lines"]
                    )

                    if next and not text.startswith("FORM ID"):
                        if not any(s in text for s in SKIP):
                            row[next] = text.strip()
                        next = "Feeder ID" if next == "Pole Barcode" else False
                        continue

                    t = "".join(text.split()).lower()
                    if "beforeworkiscomplete-fullphoto" in t:
                        beforeFull = True
                    elif "beforeworkiscomplete-barcodephoto" in t:
                        beforeBarcode = True
                    elif "afterworkiscomplete-fullphoto" in t:
                        afterFull = True

                    lines = text.split("\n")
                    acc = ""
                    for i, line in enumerate(lines):
                        acc += "".join(line.split()).lower()
                        if acc in FIELDS.values():
                            value = "\n".join(lines[i + 1:]).strip()
                            if value and not any(s in value for s in SKIP):
                                row[LABEL_TO_COL[acc]] = value
                            elif not value:
                                next = LABEL_TO_COL[acc]
                            break

                elif block["type"] == 1:
                    image_index += 1
                    if page_index == 0:
                        continue

                    if beforeFull:
                        beforeFull = False
                        image_name = f"sitePhoto.{block['ext']}"
                    elif beforeBarcode:
                        beforeBarcode = False
                        image_name = f"barcodePhoto.{block['ext']}"
                    elif afterFull:
                        afterFull = False
                        image_name = f"basePole_siteDepart.{block['ext']}"
                    else:
                        image_name = f"image{page_index+1}_{image_index}.{block['ext']}"

                    image_path = os.path.join(output_folder, image_name)
                    with open(image_path, "wb") as image_file:
                        image_file.write(block["image"])

        pdf_file.close()

        parts = re.split(r"[ _]+", row["Feeder ID"].strip())
        row["Op Centre"] = parts[2] if len(parts) > 2 else ""

        # FIXED: set PAP BEFORE writing the row
        row["PAP"] = PA_TO_PAP.get(row["PA"].strip().upper(), "")

        # FIXED: write the row once per PDF (was inside the PAPs loop)
        row["PDF File"] = pdf_name
        ws.append([row.get(h, "") for h in headers])
        print(row)

    for column in ws.columns:
        max_len = 0
        for cell in column:
            if cell.value is not None:
                longest_line = max(len(line) for line in str(cell.value).split("\n"))
                max_len = max(max_len, longest_line)
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions[column[0].column_letter].width = max_len + 2

    wb.save(excel_file)
    print("Saved:", excel_file)

######## FORM SUBMISSION AUTOMATION BELOW ########

def iconic_resub_automation():
    rows = load_rows(Path(r"C:\Users\ShubhiBhoora\repositories\APEX-automation\pdfs\pole_tracking.xlsx"))   # FIXED
    
    win = login_and_load_app()

    for row in rows:
        selectForm(win, "Broadband Iconic Form")

        win.child_window(auto_id="WidgetScroller", control_type="Pane").wait("visible", timeout=30)
        set_text(win, "barcode", row['Pole Barcode'])
        win.print_control_identifiers()