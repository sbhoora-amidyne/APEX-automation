import os
import re
import pymupdf
import openpyxl
import io
from pathlib import Path   # FIXED: needed in iconic_resub_automation
from PIL import Image
from openpyxl.styles import Alignment, PatternFill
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

    # Excel column -> label in the PDF (lowercase, no spaces). "" = filled in another way.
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
        "Pole Action": "",
        "MRAC Action": "",
    }
    LABEL_TO_COL = {v: k for k, v in FIELDS.items() if v}

    SKIP = ["Telecom Transferred", "INFO REQUIRED", "*INFO/PHOTOS REQUIRED"]
    NA = ("", "NA")

    # PA -> (PAP, Op Centre), loaded once from PAPs.xlsx
    paps_wb = openpyxl.load_workbook(paps_file, data_only=True)
    paps_ws = paps_wb.active

    header = [str(c.value).strip() if c.value is not None else "" for c in paps_ws[1]]
    pa_col, pap_col, op_col = (header.index(h) for h in ("PA", "PAP", "OP Centre"))

    PA_LOOKUP = {}
    for r in paps_ws.iter_rows(min_row=2, values_only=True):
        if r[pa_col] is not None:
            PA_LOOKUP[str(r[pa_col]).strip().upper()] = (r[pap_col], r[op_col])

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
        beforeFull = beforeBarcode = afterFull = False
        pending_col = None  # column waiting for its value in the next text block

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

                    if pending_col and not text.startswith("FORM ID"):
                        if not any(s in text for s in SKIP):
                            row[pending_col] = text.strip()
                        pending_col = "Feeder ID" if pending_col == "Pole Barcode" else None
                        continue

                    t = "".join(text.split()).lower()
                    if "beforeworkiscomplete-fullphoto" in t:
                        beforeFull = True
                    elif "beforeworkiscomplete-oldbarcodephoto" in t or "beforeworkiscomplete-barcodephoto" in t:
                        beforeBarcode = True
                    elif "afterworkiscomplete-fullphoto" in t:
                        afterFull = True

                    lines = text.split("\n")
                    acc = ""
                    for i, line in enumerate(lines):
                        acc += "".join(line.split()).lower()
                        if acc in LABEL_TO_COL:
                            value = "\n".join(lines[i + 1:]).strip()
                            if value and not any(s in value for s in SKIP):
                                row[LABEL_TO_COL[acc]] = value
                            elif not value:
                                pending_col = LABEL_TO_COL[acc]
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

        # PAP and Op Centre both come from PAPs.xlsx, matched on PA
        pa = re.sub(r"\D", "", row["PA"])[-5:]
        row["PAP"], row["Op Centre"] = next((v for k, v in PA_LOOKUP.items() if len(pa) == 5 and pa in k), ("", ""))

        # Temporary cleaned copies, used only for the checks below
        info = row["Pole Info"].replace("/", "").strip().upper()
        depth = row["Pole Depth"].replace("/", "").strip().upper()
        guyAnchor = row["Guy and Anchor"].replace("/", "").strip().upper()
        afterWork = row["After Work Full"].lower()

        # "suspect" contains "spec", so ignore "not suspect" when checking insulators
        insulatorText = afterWork.replace("not suspect", "")
        insulator = "insulator" in afterWork and any(w in insulatorText for w in ("changed", "new", "spec"))
        guy = "guy" in afterWork and any(w in afterWork for w in ("installed", "spec"))

        if info not in NA and depth not in NA:
            row["Pole Action"] = "REPLACE POLE"
        elif insulator or guy or guyAnchor not in NA:
            row["Pole Action"] = "MAKE READY"
            if "guy" in afterWork:
                row["MRAC Action"] = "Anchor"
            elif "insulator" in afterWork:
                row["MRAC Action"] = "Suspect Insulator"
            elif any(w in afterWork for w in ("barcode", "wire", "bus")):
                row["MRAC Action"] = "Other"
        elif afterWork.replace("/", "").strip() == "na" or "no work" in afterWork or "not suspect" in afterWork:
            row["Pole Action"] = "NO WORK REQUIRED"
        else:
            row["Pole Action"] = ""
        # otherwise Pole Action stays blank, including when After Work Full is blank

        row["PDF File"] = pdf_name
        ws.append([row.get(h, "") for h in headers])
        print(row)

    fill = PatternFill("solid", fgColor="FFC000")
    for cell in ws[1]:
        if cell.value.lower() in ("mrac action", "pole action"):
            cell.fill = fill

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
    pdf_folder = r"C:\Users\ShubhiBhoora\repositories\APEX-automation\pdfs"
    rows = load_rows(Path(r"C:\Users\ShubhiBhoora\repositories\APEX-automation\pdfs\pole_tracking.xlsx"))   # FIXED
    
    win = login_and_load_app()

    for row in rows[:1]:
        selectForm(win, "Broadband Iconic Form")
        win.child_window(auto_id="WidgetScroller", control_type="Pane").wait("visible", timeout=30)

        ###### SET USER, COMPANY, DATE INFO ######

        set_text(win, "existingPoleBarcode", row['Pole Barcode'])
        photo_folder = os.path.join(pdf_folder, Path(row["PDF File"]).stem)
        add_photo(win, "existingPoleBarcodePhoto", str(list(Path(photo_folder).glob("barcodePhoto.*"))[0]), False)
        
        tab_into_view(win, win.child_window(auto_id="pap").child_window(auto_id="Answer", control_type="Edit"))
        if not has_title(win, "pap"):
            set_text(win, "pap", row["PAP"])

        if not has_title(win, "pa"):
            set_text(win, "pa", row["PA"])

        add_photo(win, "existingSitePhoto", str(list(Path(photo_folder).glob("sitePhoto.*"))[0]), False)
        # # win.print_control_identifiers()
        if win.child_window(auto_id="opcentre_7ea", control_type="Pane").exists(timeout=1):
            tab_into_view(win, win.child_window(auto_id="opcentre_7ea").child_window(auto_id="SearchBox", control_type="Edit"))
            set_text(win, "opcentre_7ea", row['Op Centre'], "SearchBox") # set_text(win, "opcentre", row['Op Centre'], "SearchBox")
            send_keys("{TAB}")
            send_keys("{ENTER}")

        tab_into_view(win, win.child_window(title="Tap Here", control_type="Button"))
        if win.child_window(auto_id="stationfeeder_0f9", control_type="Pane").exists(timeout=1):
            set_text(win, "stationfeeder_0f9", row['Feeder ID'])
        
        # win.print_control_identifiers()
        if row['Pole Action'].strip() != "":
            poleAction = win.child_window(auto_id="poleAction").child_window(auto_id="DropDown", control_type="ComboBox")
            poleAction.expand()
            send_keys("row['Pole Action']")
            print("POLE", "'", row['Pole Action'], "'")
            send_keys("{ENTER}")

        for btn in win.descendants(title="No", control_type="Button"):
            btn.set_focus()
            btn.invoke()
        
        # win.descendants(title="Tap Here", control_type="Button")[0].set_focus()
        # win.descendants(title="Tap Here", control_type="Button")[0].invoke()

def has_title(win, auto_id):
    pane = win.child_window(auto_id=auto_id, control_type="Pane")
    return bool(pane.child_window(auto_id="Answer", control_type="Edit").window_text().strip())
