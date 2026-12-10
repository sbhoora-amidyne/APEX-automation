import time
from actions import *
from pywinauto.uia_defines import IUIA
from pywinauto.uia_element_info import UIAElementInfo
from pywinauto.controls.uiawrapper import UIAWrapper
from processExcel import load_rows

def focused():
    return UIAWrapper(UIAElementInfo(IUIA().iuia.GetFocusedElement()))

def set_date(win, sid, date=None, time=None):
    """date: 'DD-MMM-YYYY', time: 'HH:MM:{AM/PM}'"""
    day, month, year = date.split("-")
    hour, minute, ampm = time.split(":")
    sec = win.child_window(auto_id=sid)

    d = sec.child_window(auto_id="PART_DateText", control_type="Edit")
    d.type_keys("^a{DELETE}")
    d.type_keys(day)
    d.type_keys("{TAB}")
    d.type_keys("^a{DELETE}")
    d.type_keys(month)
    d.type_keys("{TAB}")
    d.type_keys(year)
    d.type_keys("{TAB}")
    d.type_keys("^a{DELETE}")
    d.type_keys(hour)
    d.type_keys("{TAB}")
    d.type_keys(minute)
    d.type_keys("{TAB}")
    if (ampm.upper() == "AM" and win.child_window(auto_id=sid).child_window(auto_id="PART_TimeText", control_type="Edit").window_text() != f"{int(hour) % 12:02d}:{int(minute):02d}") or (ampm.upper() == "PM" and win.child_window(auto_id=sid).child_window(auto_id="PART_TimeText", control_type="Edit").window_text() != f"{int(hour) % 12 + 12:02d}:{int(minute):02d}"):
        d.type_keys("{ENTER}")

def set_text(win, sid, text):
    box = win.child_window(auto_id=sid).child_window(auto_id="Answer", control_type="Edit")
    box.set_focus()
    box.type_keys("^a{DELETE}")
    box.type_keys(text, with_spaces=True)

def add_photo(win, sid, file_path = r"C:\Users\ShubhiBhoora\OneDrive - Amidyne Solutions\Pictures\Screenshots\Screenshot 2026-12-07 101739.png"):
    # PoleBarcodePhoto
    chooseBtn = win.child_window(auto_id=sid).child_window(auto_id="ChooseBtn", control_type="Button")
    clearBtn = win.child_window(auto_id=sid).child_window(auto_id="ClearBtn", control_type="Button")

    if clearBtn.exists(timeout=2):
        clearBtn.set_focus()
        clearBtn.invoke()

    if chooseBtn.exists(timeout=2):
        chooseBtn.set_focus()
        chooseBtn.invoke()
        choose_file(win, chooseBtn, file_path)

def select_option(win, sid, label):
    btn = (win.child_window(auto_id=sid).child_window(auto_id="OptionBtns", control_type="Pane").child_window(title=label, control_type="Button"))
    btn.set_focus()
    btn.invoke()

def add_inspection(win):
    addInspectionBtn = win.child_window(auto_id="tablezz0").child_window(auto_id="RowAddBtn", control_type="Button")
    addInspectionBtn.set_focus()
    addInspectionBtn.invoke()
    
    typ = win.child_window(auto_id="findingType").child_window(auto_id="DropDown", control_type="ComboBox")

    DeleteRepeatBtn = win.child_window(auto_id="DeleteRepeatBtn", control_type="Button")
    yesBtn = win.child_window(title="Yes", control_type="Button")

    findings = True
    while findings:
        if typ.exists(timeout=2):
            typ.expand()
            if typ.descendants(control_type="ListItem")[0].is_selected() == 1:
                typ.collapse()
                findings = False

                DeleteRepeatBtn.set_focus() 
                DeleteRepeatBtn.invoke()

                yesBtn.set_focus()
                yesBtn.invoke()
                break
            else:
                typ.collapse()
                addFindings = win.child_window(title="Add Findings", control_type="Button")
                addFindings.set_focus()
                addFindings.invoke()
        else: 
            break
    
    # win.print_control_identifiers()
    
    inspectionRows = win.child_window(auto_id="tablezz0").child_window(auto_id="Rows", control_type="Pane")
    i = 0
    while inspectionRows.exists(timeout=2):
        rows = inspectionRows.children(control_type="Pane")
        if i >= len(rows):
            break
        cells = rows[i].children(control_type="Text")

        if len(cells) > 4 and cells[4].window_text().strip() == "No Findings":
            cells[1].click_input()
            DeleteRepeatBtn.invoke()
            yesBtn.wait("enabled", timeout=10)
            yesBtn.invoke()
            time.sleep(1)
        else:
            i += 1

    remainingRows = len(inspectionRows.children(control_type="Pane")) if inspectionRows.exists(timeout=2) else 0

    if remainingRows == 0:
        addInspectionBtn.set_focus()
        addInspectionBtn.invoke()
        typ.set_focus()
        typ.type_keys("%{DOWN}N{ENTER}", with_spaces=True)
        set_text(win, "inspectorComments", "No Findings On Site.")
        add_photo(win, "optionalPhoto")
        addFindings = win.child_window(title="Complete", control_type="Button")
        addFindings.set_focus()
        addFindings.invoke()

def add_observation(win, numObservations, observationComments):
    addObservation = win.child_window(auto_id="Additonalphotoszz0").child_window(auto_id="RowAddBtn", control_type="Button")
    addObservation.set_focus()
    addObservation.invoke()

    comments = observationComments.split("|")

    for i in range(numObservations):
        set_text(win, "PhotoDescription", comments[i])
        add_photo(win, "otherMakeReadyPhoto_302e_dac_3ee")
        nextPhoto = win.child_window(title="Tap Here", control_type="Button")
        nextPhoto.set_focus()
        nextPhoto.invoke()

        if i == numObservations - 1:
            completeBtn = win.child_window(auto_id="DeleteRepeatBtn", control_type="Button")
            completeBtn.set_focus()
            completeBtn.invoke()
            yesBtn = win.child_window(title="Yes", control_type="Button")
            yesBtn.set_focus()
            yesBtn.invoke()

def qaqc_post_inspection_automation():
    rows = load_rows(Path(r"C:\Users\ShubhiBhoora\repositories\APEX-automation\test.xlsx").with_name("test.xlsx"))

    win = login_and_load_app()

    for row in rows:
        selectForm(win, "QA/QC Post-Inspection Form")

        win.child_window(auto_id="WidgetScroller", control_type="Pane").wait("visible", timeout=30)
        set_text(win, "barcode", row['Pole Barcode'])
        if row["Barcode Photo"] == "Yes":
            add_photo(win, "PoleBarcodePhoto")
        if row["Site Photo"] == "Yes":
            add_photo(win, "WorkLocationPhoto")

        set_text(win, "user", row['Inspector Name'])
        set_text(win, "company", row['Inspector Company'])
        
        win.type_keys("{TAB}")
        if row['Inspection Date+Time'] == "" and row['Inspection Date+Time'] == "":
            day   = win.child_window(auto_id="PART_Day",   control_type="Edit").window_text()
            month = win.child_window(auto_id="PART_Month", control_type="Edit").window_text()
            year  = win.child_window(auto_id="PART_Year",  control_type="Edit").window_text()
            
            win.type_keys("{TAB 3}")
            
            hour = win.child_window(auto_id="PART_Hours",   control_type="Edit").window_text()
            min = win.child_window(auto_id="PART_Minutes", control_type="Edit").window_text()
            ampm_btn = win.child_window(auto_id="PART_AmPm", control_type="Button")
            ampm = ampm_btn.window_text()

            print(f"{hour}:{min}:{ampm}")
            
            win.type_keys("{TAB 3}")
            
            set_date(win, "Latestreviewdate", f"{day}-{month}-{year}" , f"{hour}:{min}:{ampm}")
        else:
            set_date(win, "date", row['Inspection Date+Time'].split(" ")[0], row['Inspection Date+Time'].split(" ")[1])
            win.type_keys("{TAB}")
            set_date(win, "Latestreviewdate", row['Latest Review Date+Time'].split(" ")[0], row['Latest Review Date+Time'].split(" ")[1])

        # add_inspection(win)
        # if int(row['Observation Photo(s)']) > 0:
        #     add_observation(win, int(row['Observation Photo(s)']), row['Observation Comments'])

        # ######### EXIT WITHOUT SAVING FOR NOW
        exit = win.child_window(auto_id="LeftBtn0", control_type="Button")
        exit.set_focus()
        exit.invoke()
        exitConf = win.child_window(auto_id="PART_NegativeButton", control_type="Button")
        exitConf.set_focus()
        exitConf.invoke()
        exitConfConf = win.child_window(auto_id="PART_AffirmativeButton", control_type="Button")
        exitConfConf.set_focus()
        exitConfConf.invoke()
        
        