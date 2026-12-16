import time
from actions import *
from pywinauto.uia_defines import IUIA
from pywinauto.uia_element_info import UIAElementInfo
from pywinauto.controls.uiawrapper import UIAWrapper
from processExcel import load_rows

def findings(win): 
    tab_into_view(win, win.child_window(auto_id="showObs").child_window(title="Yes", control_type="Button"))
    DeleteRepeatBtn = win.child_window(auto_id="DeleteRepeatBtn", control_type="Button")
    yesBtn = win.child_window(auto_id="PART_AffirmativeButton", control_type="Button")
    observations = []

    findingRows = win.child_window(auto_id="tablezz0").child_window(auto_id="Rows", control_type="Pane")
    i = 0
    while findingRows.exists(timeout=2):

        rows = findingRows.children(control_type="Pane")
        if i >= len(rows):
            break
        cells = rows[i].children(control_type="Text")
        texts = [c.window_text().strip() for c in cells]
        print(f"Row {i}: {texts}")

        inspComments = "barcode" in texts[7].lower().replace(" ", "")
        resComments = "not" in texts[9].lower() and ("defect" in texts[9].lower() or "finding" in texts[9].lower())
        print("insp ", inspComments)
        print("res ", resComments)

        if (texts[2] != "No Findings" or texts[3] != "No Findings") and (inspComments or resComments):
            print("DELETE")
            cells[0].click_input()
            # win.print_control_identifiers()

            observations.append(texts[9])
            ##### DELETE FINDING #####
            cells[1].click_input()
            DeleteRepeatBtn.invoke()
            # win.print_control_identifiers()
            yesBtn.wait("enabled", timeout=10)
            yesBtn.invoke()
            time.sleep(1)
        elif texts[8].lower() == "not a defect" or texts[2] == "No Findings" or inspComments or resComments:
            observations.append(texts[9])
            i += 1
        else:
            i += 1

        # findingType  = texts[0]   # Construct
        # category     = texts[2]   # Pole Installation
        # subcategory  = texts[3]   # Incomplete Backfill
        # comments     = texts[7]   # Backfill
        # resolved     = texts[8]   # Yes / Not A Defect
        # resolution   = texts[9]   # Topped up backfill

        ####### CHECK inspector comments: "pole" / "barcode", then if finding category is NOT "Not finding", then delete entry
        ####### CHECK resolution comments: "Not Defect" //there can be words in between but the order should be Not comes first and then there is defect somewhere later
        ####### anything determined as "Not a defect/finding" should be moved to observations/additional photos

    ###### if no findings, there should be a finding for NO FINDINGS
    # if remainingRows == 0:
    #     addInspectionBtn.set_focus()
    #     addInspectionBtn.invoke()
    #     typ.set_focus()
    #     typ.type_keys("%{DOWN}N{ENTER}", with_spaces=True)
    #     set_text(win, "inspectorComments", "No Findings On Site.")
    #     addFindings = win.child_window(title="Complete", control_type="Button")
    #     addFindings.set_focus()
    #     addFindings.invoke()
    
    return observations

def additional(win, observationComments=""):
    addObservation = win.child_window(auto_id="showObs").child_window(title="Yes", control_type="Button")
    tab_into_view(win, addObservation)
    addObservation.set_focus()
    addObservation.invoke()
    viewObs = win.child_window(auto_id="obsTablezz0").child_window(title="View Observations", control_type="Button")
    tab_into_view(win, viewObs)
    viewObs.set_focus()
    viewObs.invoke()
    win.print_control_identifiers()

    # comments = observationComments.split("|")

    # for i in range(len(observationComments)):
    #     set_text(win, "PhotoDescription", comments[i])
    #     add_photo(win, "otherMakeReadyPhoto_302e_dac_3ee")
    #     nextPhoto = win.child_window(title="Tap Here", control_type="Button")
    #     nextPhoto.set_focus()
    #     nextPhoto.invoke()

    #     if i == len(observationComments) - 1:
    #         completeBtn = win.child_window(auto_id="DeleteRepeatBtn", control_type="Button")
    #         completeBtn.set_focus()
    #         completeBtn.invoke()
    #         yesBtn = win.child_window(title="Yes", control_type="Button")
    #         yesBtn.set_focus()
    #         yesBtn.invoke()

def qaqc_remediation_automation():
    rows = load_rows(Path(r"C:\Users\ShubhiBhoora\repositories\APEX-automation\test.xlsx").with_name("test2.xlsx"))

    win = login_and_load_app()

    for row in rows:
        selectForm(win, "QA/QC Remediation Form")
        win.child_window(auto_id="WidgetScroller", control_type="Pane").wait("visible", timeout=30)
        
        set_text(win, "barcode", row['Pole Barcode'])
        # set_text(win, "user", row['Name'])
        # set_text(win, "company", row['Company'])
        # win.type_keys("{TAB}")
        # set_date(win, "date", row['Date+Time'].split(" ")[0], row['Date+Time'].split(" ")[1])
        ### Update Final Photo

        ### Remove from Findings and Add to Observations
        obs = findings(win)
        print(obs)
        # additional(win)
        
        # ######### EXIT WITHOUT SAVING FOR NOW #########
        exit_without_save(win)

        

