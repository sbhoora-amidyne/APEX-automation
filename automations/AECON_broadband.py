import time
from actions import *
from pywinauto.uia_defines import IUIA
from pywinauto.uia_element_info import UIAElementInfo
from pywinauto.controls.uiawrapper import UIAWrapper
from processExcel import load_rows

def aecon_automation():
    rows = load_rows(Path(r"C:\Users\ShubhiBhoora\repositories\APEX-automation\08066.xlsx").with_name("08066.xlsx"))
    # print(rows)
    
    win = login_and_load_app()
    
    for row in rows:
        print(row["POLE BARCODE"])
        selectForm(win, "Broadband Aecon Form")
        win.child_window(auto_id="WidgetScroller", control_type="Pane").wait("visible", timeout=30)
        set_text(win, "existingPoleBarcode", row['POLE BARCODE'])      
        time.sleep(2)
        win.type_keys("{TAB 3}")
        win.type_keys("^a{DELETE}")
        win.type_keys(row['NEW PA'], with_spaces=True)
        set_text(win, "user", row['User'])
        set_text(win, "company", "Aecon")
        win.type_keys("{TAB}")
        date_str, time_str = iso_to_date_time(row['Submitted Date'])
        set_date(win, "date", date_str, time_str)

        label = win.child_window(auto_id="juowner_1b8").child_window(title="BELL", auto_id="TitleLeft", control_type="Text")
        container = label.parent().parent()          # Text → TitleContainer → Container
        checkbox = next(c for c in container.children() if c.element_info.automation_id == "CheckBox")

        try:
            checked = checkbox.iface_toggle.CurrentToggleState == 1
        except Exception:
            checked = False

        if not checked:
            scroll_into_view(win, checkbox)
            checkbox.click_input()

        submitBtn = win.child_window(auto_id="untitled166_66b_6fe_e64_79c_462_cf8_c86_cb0").child_window(title="Tap Here", control_type="Button")
        submitBtn.invoke()

        # win.print_control_identifiers()

        combo = win.child_window(auto_id="untitled352_3a7_458_f22").child_window(auto_id="DropDown", control_type="ComboBox")
        tab_into_view(win, combo)
        combo.expand()
        send_keys("A")                      # open the list
        send_keys("{ENTER}")

        completeBtn = win.child_window(title="COMPLETE", control_type="Button")
        completeBtn.invoke()