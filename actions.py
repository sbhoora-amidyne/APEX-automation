from pywinauto import Application, Desktop
from pywinauto.keyboard import send_keys
from pywinauto.uia_defines import IUIA
from pywinauto.uia_element_info import UIAElementInfo
import time
from pathlib import Path
from datetime import datetime

# win.print_control_identifiers()

USERNAME = "sbhoora@amidyne.com"
PASSWORD = "Prakhar.28"
INSTALLER = r"C:\Users\ShubhiBhoora\Downloads\apexapp_64Setup (1).exe"


def load(INSTALLER, title):
    win = Desktop(backend="uia").window(title=title)

    if win.exists(timeout=2):                 # app already open -> just attach
        print("App already open")
    else:
        Application(backend="uia").start(INSTALLER)

    win.wait("visible enabled ready", timeout=60)
    win.set_focus()
    return win

def is_login_screen(win):
    return win.child_window(auto_id="LoginIdBox", control_type="Edit").exists(timeout=3)

def login(win, USERNAME, PASSWORD):
    username_input = win.child_window(auto_id="LoginIdBox", control_type="Edit").wait("visible enabled", timeout=30)
    username_input.click_input()
    username_input.type_keys("^a{BACKSPACE}").type_keys(USERNAME, with_spaces=True)
    win.child_window(auto_id="LoginBtn", control_type="Button").wait("enabled", timeout=30).click_input()
    password_input = win.child_window(auto_id="PasswordBox", control_type="Edit").wait("visible enabled", timeout=30)
    password_input.click_input()
    password_input.type_keys("^a{BACKSPACE}").type_keys(PASSWORD, with_spaces=True)
    win.child_window(auto_id="LoginBtn", control_type="Button").wait("enabled", timeout=30).click_input()

def login_and_load_app():
    win = load(INSTALLER, "APEX by Amidyne Solutions")

    if is_login_screen(win):                  # only log in if the login box is showing
        login(win, USERNAME, PASSWORD)
        progressBarWait(win, timeout=60)
    else:
        print("Already logged in, skipping login")

    return win

def progressBarWait(win, timeout=60):
    progress_bar = win.child_window(control_type="ProgressBar").wait("visible enabled", timeout=timeout)
    while True:
        if not progress_bar.is_visible() or not progress_bar.is_enabled():
            break
        time.sleep(1)

def tab_to(win, title, max_tabs=50):
    for _ in range(max_tabs):
        el = UIAElementInfo(IUIA().iuia.GetFocusedElement())
        if el.name == title:
            return el
        win.type_keys("{TAB}")
    raise RuntimeError(f"Never reached {title!r}")

def selectForm(win, form_name):
    tab_to(win, form_name)
    win.child_window(title=form_name, control_type="Button").wait("visible enabled", timeout=10).click_input()

def choose_file(win, button, file_path, timeout=30):
    file_path = str(Path(file_path).resolve())
    if not Path(file_path).exists():
        raise FileNotFoundError(file_path)

    button.set_focus()
    button.click_input()

    dlg = win.child_window(control_type="Window", title_re="Open|Select.*|Choose.*|Browse.*")
    if not dlg.exists(timeout=5):
        dlg = Desktop(backend="uia").window(control_type="Window", title_re="Open|Select.*|Choose.*|Browse.*")
    dlg.wait("visible enabled", timeout=timeout)

    name_box = dlg.child_window(auto_id="1148", control_type="Edit")   # "File name:" box
    name_box.set_edit_text(file_path)
    name_box.type_keys("{ENTER}")


###### APEX FORM ACTIONS ######

def set_text(win, sid, text, aid="Answer"):
    box = win.child_window(auto_id=sid).child_window(auto_id=aid, control_type="Edit")
    box.set_focus()
    box.type_keys("^a{DELETE}")
    box.type_keys(text, with_spaces=True)

def iso_to_date_time(iso):
    # "2026-10-28T21:49:14.6440000Z" → trim to 6 decimal places so Python can parse it
    iso = iso.strip().rstrip("Z")[:26]
    dt = datetime.fromisoformat(iso)
    hour12 = dt.hour % 12 or 12
    date_str = f"{dt.day}-{dt.strftime('%b')}-{dt.year}"              # "8-Oct-2026"
    time_str = f"{hour12}:{dt.minute:02d}:{dt.strftime('%p')}"         # "9:49:PM"
    return date_str, time_str

def set_date(win, sid, date_str, time_str):
    """date: 'DD-MMM-YYYY', time: 'HH:MM:{AM/PM}'"""
    day, month, year = date_str.split("-")
    hour, minute, ampm = time_str.split(":")
    sec = win.child_window(auto_id=sid)

    d = sec.child_window(auto_id="PART_DateText", control_type="Edit")
    d.type_keys("^a{DELETE}")
    send_keys(day)
    send_keys("{TAB}")
    send_keys("^a{DELETE}")
    send_keys(month)
    send_keys("{TAB}")
    send_keys(year)
    send_keys("{TAB}")
    send_keys("^a{DELETE}")
    send_keys(str(int(hour)))          # "09" → "9"
    send_keys("{TAB}")
    send_keys(minute)
    send_keys("{TAB}")

    ampmBtn = win.child_window(auto_id="PART_AmPm", control_type="Button")
    if ampmBtn.exists(timeout=1) and ampmBtn.window_text().upper() != ampm.upper():
        ampmBtn.click_input()

    expected = f"{int(hour) % 12 + (12 if ampm.upper() == 'PM' else 0):02d}:{int(minute):02d}"
    if sec.child_window(auto_id="PART_TimeText", control_type="Edit").window_text() != expected:
        send_keys("{ENTER}")


def exit_without_save(win):
        exit = win.child_window(auto_id="LeftBtn0", control_type="Button")
        exit.set_focus()
        exit.invoke()
        exitConf = win.child_window(auto_id="PART_NegativeButton", control_type="Button")
        exitConf.set_focus()
        exitConf.invoke()
        exitConfConf = win.child_window(auto_id="PART_AffirmativeButton", control_type="Button")
        exitConfConf.set_focus()
        exitConfConf.invoke()

def tab_into_view(win, ctrl, max_tabs=150):
    target = ctrl.element_info
    for _ in range(max_tabs):
        focused = UIAElementInfo(IUIA().iuia.GetFocusedElement())
        if focused == target:
            return
        win.type_keys("{TAB}")
    raise RuntimeError("Tab never reached the control")

def scroll_into_view(win, ctrl, max_scrolls=60):
    scroller = win.child_window(auto_id="WidgetScroller", control_type="Pane")
    view = scroller.rectangle()
    for _ in range(max_scrolls):
        r = ctrl.rectangle()
        if r.top >= view.top and r.bottom <= view.bottom:
            return
        scroller.wheel_mouse_input(wheel_dist=-2 if r.bottom > view.bottom else 2)
    raise RuntimeError("Couldn't scroll into view")

def add_photo(win, sid, file_path = r"C:\Users\ShubhiBhoora\OneDrive - Amidyne Solutions\Pictures\Screenshots\Screenshot 2026-12-07 101739.png", clear=True):
    # PoleBarcodePhoto
    chooseBtn = win.child_window(auto_id=sid).child_window(auto_id="ChooseBtn", control_type="Button")
    clearBtn = win.child_window(auto_id=sid).child_window(auto_id="ClearBtn", control_type="Button")

    if clear and clearBtn.exists(timeout=2):
        clearBtn.set_focus()
        clearBtn.invoke()

    if chooseBtn.exists(timeout=2):
        chooseBtn.set_focus()
        chooseBtn.invoke()
        choose_file(win, chooseBtn, file_path)