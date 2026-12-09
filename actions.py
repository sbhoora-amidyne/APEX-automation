from pywinauto import Application, Desktop
from pywinauto.uia_defines import IUIA
from pywinauto.uia_element_info import UIAElementInfo
import time
from pathlib import Path

# win.print_control_identifiers()

USERNAME = "sbhoora@amidyne.com"
PASSWORD = "Prakhar.28"
INSTALLER = r"C:\Users\ShubhiBhoora\Downloads\apexapp_64Setup (1).exe"


def load(INSTALLER, title):
    Application(backend="uia").start(INSTALLER)

    win = Desktop(backend="uia").window(title=title)
    win.wait("visible enabled ready", timeout=60)
    win.set_focus()

    return win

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
    login(win, USERNAME, PASSWORD)
    progressBarWait(win, timeout=60)
    return win

def progressBarWait(win, timeout=60):
    progress_bar = win.child_window(control_type="ProgressBar").wait("visible enabled", timeout=timeout)
    while True:
        if not progress_bar.is_visible() or not progress_bar.is_enabled():
            break
        time.sleep(1)

def tab_to(win, title, max_tabs=30):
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
