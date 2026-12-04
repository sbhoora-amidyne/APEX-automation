from pywinauto import Application
app = Application(backend="uia").start(r"C:\Users\ShubhiBhoora\Downloads\apexapp_64Setup (1).exe")
win = app.connect(title_re=".*APEX.*").window(title_re=".*APEX.*")
win.print_control_identifiers()   # shows what buttons/fields it can see