from __future__ import annotations
import json,os,sys
from pathlib import Path

APP_NAME="SAP Excel JS Converter"
ROOT=Path(os.environ.get("LOCALAPPDATA",str(Path.home()))) / "SAPExcelJSConverter"
CONFIG=ROOT / "settings.json"

def defaults():
    profiles=[("History.js","*MB51*.xlsx"),("PO.js","*ME2*.xlsx"),("GR.js","*MB51*.xlsx"),("Request.js","*Request*.xlsx"),("Database","*Database*.xlsx"),("LX02.js","*LX02*.xlsx"),("Amount.js","*Amount*.xlsx")]
    return {"version":1,"theme":"dark","launch_hidden":False,"start_with_windows":False,"auto_convert":False,"poll_seconds":5,"jobs":[{"id":i+1,"enabled":True,"profile":p,"folder":"","pattern":pat,"output":"","sheet":"","header_row":1,"strict":True,"keep_numbers":False,"variable":"window.stockData" if p=="data.js" else "window.data","amount_number_column":""} for i,(p,pat) in enumerate(profiles)]}

def load():
    if not CONFIG.exists():return defaults()
    try:
        doc=json.loads(CONFIG.read_text(encoding="utf-8"))
        if not isinstance(doc,dict) or not isinstance(doc.get("jobs"),list):raise ValueError("bad config")
        base=defaults();base.update(doc)
        return base
    except Exception:
        return defaults()

def save(config):
    ROOT.mkdir(parents=True,exist_ok=True)
    tmp=CONFIG.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(config,ensure_ascii=False,indent=2),encoding="utf-8")
    os.replace(tmp,CONFIG)

def set_autostart(on):
    if sys.platform != "win32":return False
    import winreg
    path=r"Software\Microsoft\Windows\CurrentVersion\Run"
    command='"'+sys.executable+'"'
    if not getattr(sys,"frozen",False):
        # Avoid a console window when started by Windows Run.
        pythonw=Path(sys.executable).with_name("pythonw.exe")
        if pythonw.exists():command='"'+str(pythonw)+'"'
        entry=str(Path(__file__).resolve().parent / "main.py")
        command+=' "'+entry+'" --minimized'
    else: command+=' --minimized'
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER,path,0,winreg.KEY_SET_VALUE) as key:
        if on:winreg.SetValueEx(key,APP_NAME,0,winreg.REG_SZ,command)
        else:
            try:winreg.DeleteValue(key,APP_NAME)
            except FileNotFoundError:pass
    return True
