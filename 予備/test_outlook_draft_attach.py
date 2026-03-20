@'
import traceback, glob
from pathlib import Path
try:
    import win32com.client
    win32com.client.gencache.EnsureDispatch("Outlook.Application")
except Exception:
    print("win32com import/EnsureDispatch failed")
    traceback.print_exc()
    raise
matches = glob.glob(r"C:\Users\lt916\Desktop\project_rootinput\output\☆*休日工事安全立会計画.xlsm")
print("matches:", matches)
if not matches:
    print("No saved copy found to attach. Abort.")
else:
    p = Path(matches[0])
    print("Attach path exists:", p.exists(), p)
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)
        mail.To = "masumi_ito@toyota-giken.jp"
        mail.CC = "hiroyuki_aritaki@toyota-tsusho.com;yasushi_ichikawa@toyota-tsusho.com;yasushi_anzai@toyota-tsusho.com;takayuki_kashihara@toyota-tsusho.com;fumie_suzukake@toyota-tsusho.com"
        mail.Subject = "Test draft (with attachment)"
        mail.Body = "Test body (with attachment)"
        if p.exists():
            mail.Attachments.Add(str(p))
            print("Attachment added.")
        else:
            print("Attachment file not found; skipping attachment.")
        mail.Save()
        print("OK: Draft with attachment saved.")
    except Exception:
        print("ERROR:")
        traceback.print_exc()
'@ | Out-File -FilePath "C:\Users\lt916\Desktop\project_rootinput\test_outlook_draft_attach.py" -Encoding utf8
