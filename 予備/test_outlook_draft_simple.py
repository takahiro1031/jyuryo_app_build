import traceback
try:
    import win32com.client
    win32com.client.gencache.EnsureDispatch('Outlook.Application')
    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)
    mail.To = "masumi_ito@toyota-giken.jp"
    mail.Subject = "Test draft (no attachment)"
    mail.Body = "Test body. Save draft test."
    mail.Save()
    print("OK: Draft saved (no attachment).")
except Exception:
    print("ERROR:")
    traceback.print_exc()
