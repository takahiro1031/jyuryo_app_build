import traceback
try:
    import win32com.client
    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")
    drafts = ns.GetDefaultFolder(16)  # olFolderDrafts = 16
    items = drafts.Items
    print("Draft count:", items.Count)
    for i in range(1, min(items.Count, 200) + 1):
        it = items.Item(i)
        subj = getattr(it, "Subject", "")
        print(f"--- Draft {i}: {subj}")
        try:
            atts = it.Attachments
            if atts.Count:
                print("  Attachments:")
                for j in range(1, atts.Count + 1):
                    print("   -", atts.Item(j).FileName)
        except Exception:
            pass
except Exception:
    print("ERROR:")
    traceback.print_exc()
