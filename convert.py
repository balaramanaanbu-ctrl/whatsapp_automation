"""
convert.py — Office to PDF converter using MS Office COM (Windows only).
Called from index.js via: python convert.py <input_path> <output_path>
"""
import sys
import os
import pythoncom
import comtypes.client

wdFormatPDF = 17
ppSaveAsPDF = 32

def convert(input_path: str, output_path: str) -> bool:
    input_path  = os.path.abspath(input_path)
    output_path = os.path.abspath(output_path)
    ext = os.path.splitext(input_path)[1].lower()

    pythoncom.CoInitialize()
    try:
        if ext in (".docx", ".doc"):
            word = comtypes.client.CreateObject("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(
                input_path, ReadOnly=True,
                AddToRecentFiles=False, Visible=False,
            )
            doc.SaveAs(output_path, FileFormat=wdFormatPDF)
            doc.Close(SaveChanges=0)
            if word.Documents.Count == 0:
                word.Quit()
            return True

        elif ext in (".pptx", ".ppt"):
            ppt  = comtypes.client.CreateObject("Powerpoint.Application")
            pres = ppt.Presentations.Open(input_path, WithWindow=False, ReadOnly=True)
            pres.SaveCopyAs(output_path, ppSaveAsPDF)
            pres.Close()
            if ppt.Presentations.Count == 0:
                ppt.Quit()
            return True

    except Exception as e:
        print(f"[ERROR] {e}", file=sys.stderr)
        return False
    finally:
        pythoncom.CoUninitialize()

    return False


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python convert.py <input> <output>", file=sys.stderr)
        sys.exit(1)

    ok = convert(sys.argv[1], sys.argv[2])
    if ok and os.path.exists(sys.argv[2]):
        print(f"[OK] Converted -> {sys.argv[2]}")
        sys.exit(0)
    else:
        print("[FAIL] Conversion failed.", file=sys.stderr)
        sys.exit(1)