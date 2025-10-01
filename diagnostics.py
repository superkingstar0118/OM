# save as diagnostics.py and run: python diagnostics.py
from pathlib import Path
import PyPDF2
import sys

root = Path("./project_folders")
if not root.exists():
    print("project_folders not found")
    sys.exit(1)

def check_pdf(p):
    try:
        if p.stat().st_size == 0:
            return ("ZERO_SIZE", 0, False)
        with open(p, "rb") as f:
            r = PyPDF2.PdfReader(f)
            enc = getattr(r, "is_encrypted", False)
            pages = len(r.pages) if not enc else 0
            return ("OK" if not enc else "ENCRYPTED", pages, enc)
    except Exception as e:
        return (f"ERROR: {e}", 0, False)

for folder in sorted(root.iterdir()):
    if not folder.is_dir(): continue
    print(f"\nFolder: {folder.name}")
    for file in sorted(folder.iterdir()):
        tag = file.suffix.lower()
        if tag == ".pdf":
            status, pages, enc = check_pdf(file)
            print(f"  {file.name:40} | {file.stat().st_size:8d} bytes | pages={pages:3} | {status}")
        else:
            print(f"  {file.name:40} | {file.suffix:8} | size={file.stat().st_size:8d} bytes")