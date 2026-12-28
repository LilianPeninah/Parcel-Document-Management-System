import re
from pdf_processor import read_pdf_document, read_total_amount

FILES = [
    r"C:\path\to\BL-ADF-882539.pdf",
    r"C:\path\to\BL-UBP-575706.pdf",
    r"C:\path\to\BL-UBP-576136.pdf",
]

for p in FILES:
    d = read_pdf_document(p)
    print("\n" + p)
    print("  image_based:", d["image_based"], "| reads:", len(d["variants"]))
    for i, v in enumerate(d["variants"]):
        for line in v.splitlines():
            if re.search(r"total|\d[\d,\s]*\.\s?\d\d", line, re.I):
                print(f"  [{i}] {line!r}")
    print("  crop labelled:", (d["crop_amounts"] or {}).get("labelled"))
    print("  RESULT:", read_total_amount(d["variants"], "Invoice", d["crop_amounts"]))