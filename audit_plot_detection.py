from pathlib import Path
import re

from pdf_processor import (
    extract_pdf_text,
    detect_block_number,
    detect_plot_number,
    detect_block_plot_from_filename,
)

ROOT = Path(
    r"C:\Users\PC\ParcelWebsite\PARCEL_DOCUMENT_SYSTEM\SEPARATE BATCHES"
)

if not ROOT.exists():
    print(f"ERROR: Folder not found: {ROOT}")
    raise SystemExit(1)

pdf_files = list(ROOT.rglob("*.pdf"))
problems = []

print(f"\nPDFs found: {len(pdf_files)}\n")

for pdf in pdf_files:
    try:
        text = extract_pdf_text(str(pdf))
        block = detect_block_number(text)
        plot = detect_plot_number(text)

        filename_result = detect_block_plot_from_filename(str(pdf))
        if not filename_result:
            filename_result = (None, None)

        fallback_block, fallback_plot = filename_result
        block = block or fallback_block
        plot = plot or fallback_plot

        parcel_matches = re.findall(
            r"(?i)(?:parcel\s*(?:number|no\.?)|parcel)\s*[:#-]?\s*"
            r"([A-Z0-9]+)\s*[/\\-]\s*([A-Z0-9]+)",
            text,
        )

        parcel_text = ", ".join(
            f"{a}/{b}" for a, b in parcel_matches
        )

        suspicious = not block or not plot

        if str(block) == str(plot) and parcel_matches:
            if any(a != b for a, b in parcel_matches):
                suspicious = True

        if suspicious:
            problems.append(
                f"{pdf} | Block={block} | Plot={plot} | "
                f"Parcel={parcel_text or 'not detected'} | "
                f"Text length={len(text)}"
            )

        print(
            f"{'CHECK' if suspicious else 'OK'} | "
            f"Block={block} | Plot={plot} | "
            f"Parcel={parcel_text or 'not detected'} | {pdf.name}"
        )

    except Exception as exc:
        problems.append(f"{pdf} | ERROR: {exc}")
        print(f"ERROR | {pdf.name} | {exc}")

report = Path("plot_detection_problems.txt")
report.write_text(
    "\n".join(problems) if problems else "No obvious missing detections found.",
    encoding="utf-8",
)

print(f"\nTotal PDFs: {len(pdf_files)}")
print(f"PDFs needing review: {len(problems)}")
print(f"Report saved to: {report.resolve()}")
