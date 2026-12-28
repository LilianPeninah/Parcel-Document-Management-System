from pathlib import Path
import streamlit as st


def run_demo_if_enabled(
    process_worker,
    start_job,
    acquire_source_processing_lock,
    release_source_processing_lock,
    demo_source_folder,
    separate_batches_folder,
):
    """Automatically process fictional documents in demo mode."""

    try:
        demo_enabled = st.secrets.get("DEMO_MODE", False)
    except Exception:
        demo_enabled = False

    if str(demo_enabled).lower() != "true":
        return

    source_folder = Path(demo_source_folder)
    batches_folder = Path(separate_batches_folder)
    batch_name = "DEMO BATCH"
    destination_folder = batches_folder / batch_name

    if not source_folder.exists():
        st.error(f"Demo source folder not found: {source_folder}")
        return

    supported_extensions = {
        ".pdf", ".txt", ".csv", ".docx", ".doc",
        ".xlsx", ".xlsm", ".xls",
        ".png", ".jpg", ".jpeg", ".tif",
        ".tiff", ".bmp", ".webp",
    }

    all_files = sorted(
        [
            p for p in source_folder.rglob("*")
            if p.is_file()
            and p.suffix.lower() in supported_extensions
            and not p.name.startswith("~$")
        ],
        key=lambda p: str(p).lower()
    )

    pdf_files = [p for p in all_files if p.suffix.lower() == ".pdf"]
    non_pdf_files = [p for p in all_files if p.suffix.lower() != ".pdf"]

    if not all_files:
        st.warning("No demo documents found.")
        return

    completion_marker = destination_folder / ".demo_processing_complete"

    if completion_marker.exists():
        return

    if destination_folder.exists() and any(destination_folder.iterdir()):
        st.warning(
            "DEMO BATCH already contains files. "
            "Automatic processing was skipped to prevent duplication."
        )
        return

    if not acquire_source_processing_lock():
        return

    try:
        def demo_worker(reg, *args):
            result = process_worker(reg, *args)

            destination_folder.mkdir(parents=True, exist_ok=True)
            completion_marker.write_text(
                "Demo processing completed.",
                encoding="utf-8"
            )

            return result

        started = start_job(
            "process",
            "Processing fictional demo documents",
            demo_worker,
            pdf_files,
            non_pdf_files,
            destination_folder,
            batch_name,
            len(all_files),
            0,
        )

        if not started:
            release_source_processing_lock()
            st.info("Another processing job is already running.")

    except Exception:
        release_source_processing_lock()
        raise