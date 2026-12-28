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
    """Automatically process fictional documents in public demo mode."""

    # Check the Streamlit Cloud secret.
    try:
        demo_enabled = st.secrets.get("DEMO_MODE", False)
    except Exception:
        demo_enabled = False

    if not demo_enabled:
        return

    source_folder = Path(demo_source_folder)
    batches_folder = Path(separate_batches_folder)
    batch_name = "DEMO BATCH"
    destination_folder = batches_folder / batch_name

    # Confirm that the committed demo source files exist.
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
        (
            path for path in source_folder.rglob("*")
            if path.is_file()
            and path.suffix.lower() in supported_extensions
            and not path.name.startswith("~$")
        ),
        key=lambda path: str(path).lower()
    )

    pdf_files = [
        path for path in all_files
        if path.suffix.lower() == ".pdf"
    ]

    non_pdf_files = [
        path for path in all_files
        if path.suffix.lower() != ".pdf"
    ]

    if not all_files:
        st.warning("No supported fictional demo documents were found.")
        return

    # Do not process the demo again after successful completion.
    completion_marker = destination_folder / ".demo_processing_complete"

    if completion_marker.exists():
        st.info("The fictional demo documents have already been processed.")
        return

    # Avoid automatically adding files to an existing, unfinished batch.
    if destination_folder.exists() and any(destination_folder.iterdir()):
        st.warning(
            "The DEMO BATCH folder already contains files, "
            "but has no completion marker. Automatic processing was skipped "
            "to avoid duplicating documents."
        )
        return

    # Acquire the same processing lock used by the normal application.
    if not acquire_source_processing_lock():
        return

    try:
        def demo_worker(reg, *args):
            result = process_worker(reg, *args)

            destination_folder.mkdir(parents=True, exist_ok=True)
            completion_marker.write_text(
                "Demo processing completed successfully.",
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
