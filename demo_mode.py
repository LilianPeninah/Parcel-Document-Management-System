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
    """Automatically process demo documents into separate batches."""

    try:
        demo_enabled = st.secrets.get("DEMO_MODE", False)
    except Exception:
        demo_enabled = False

    if str(demo_enabled).lower() != "true":
        return

    batches_folder = Path(separate_batches_folder)
    primary_source = Path(demo_source_folder)

    # Each source folder gets its own destination batch.
    sources = [
        (primary_source, "DEMO BATCH"),
        (primary_source.parent / "south", "south"),
    ]

    supported_extensions = {
        ".pdf", ".txt", ".csv", ".docx", ".doc",
        ".xlsx", ".xlsm", ".xls",
        ".png", ".jpg", ".jpeg", ".tif",
        ".tiff", ".bmp", ".webp",
    }

    # Start only one batch per app run.
    # A later rerun can start the next batch.
    for source_folder, batch_name in sources:

        destination_folder = batches_folder / batch_name
        completion_marker = (
            destination_folder / ".demo_processing_complete"
        )

        if not source_folder.exists():
            if batch_name == "DEMO BATCH":
                st.error(
                    f"Demo source folder not found: {source_folder}"
                )
            continue

        if completion_marker.exists():
            continue

        if destination_folder.exists() and any(
            destination_folder.iterdir()
        ):
            st.warning(
                f"{batch_name} already contains files. "
                "Automatic processing was skipped to prevent "
                "duplication."
            )
            continue

        all_files = sorted(
            [
                p for p in source_folder.rglob("*")
                if p.is_file()
                and p.suffix.lower() in supported_extensions
                and not p.name.startswith("~$")
            ],
            key=lambda p: str(p).lower()
        )

        if not all_files:
            if batch_name == "DEMO BATCH":
                st.warning("No demo documents found.")
            continue

        pdf_files = [
            p for p in all_files
            if p.suffix.lower() == ".pdf"
        ]

        non_pdf_files = [
            p for p in all_files
            if p.suffix.lower() != ".pdf"
        ]

        if not acquire_source_processing_lock():
            return

        try:

            def demo_worker(reg, *args):
                result = process_worker(reg, *args)

                destination_folder.mkdir(
                    parents=True,
                    exist_ok=True
                )

                completion_marker.write_text(
                    f"{batch_name} processing completed.",
                    encoding="utf-8"
                )

                return result

            started = start_job(
                "process",
                f"Processing {batch_name} documents",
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
                st.info(
                    "Another processing job is already running."
                )

            return

        except Exception:
            release_source_processing_lock()
            raise