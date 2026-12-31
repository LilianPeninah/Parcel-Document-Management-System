# Parcel Document Management System
A Python-based document processing and management application designed to automate the extraction, identification, classification, verification and organization of parcel-related documents.
## 1. Project Overview
The Parcel Document Management System simplifies the management of parcel documents by reducing manual document handling and improving the organization of digital records.

The application processes PDF and supported non-PDF documents, extracts relevant information, identifies document types and organizes processed files into structured folders.

It also provides document viewing, batch management, duplicate handling and processing verification.

The system is built using Python and Streamlit, with document-processing and OCR technologies.
## 2. Problem Statement
Managing large collections of parcel-related documents manually can be time-consuming and difficult to maintain.

Documents may be stored in different folders, contain inconsistent information, or have duplicate and damaged copies.

This system addresses these challenges by providing a centralized workflow for processing, identifying, organizing and reviewing documents.
## 3. Key Features
- Automated document processing: Processes documents from selected source folders.
- PDF processing: Reads and processes PDF documents.
- OCR text extraction: Extracts text from scanned documents and image-based files.
- Document identification: Identifies relevant document information.
- Document classification: Organizes documents according to their identified categories.
- Batch management: Stores processed documents in separate batches.
- Master document management: Allows selected batches to be combined into master collections.
- Duplicate handling: Detects duplicate destination copies using document identification and amount verification rules.
- Corrupted document handling: Separates damaged, unreadable or unsupported documents for review.
- Document viewer: Allows users to open and inspect PDF documents within the application.
- Processing verification: Records processing results, skipped files and errors.
- Caching: Uses a local SQLite database to support document-reading cache operations.
## 4. How the System Works
The application follows a structured document-processing workflow.
Step 1: Select a Source Folder
The user provides a folder containing parcel-related documents.

The application scans the folder and its subfolders to identify supported files.
Step 2: Discover Documents
The system identifies supported document formats, including:
- PDF
- TXT
- CSV
- DOC and DOCX
- XLS and XLSX
- PNG and JPG
- TIFF and other supported image formats
Step 3: Extract Document Information
The application reads PDF documents and extracts text.

For scanned documents and images, OCR technology is used to recognize text.
Step 4: Identify Documents
Extracted information is analyzed to identify document details and determine the document type.
Step 5: Classify Documents
Identified documents are classified into the appropriate document categories.
Step 6: Organize Documents
The system organizes processed documents into structured folders and separate batches.

Documents requiring further review or that cannot be processed successfully are handled separately.
Step 7: Detect Duplicates
The application applies duplicate-checking rules to avoid unnecessary duplicate destination copies.

A matching parcel identifier alone is not sufficient to establish that two documents are duplicates. Relevant document details and amounts are also considered.
Step 8: Verify Results
The application records processing information, including copied documents, skipped files, errors and verification results.
Step 9: Review Documents
Users can open stored batches, inspect organized documents and view PDFs through the application.
## 5. System Folder Structure
The application uses a structured directory arrangement.
PARCEL_DOCUMENT_SYSTEM/
│
├── MASTERS/
│   └── Master document collections

│
├── SEPARATE BATCHES/

│   ├── DEMO BATCH/
│   ├── east/
│   ├── north/
│   ├── west/
│   └── south/
│
├── CORRUPTED FILES/
│
└── read_cache.sqlite

Demo source documents are maintained separately:
parcel_demo_data/
│
├── DEMO_SOURCE/
│
└── south/
    └── 12/
        ├── demo_00013.pdf
        ├── demo_00014.pdf
        └── demo_00015.pdf
## 6. Technologies Used
Technology	Purpose
Python	Main programming language
Streamlit	Interactive web application
Pandas	Data manipulation and analysis, where used
PyMuPDF	PDF reading and text extraction
pdfplumber	PDF text and layout extraction
Tesseract OCR	Optical character recognition
pytesseract	Python interface for Tesseract
Pillow (PIL)	Image processing
SQLite	Local processing cache
Git	Version control
GitHub	Source code and project version management
Streamlit Community Cloud	Web application deployment
## 7. Python Packages and Libraries
The project uses the following Python packages and libraries:
Package	Function
streamlit	Builds the application interface
pymupdf	Reads and processes PDF files
pdfplumber	Extracts PDF text and information
pytesseract	Connects Python to OCR
Pillow	Opens and processes images
pandas	Supports structured data operations, where used
External Software
Tesseract OCR

Tesseract is an external OCR engine used alongside pytesseract to recognize text in scanned documents and images. It must be installed and configured in the environment where OCR processing takes place.
Additional Python Modules
The application also uses Python standard libraries, including:
- pathlib – file and directory management.
- re – text pattern matching.
- sqlite3 – SQLite database operations.
- shutil – file and folder operations.
- threading – background processing support.
## 8. Installation and Setup
Requirements
- Python 3.10 or a compatible version.
- Git.
- A supported operating system.
- Tesseract OCR installed where OCR functionality is required.
Clone the Repository
git clone https://github.com/LilianPeninah/Parcel-Document-Management-System.git
Navigate into the project:
cd Parcel-Document-Management-System
Create a Virtual Environment
python -m venv venv
Activate it on Windows:
venv\Scripts\activate
Install Dependencies
pip install -r requirements.txt
Run the Application
streamlit run app.py
The application will open in your browser.
## 9. Deployment
The project source code is maintained on GitHub and the web application is deployed using Streamlit Community Cloud.

Repository:

https://github.com/LilianPeninah/Parcel-Document-Management-System

Live Application:

https://parcel-document-management.streamlit.app/

Demo documents are maintained in the repository to support demonstration and testing.

Deployment note: Streamlit Cloud runs in a remote environment. It cannot directly access folders on a user's local computer. Documents intended for cloud processing must be made available to the deployed application.
## 10. Project Objectives
The project aims to:
1. Reduce manual document organization.
2. Improve document identification and classification.
3. Support text extraction from digital and scanned documents.
4. Improve duplicate document handling.
5. Provide organized storage through batches and master collections.
6. Improve document accessibility and verification.
7. Provide a practical web-based document management solution.
## 11. Future Improvements
Potential improvements include:
- Advanced document classification using machine learning.
- Improved OCR accuracy for low-quality scans.
- Advanced search by parcel number, plot number and document amount.
- User authentication and access control.
- Cloud-based document storage.
- Detailed processing analytics and reporting.
- Improved document audit trails.
## 12. Author
Project: Parcel Document Management System

Developer: Lilian Peninah

Field: Data Science and Analytics

Programming Language: Python

Application Framework: Streamlit

This project demonstrates the application of Python programming, document processing, OCR, data organization and web application development to a practical document management problem.
