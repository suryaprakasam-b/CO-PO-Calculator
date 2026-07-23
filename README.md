# CO-PO Attainment Calculator

[![Python](https://img.shields.io/badge/Python-3.10+-3776AB?style=flat-square&logo=python&logoColor=white)](https://python.org)
[![Flask](https://img.shields.io/badge/Flask-3.1.0-000000?style=flat-square&logo=flask&logoColor=white)](https://flask.palletsprojects.com)
[![License: MIT](https://img.shields.io/badge/License-MIT-green?style=flat-square)](LICENSE)
[![Status](https://img.shields.io/badge/Status-Active-brightgreen?style=flat-square)]()

A Flask web application that automates **Course Outcome (CO)** and **Program Outcome (PO)** attainment calculations for engineering colleges following the **21-regulation curriculum**. It processes question paper PDFs and Teaching Learning Plans (TLPs) to generate accreditation-ready Excel reports for **NBA / OBE** compliance.

---

## Table of Contents

- [Problem Statement](#problem-statement)
- [Features](#features)
- [System Architecture](#system-architecture)
- [Engineering Decisions](#engineering-decisions)
- [Workflow](#workflow)
- [Folder Structure](#folder-structure)
- [Installation](#installation)
- [Usage](#usage)
- [Future Improvements](#future-improvements)
- [Contributing](#contributing)
- [License](#license)

---

## Problem Statement

Engineering colleges accredited under **NBA (National Board of Accreditation)** must demonstrate that their courses achieve defined **Course Outcomes (COs)** and map to **Program Outcomes (POs)**. This process — called OBE (Outcome-Based Education) — requires faculty to:

1. Extract question-wise CO mappings from each question paper (CT1, CT2, CT3)
2. Record student marks per question
3. Calculate how well each CO was attained by students
4. Map CO attainment to PO attainment using a predefined correlation matrix
5. Produce formatted Excel reports for accreditation committees

**Doing this manually takes hours per course, per semester. With 20+ courses per department, this is a significant operational burden.**

This tool automates the entire pipeline — from PDF ingestion to formatted Excel output — reducing the effort from hours to seconds.

---

## Features

- **Automatic PDF parsing** — Extracts question numbers, marks, and CO tags from CT question paper PDFs using regex-based pattern recognition
- **Multi-paper support** — Processes up to three Cycle Tests (CT1, CT2, CT3) in a single run
- **Choice question handling** — Automatically identifies and labels question choice variants (e.g., Q5A / Q5B)
- **TLP-driven PO mapping** — Reads the Teaching Learning Plan PDF to compute CO-to-PO correlation and final attainment
- **Excel report generation** — Produces formatted, color-coded, print-ready `.xlsx` files using an institutional template
- **In-browser file management** — Upload, process, and download reports through a clean web interface without installing any desktop software
- **Dual workflow** — Supports both CT template generation (step 1) and full CO-PO attainment calculation (step 2) as separate operations

---

## System Architecture

### Architecture Diagram

```mermaid
graph TD
    A[Browser — User Interface] -->|HTTP POST multipart/form-data| B[Flask Application Server]

    B --> C{Route Dispatcher}

    C -->|/upload1 — CT Papers| D[CT PDF Parser]
    C -->|/upload2 — TLP + Excel| E[TLP Processor]

    D --> F[pdfplumber — Text Extraction]
    F --> G[Regex Engine — Question/Mark/CO Parsing]
    G --> H[CO Grouping Builder]
    H --> I[Excel Template Engine — OpenPyXL]
    I --> J[CT Attainment Workbook .xlsx]

    E --> K[TLP PDF Parser]
    K --> L[CO Split Input Handler]
    L --> M[Pandas — Data Processing]
    M --> N[PO Correlation Engine]
    N --> O[OpenPyXL — Multi-sheet Workbook]
    O --> P[CO-PO Attainment Report .xlsx]

    J --> Q[Download — /download/:filename]
    P --> Q
```

### Folder Structure

```
CO-PO-Calculator/
│
├── COAutomation.py          # Main Flask application — CT paper routes and Excel generation
├── FINALTEST.py             # Blueprint — TLP processing and PO attainment calculation
├── requirements.txt         # Python dependencies (pinned versions)
├── .gitignore               # Excludes uploads, downloads, logs, venv
│
├── template/
│   └── template.xlsx        # Institutional Excel template (base workbook for output)
│
├── templates/
│   └── index.html           # Single-page frontend interface (Jinja2 template)
│
├── static/
│   ├── css/
│   │   └── style.css        # Frontend styles
│   ├── js/
│   │   └── scripts.js       # File upload logic, fetch API, download handler
│   └── images/
│       ├── logo.png          # Institutional logo (header)
│       └── SYNC.png          # UI asset
│
├── uploads/                 # Temporary storage for uploaded PDFs (git-ignored)
└── download/                # Generated Excel output files (git-ignored)
```

---

## Engineering Decisions

### Why Flask?

Flask was chosen over Django or FastAPI because:
- The application has a **minimal surface area** — two primary routes (`/upload1`, `/upload2`) and a download endpoint. Django's ORM, admin panel, and full framework overhead are unnecessary.
- Flask's **blueprint system** allowed clean separation of the CT processing logic (`COAutomation.py`) from the TLP/PO logic (`FINALTEST.py`) without enforcing a rigid project structure.
- Flask's **lightweight request context** pairs well with file streaming (`send_file`) and in-memory binary operations (`BytesIO`), which are central to this application.

### Why pdfplumber over PyPDF2 or PyMuPDF?

pdfplumber was selected because:
- It preserves **whitespace and column alignment** during text extraction, which is essential for parsing structured question paper formats where CO numbers appear at fixed positions within a line.
- It handles **scanned-style PDFs** more reliably than PyPDF2 for the specific format used by the institution.
- The `page.extract_text()` API is simpler and more consistent than lower-level alternatives for this use case.

### Why Pandas?

Pandas is used in the TLP processing pipeline (`FINALTEST.py`) because:
- TLP data is inherently **tabular** — CO weights, student performance, and PO correlation matrices map naturally to DataFrames.
- Pandas provides vectorized operations for **attainment percentage calculations**, eliminating the need for explicit nested loops over student records.
- Integration with `openpyxl` via `pd.ExcelWriter` simplifies writing computed DataFrames directly into named sheets.

### Why OpenPyXL?

OpenPyXL was chosen over `xlsxwriter` or `xlwt` because:
- The output requires **reading an existing template workbook** and populating it with computed values — OpenPyXL is the only major library that supports both reading and writing `.xlsx` files.
- The generated reports require **cell-level formatting** (borders, fill colors, merged cells, font styles) that match institutional standards. OpenPyXL exposes the full Excel object model for this.
- It supports **formula embedding**, which is used in the CT attainment sheet for automatic totaling.

### Why Vanilla JavaScript (no framework)?

The frontend is intentionally kept in vanilla JS because:
- The UI is a **single-page form** with two file upload sections and two download triggers. The complexity does not justify a React or Vue dependency.
- Keeping the frontend dependency-free reduces **deployment surface** — the application can run without a build step, npm, or node.js installed.
- The `fetch` API with `FormData` provides everything needed for async file uploads with progress feedback.

---

## Workflow

```
Step 1 — CT Template Generation
────────────────────────────────
  Upload CT Question Papers (PDF)
          │
          ▼
  pdfplumber extracts text page-by-page
          │
          ▼
  Regex identifies question numbers, max marks, and CO tags
  (Pattern: line ending with "<mark> <CO> <L1> <L2>")
          │
          ▼
  Choice questions (Q5A/Q5B) are resolved automatically
          │
          ▼
  CO grouping map is built: { CO1: [q0, q2], CO2: [q1, q3], ... }
          │
          ▼
  Institutional Excel template is loaded (template/template.xlsx)
  Six structured row-groups are written: headers, CO labels,
  question numbers, marks, formula rows, summary rows
          │
          ▼
  Formatted workbook saved to /download/ and returned to browser


Step 2 — CO-PO Attainment Calculation
───────────────────────────────────────
  Upload: Filled CT Excel Sheet + TLP PDF + CO Split percentages
          │
          ▼
  TLP PDF parsed → CO-to-PO correlation matrix extracted
          │
          ▼
  CO splits (CO1–CO6 weights) applied to student performance data
          │
          ▼
  Pandas computes attainment percentages per CO
          │
          ▼
  PO attainment calculated using CO-PO correlation matrix
          │
          ▼
  Two-sheet workbook generated:
    Sheet 1: CO Attainment Summary
    Sheet 2: PO Attainment Summary
          │
          ▼
  Report downloaded as accreditation-ready .xlsx
```

---

## Installation

### Prerequisites

- Python 3.10 or higher
- pip

### Steps

```bash
# 1. Clone the repository
git clone https://github.com/suryaprakasam-b/CO-PO-Calculator.git
cd CO-PO-Calculator

# 2. Create and activate a virtual environment
python -m venv venv

# Windows
venv\Scripts\activate

# macOS / Linux
source venv/bin/activate

# 3. Install dependencies
pip install -r requirements.txt

# 4. Run the application
python COAutomation.py
```

The application will be available at `http://127.0.0.1:5000`.

---

## Usage

### CT Template Generation (Step 1)

1. Open the application in your browser
2. Under **CT Question Paper Template Generator**, click **Select PDFs**
3. Upload 1–3 CT question paper PDFs
4. Click **Generate Excel for CT**
5. Download the generated `.xlsx` template
6. Fill in student marks in the downloaded template

### CO-PO Attainment Calculation (Step 2)

1. Under **CO-PO Allocation Calculator**, upload:
   - The filled CT Excel sheet (from Step 1)
   - The TLP PDF for the subject
2. Enter the CO split percentages (CO1 through CO6 must total 100)
3. Click **Generate Excel with TLP**
4. Download the attainment report

### Input File Requirements

| File | Format | Notes |
|------|--------|-------|
| CT Question Papers | `.pdf` | Must contain Part A/B structure with CO tags |
| TLP | `.pdf` | Must follow the standard institutional TLP format |
| Filled CT Excel | `.xlsx` | Generated by Step 1 of this tool |

---

## Future Improvements

- [ ] **Authentication** — Role-based access for faculty and HOD with session management
- [ ] **Database integration** — PostgreSQL backend to persist course data and historical attainment records across semesters
- [ ] **Batch processing** — Process all courses in a department simultaneously via a ZIP upload
- [ ] **Dashboard** — Visual charts (attainment trends, CO-PO heatmaps) using Chart.js or Plotly
- [ ] **REST API** — Expose core computation logic as a JSON API for integration with college ERP systems
- [ ] **Docker support** — Containerize the application for consistent deployment across environments
- [ ] **Custom CO count** — Currently fixed at 6 COs; make configurable per course

---

## Contributing

Contributions are welcome. Please follow this process:

1. Fork the repository
2. Create a feature branch: `git checkout -b feature/your-feature-name`
3. Commit your changes with descriptive messages: `git commit -m "feat: add batch processing for department-wide CO calculation"`
4. Push to your branch: `git push origin feature/your-feature-name`
5. Open a Pull Request with a description of the change and its purpose

Please ensure your code follows the existing style and that any new routes are documented.

---

## License

This project is licensed under the MIT License. See [LICENSE](LICENSE) for details.

---

## Author

**Suryaprakasam B**  
[github.com/suryaprakasam-b](https://github.com/suryaprakasam-b)  
[your.email@example.com](mailto:your.email@example.com)
