#!/usr/bin/env python3
"""
Patient Comparison FastAPI Application
======================================
Compare patient records between:
- Doctor Excel/CSV files
- Clinic Excel/CSV files
- PDF reports

Supports:
- Excel vs Excel (Doctor vs Clinic)
- Excel vs PDF (Doctor vs PDFs)
"""

from fastapi import FastAPI, File, UploadFile, HTTPException, BackgroundTasks
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from fastapi.middleware.cors import CORSMiddleware
import os
import shutil
import fitz  # PyMuPDF
import pandas as pd
import re
from pathlib import Path
from typing import List, Dict, Any, Set, Tuple, Optional
from datetime import datetime
import logging
from enum import Enum

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Configuration
UPLOAD_DIR = Path("uploaded_files")
PDF_DIR = UPLOAD_DIR / "pdfs"
DOCTOR_EXCEL_DIR = UPLOAD_DIR / "doctor_excel"
CLINIC_EXCEL_DIR = UPLOAD_DIR / "clinic_excel"
STATIC_DIR = Path("static")

# Create directories
for directory in [UPLOAD_DIR, PDF_DIR, DOCTOR_EXCEL_DIR, CLINIC_EXCEL_DIR, STATIC_DIR]:
    directory.mkdir(exist_ok=True, parents=True)


class ComparisonMode(str, Enum):
    """Comparison modes (can be extended later)"""
    FULL_COMPARISON = "full_comparison"


# Global application state
app_state = {
    "processing": False,
    "results": None,
    "logs": [],
    "stats": {
        "pdf_patients": 0,
        "doctor_excel_records": 0,
        "clinic_excel_records": 0,
        "missing_in_clinic": 0,
        "missing_in_pdf": 0,
        "found_in_both": 0,
    },
    "uploaded_pdfs": [],
    "uploaded_doctor_excel": [],
    "uploaded_clinic_excel": [],
    "comparison_mode": ComparisonMode.FULL_COMPARISON,
}

# Initialize FastAPI
app = FastAPI(
    title="Patient Comparison Tool",
    description="Compare patient records from PDFs and Excel/CSV files",
    version="3.0.1",
)

# CORS middleware
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Mount static files
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

# ========================================================================
# Helper Functions
# ========================================================================


def add_log(message: str, level: str = "INFO"):
    """Add timestamped log message"""
    timestamp = datetime.now().strftime("%H:%M:%S")
    log_entry = f"[{timestamp}] {level}: {message}"
    app_state["logs"].append(log_entry)
    if level == "ERROR":
        logger.error(message)
    elif level == "WARNING":
        logger.warning(message)
    else:
        logger.info(message)


def normalize_name(name: Any) -> Tuple[str, str, str]:
    """
    Normalize patient names for comparison
    Returns: (normal_order, reversed_order, original_cleaned)
    """
    if pd.isna(name) or not name:
        return ("", "", "")

    name_str = str(name).strip().upper()
    # Remove extra whitespace
    name_str = " ".join(name_str.split())
    # Remove special characters but keep spaces and commas
    name_str = re.sub(r"[^\w\s,]", "", name_str)

    # Handle "LASTNAME, FIRSTNAME" format
    if "," in name_str:
        parts = name_str.split(",", 1)
        if len(parts) == 2:
            lastname = parts[0].strip()
            firstname = parts[1].strip()
            return (f"{firstname} {lastname}", f"{lastname} {firstname}", name_str)

    return (name_str, name_str, name_str)


def fuzzy_match_name(name1: str, name2: str, threshold: float = 0.85) -> bool:
    """
    Simple fuzzy matching based on word overlap (Jaccard similarity)
    """
    if not name1 or not name2:
        return False

    words1 = set(name1.upper().split())
    words2 = set(name2.upper().split())

    if not words1 or not words2:
        return False

    intersection = len(words1.intersection(words2))
    union = len(words1.union(words2))
    similarity = intersection / union if union > 0 else 0
    return similarity >= threshold


def looks_like_patient_name(text: str) -> bool:
    """Check if text looks like a patient name from PDF text"""
    if not text or len(text) < 5:
        return False

    excluded_terms = [
        "HUAIRA PEÑA AUGUSTO JONATHAN",
        "LIQUIDACIÓN",
        "SERVICIOS",
        "MÉDICOS",
        "BONIFICACIÓN",
        "PRODUCCIÓN",
        "REGULARIZADO",
        "ATENCIÓN",
        "AMBULATORIA",
        "EMERGENCIA",
        "HOSPITALARIA",
        "PÁGINA",
        "CONDICIÓN",
        "TIPO",
        "REGISTRO",
        "SUB TOTAL",
        "TOTAL GENERAL",
        "COMPAÑIA",
        "SUCURSAL",
        "FACTURA",
        "RUC:",
        "FECHA",
        "HORA",
        "USUARIO",
        "MÉDICO",
        "ESPECIALIDAD",
        "RADIOLOGIA",
        "TOMOGRAFIA",
        "RESONANCIA",
        "ECOGRAFIA",
        "MAMOGRAFÍA",
        "CONCEPTO",
        "PART.",
        "IMPORTE",
        "VALOR",
        "IGV",
        "RENTA",
        "PLANILLA",
        "GIRAR",
        "DIRECCIÓN",
        "WWW.",
        "SANNA",
        "CLÍNICA",
        "ADMINISTRACION",
        "CANT.",
        "N°",
    ]

    text_upper = text.upper()
    for term in excluded_terms:
        if term in text_upper:
            return False

    if re.match(r"^\d{3,}", text):  # lots of numbers
        return False
    if re.match(r"^\d{1,2}/\d{2}/\d{4}", text):  # date
        return False

    letter_ratio = sum(c.isalpha() or c.isspace() for c in text) / len(text)
    if letter_ratio < 0.7:
        return False

    if len(text.split()) < 2:
        return False

    return True


# ========================================================================
# Extract from PDFs
# ========================================================================


def extract_patients_from_pdfs() -> Set[str]:
    """Extract patient names from uploaded PDFs"""
    add_log("Extracting patients from PDFs...")

    pdf_files = list(PDF_DIR.glob("*.pdf"))
    add_log(f"Found {len(pdf_files)} PDF files")

    pdf_patients: Set[str] = set()
    valid_status_words = {
        "TERMINADO",
        "ATENDIDO",
        "PENDIENTE",
        "EN PROCESO",
        "ANULADO",
        "PROCESADO",
    }

    for idx, pdf_file in enumerate(pdf_files, 1):
        add_log(f"  [{idx}/{len(pdf_files)}] Processing: {pdf_file.name}")

        try:
            doc = fitz.open(str(pdf_file))
            file_count = 0

            for page in doc:
                text = page.get_text("text")
                lines = text.split("\n")

                for i, line in enumerate(lines):
                    if re.match(r"^\d{1,2}/\d{2}/\d{4}$", line.strip()):
                        if i + 3 < len(lines):
                            order_line = lines[i + 1].strip()
                            status_line = lines[i + 2].strip()
                            name_line = lines[i + 3].strip()

                            if (
                                order_line.startswith("000")
                                and status_line in valid_status_words
                                and looks_like_patient_name(name_line)
                            ):
                                normalized = normalize_name(name_line)
                                for variant in normalized:
                                    if variant:
                                        pdf_patients.add(variant)
                                file_count += 1

            doc.close()
            add_log(f"      -> Found {file_count} patient entries")

        except Exception as e:
            add_log(f"      Error: {str(e)}", "ERROR")

    app_state["stats"]["pdf_patients"] = len(pdf_patients)
    add_log(f"Total UNIQUE patient names from PDFs: {len(pdf_patients)}")

    return pdf_patients


# ========================================================================
# Extract from Excel / CSV
# ========================================================================


def extract_patients_from_excel(file_path: Path, source_type: str = "Excel") -> List[Dict]:
    """Extract patient names from uploaded Excel or CSV file."""
    add_log(f"Extracting patients from {source_type} file: {file_path.name}")

    patients: List[Dict] = []

    try:
        if file_path.suffix.lower() in [".xls", ".xlsx"]:
            df = pd.read_excel(str(file_path))
        elif file_path.suffix.lower() == ".csv":
            df = pd.read_csv(str(file_path))
        else:
            add_log(f"Unsupported file format: {file_path.suffix}", "WARNING")
            return []

        name_col = None
        id_col = None

        for col in df.columns:
            col_lower = str(col).lower()
            if "nombre" in col_lower or "patient" in col_lower or "name" in col_lower:
                name_col = col
            if "id" in col_lower and "paciente" in col_lower:
                id_col = col

        if not name_col:
            add_log(f"Warning: No patient name column found in {file_path.name}", "WARNING")
            return []

        add_log(f"Using column '{name_col}' for patient names")
        if id_col:
            add_log(f"Using column '{id_col}' for patient IDs")

        file_count = 0
        for idx, row in df.iterrows():
            patient_name = row[name_col]
            patient_id = row[id_col] if id_col else f"ROW_{idx+1}"

            if pd.notna(patient_name) and str(patient_name).strip():
                normalized_variants = normalize_name(patient_name)
                patients.append(
                    {
                        "original_name": str(patient_name).strip(),
                        "normalized_variants": normalized_variants,
                        "patient_id": str(patient_id)
                        if pd.notna(patient_id)
                        else f"ROW_{idx+1}",
                        "source_file": file_path.name,
                        "row_number": idx + 2,  # Excel row index
                    }
                )
                file_count += 1

        add_log(f"Found {file_count} patient records in {file_path.name}")

    except Exception as e:
        add_log(f"Error reading {file_path.name}: {str(e)}", "ERROR")

    return patients


# ========================================================================
# Comparison Logic
# ========================================================================


def find_patient_match(
    patient: Dict, search_pool: List[Dict], use_fuzzy: bool = False
) -> Optional[Dict]:
    """Search for a patient in a pool of patients"""
    for variant in patient["normalized_variants"]:
        if not variant:
            continue

        for candidate in search_pool:
            for candidate_variant in candidate["normalized_variants"]:
                if not candidate_variant:
                    continue

                if variant == candidate_variant:
                    return candidate

                if use_fuzzy and fuzzy_match_name(variant, candidate_variant):
                    return candidate
    return None


def compare_excel_to_excel_and_pdf(
    doctor_patients: List[Dict],
    clinic_patients: List[Dict],
    pdf_patients: Set[str],
) -> Dict[str, List[Dict]]:
    """
    Compare doctor Excel against clinic Excel and PDFs.
    Returns categorized results.
    """
    add_log("Starting comparison process...")

    results: Dict[str, List[Dict]] = {
        "missing_in_clinic": [],
        "missing_in_pdf": [],
        "missing_in_both": [],
        "found_in_clinic_only": [],
        "found_in_pdf_only": [],
        "found_in_both": [],
    }

    for idx, doctor_patient in enumerate(doctor_patients, 1):
        if idx % 100 == 0:
            add_log(f"Processing patient {idx}/{len(doctor_patients)}")

        clinic_match = find_patient_match(doctor_patient, clinic_patients, use_fuzzy=True)
        found_in_clinic = clinic_match is not None

        found_in_pdf = False
        matched_pdf_name = None
        for variant in doctor_patient["normalized_variants"]:
            if variant and variant in pdf_patients:
                found_in_pdf = True
                matched_pdf_name = variant
                break

        record = {
            "Patient Name": doctor_patient["original_name"],
            "Patient ID": doctor_patient["patient_id"],
            "Source File": doctor_patient["source_file"],
            "Row Number": doctor_patient["row_number"],
            "Found in Clinic": "Yes" if found_in_clinic else "No",
            "Found in PDF": "Yes" if found_in_pdf else "No",
            "Clinic Match": clinic_match["original_name"] if clinic_match else "N/A",
            "Clinic File": clinic_match["source_file"] if clinic_match else "N/A",
            "PDF Match": matched_pdf_name if matched_pdf_name else "N/A",
            "Search Variants": " | ".join(
                v for v in doctor_patient["normalized_variants"] if v
            ),
        }

        # Categorise correctly
        if not found_in_clinic and not found_in_pdf:
            results["missing_in_both"].append(record)
        elif not found_in_clinic and found_in_pdf:
            results["missing_in_clinic"].append(record)
            results["found_in_pdf_only"].append(record)
        elif found_in_clinic and not found_in_pdf:
            results["missing_in_pdf"].append(record)
            results["found_in_clinic_only"].append(record)
        else:  # found in both
            results["found_in_both"].append(record)

    app_state["stats"]["missing_in_clinic"] = len(results["missing_in_clinic"]) + len(
        results["missing_in_both"]
    )
    app_state["stats"]["missing_in_pdf"] = len(results["missing_in_pdf"]) + len(
        results["missing_in_both"]
    )
    app_state["stats"]["found_in_both"] = len(results["found_in_both"])

    add_log(f"Missing in Clinic: {len(results['missing_in_clinic'])}")
    add_log(f"Missing in PDF: {len(results['missing_in_pdf'])}")
    add_log(f"Missing in BOTH: {len(results['missing_in_both'])}")
    add_log(f"Found in both: {len(results['found_in_both'])}")

    return results


# ========================================================================
# Report Generation
# ========================================================================


def generate_comparison_report(results: Dict[str, List[Dict]]) -> str:
    """Generate comprehensive Excel report with multiple sheets"""
    add_log("Generating comparison report...")

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_file = UPLOAD_DIR / f"comparison_report_{timestamp}.xlsx"

    try:
        with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
            summary_data = {
                "Category": [
                    "Total Doctor Excel Records",
                    "Total Clinic Excel Records",
                    "Total PDF Patients",
                    "Missing in Clinic Excel",
                    "Missing in PDF",
                    "Missing in BOTH",
                    "Found in Clinic Only",
                    "Found in PDF Only",
                    "Found in Both Sources",
                ],
                "Count": [
                    app_state["stats"]["doctor_excel_records"],
                    app_state["stats"]["clinic_excel_records"],
                    app_state["stats"]["pdf_patients"],
                    len(results["missing_in_clinic"]),
                    len(results["missing_in_pdf"]),
                    len(results["missing_in_both"]),
                    len(results["found_in_clinic_only"]),
                    len(results["found_in_pdf_only"]),
                    len(results["found_in_both"]),
                ],
            }
            pd.DataFrame(summary_data).to_excel(
                writer, sheet_name="Summary", index=False
            )

            if results["missing_in_both"]:
                pd.DataFrame(results["missing_in_both"]).to_excel(
                    writer, sheet_name="CRITICAL - Missing in Both", index=False
                )

            if results["missing_in_clinic"]:
                pd.DataFrame(results["missing_in_clinic"]).to_excel(
                    writer, sheet_name="Missing in Clinic", index=False
                )

            if results["missing_in_pdf"]:
                pd.DataFrame(results["missing_in_pdf"]).to_excel(
                    writer, sheet_name="Missing in PDF", index=False
                )

            if results["found_in_both"]:
                pd.DataFrame(results["found_in_both"]).to_excel(
                    writer, sheet_name="Found in Both", index=False
                )

            # File-wise summary
            all_records = (
                results["missing_in_both"]
                + results["missing_in_clinic"]
                + results["missing_in_pdf"]
                + results["found_in_both"]
            )
            if all_records:
                df_all = pd.DataFrame(all_records)
                file_summary = df_all.groupby("Source File").agg(
                    {
                        "Patient Name": "count",
                        "Found in Clinic": lambda x: (x == "Yes").sum(),
                        "Found in PDF": lambda x: (x == "Yes").sum(),
                    }
                ).rename(
                    columns={
                        "Patient Name": "Total Patients",
                        "Found in Clinic": "Found in Clinic",
                        "Found in PDF": "Found in PDF",
                    }
                )
                file_summary.to_excel(writer, sheet_name="Summary by File")

        add_log(f"Report generated: {output_file.name}")
        return str(output_file)

    except Exception as e:
        add_log(f"Error generating report: {str(e)}", "ERROR")
        raise


# ========================================================================
# Main Comparison Process
# ========================================================================


async def run_comparison():
    """Main comparison process"""
    app_state["processing"] = True
    app_state["logs"] = []
    app_state["results"] = None

    try:
        add_log("=== Starting Patient Comparison Process ===")

        # PDFs
        pdf_patients: Set[str] = set()
        if app_state["uploaded_pdfs"]:
            pdf_patients = extract_patients_from_pdfs()
        else:
            add_log("No PDF files uploaded (PDF comparison will be skipped)", "WARNING")

        allowed_exts = (".xlsx", ".xls", ".csv")

        # Files explicitly uploaded as doctor / clinic
        doctor_files = [
            f
            for f in DOCTOR_EXCEL_DIR.glob("*")
            if f.suffix.lower() in allowed_exts
        ]
        clinic_files = [
            f
            for f in CLINIC_EXCEL_DIR.glob("*")
            if f.suffix.lower() in allowed_exts
        ]

        # 🔁 Legacy mode support:
        # If NO clinic files but multiple doctor files (all uploaded via /api/upload/excel),
        # auto-assign the FIRST file as Clinic and the rest as Doctor.
        if not clinic_files and len(doctor_files) >= 2:
            doctor_files_sorted = sorted(doctor_files, key=lambda p: p.name)
            clinic_file = doctor_files_sorted[0]
            clinic_files = [clinic_file]
            doctor_files = doctor_files_sorted[1:]

            add_log(
                f"No clinic Excel uploaded explicitly. "
                f"Treating '{clinic_file.name}' as Clinic Excel and the others as Doctor Excel (legacy upload mode).",
                "WARNING",
            )

            # Keep state lists in sync for /api/status
            if clinic_file.name not in app_state["uploaded_clinic_excel"]:
                app_state["uploaded_clinic_excel"].append(clinic_file.name)
            if clinic_file.name in app_state["uploaded_doctor_excel"]:
                app_state["uploaded_doctor_excel"].remove(clinic_file.name)

        # Extract doctor patients
        doctor_patients: List[Dict] = []
        for f in doctor_files:
            patients = extract_patients_from_excel(f, "Doctor Excel")
            doctor_patients.extend(patients)
        app_state["stats"]["doctor_excel_records"] = len(doctor_patients)
        add_log(f"Total Doctor Excel records: {len(doctor_patients)}")

        # Extract clinic patients
        clinic_patients: List[Dict] = []
        for f in clinic_files:
            patients = extract_patients_from_excel(f, "Clinic Excel")
            clinic_patients.extend(patients)
        app_state["stats"]["clinic_excel_records"] = len(clinic_patients)
        add_log(f"Total Clinic Excel records: {len(clinic_patients)}")

        if not doctor_patients:
            add_log("No doctor Excel records found! Nothing to compare.", "ERROR")
            return

        results = compare_excel_to_excel_and_pdf(
            doctor_patients, clinic_patients, pdf_patients
        )

        report_path = generate_comparison_report(results)
        app_state["results"] = report_path

        add_log("=== Comparison Complete ===")

    except Exception as e:
        add_log(f"Critical error: {str(e)}", "ERROR")
        logger.exception("Comparison failed")
    finally:
        app_state["processing"] = False


# ========================================================================
# API Endpoints
# ========================================================================


@app.get("/")
async def read_root():
    """Serve the main HTML page or basic JSON if static file missing"""
    html_path = STATIC_DIR / "index.html"
    if not html_path.exists():
        return JSONResponse(
            {
                "message": "Patient Comparison API",
                "version": "3.0.1",
                "endpoints": {
                    "upload_pdf": "/api/upload/pdf",
                    "upload_doctor_excel": "/api/upload/doctor-excel",
                    "upload_clinic_excel": "/api/upload/clinic-excel",
                    "upload_excel_legacy": "/api/upload/excel",
                    "compare": "/api/compare",
                    "status": "/api/status",
                    "download": "/api/download",
                    "reset": "/api/reset",
                },
            }
        )
    return FileResponse(html_path)


@app.post("/api/upload/pdf")
async def upload_pdf(file: UploadFile = File(...)):
    """Upload PDF file"""
    try:
        if not file.filename:
            raise HTTPException(status_code=400, detail="No filename provided")

        if not file.filename.lower().endswith(".pdf"):
            raise HTTPException(status_code=400, detail="Only PDF files are allowed")

        file_path = PDF_DIR / file.filename
        content = await file.read()

        if len(content) == 0:
            raise HTTPException(status_code=400, detail="Empty file uploaded")

        with open(file_path, "wb") as buffer:
            buffer.write(content)

        if file.filename not in app_state["uploaded_pdfs"]:
            app_state["uploaded_pdfs"].append(file.filename)

        add_log(f"PDF uploaded: {file.filename} ({len(content)} bytes)")

        return JSONResponse(
            {
                "success": True,
                "filename": file.filename,
                "message": "PDF uploaded successfully",
                "size": len(content),
            }
        )
    except HTTPException:
        raise
    except Exception as e:
        logger.exception("PDF upload failed")
        raise HTTPException(status_code=500, detail=f"Upload failed: {str(e)}")


@app.post("/api/upload/doctor-excel")
async def upload_doctor_excel(file: UploadFile = File(...)):
    """Upload Doctor Excel/CSV file"""
    return await _upload_excel_common(file, DOCTOR_EXCEL_DIR, "doctor")


@app.post("/api/upload/clinic-excel")
async def upload_clinic_excel(file: UploadFile = File(...)):
    """Upload Clinic Excel/CSV file"""
    return await _upload_excel_common(file, CLINIC_EXCEL_DIR, "clinic")


async def _upload_excel_common(
    file: UploadFile, target_dir: Path, role: str
) -> JSONResponse:
    """Shared upload logic for doctor/clinic Excel"""
    try:
        if not file.filename:
            raise HTTPException(status_code=400, detail="No filename provided")

        allowed_extensions = [".xlsx", ".xls", ".csv"]
        file_ext = Path(file.filename).suffix.lower()

        if file_ext not in allowed_extensions:
            raise HTTPException(
                status_code=400,
                detail=f"Only Excel/CSV files are allowed. Got: {file_ext}",
            )

        file_path = target_dir / file.filename
        content = await file.read()

        if len(content) == 0:
            raise HTTPException(status_code=400, detail="Empty file uploaded")

        with open(file_path, "wb") as buffer:
            buffer.write(content)

        # quick read test
        try:
            if file_ext == ".csv":
                test_df = pd.read_csv(file_path, nrows=5)
            else:
                test_df = pd.read_excel(file_path, nrows=5)
        except Exception as read_error:
            file_path.unlink(missing_ok=True)
            raise HTTPException(
                status_code=400, detail=f"File format error: {str(read_error)}"
            )

        if role == "doctor":
            if file.filename not in app_state["uploaded_doctor_excel"]:
                app_state["uploaded_doctor_excel"].append(file.filename)
            add_log(
                f"Doctor Excel uploaded: {file.filename} ({len(content)} bytes, {len(test_df.columns)} columns)"
            )
        else:
            if file.filename not in app_state["uploaded_clinic_excel"]:
                app_state["uploaded_clinic_excel"].append(file.filename)
            add_log(
                f"Clinic Excel uploaded: {file.filename} ({len(content)} bytes, {len(test_df.columns)} columns)"
            )

        return JSONResponse(
            {
                "success": True,
                "filename": file.filename,
                "message": f"{role.capitalize()} Excel uploaded successfully",
                "size": len(content),
                "columns": len(test_df.columns),
            }
        )
    except HTTPException:
        raise
    except Exception as e:
        logger.exception("Excel upload failed")
        raise HTTPException(status_code=500, detail=f"Upload failed: {str(e)}")


@app.post("/api/upload/excel")
async def upload_excel_legacy(file: UploadFile = File(...)):
    """
    Legacy endpoint for backward compatibility with existing UI.
    Saves files into DOCTOR_EXCEL_DIR; during comparison we will
    auto-split first file as clinic and others as doctor if no
    explicit clinic file is uploaded.
    """
    response = await _upload_excel_common(file, DOCTOR_EXCEL_DIR, "doctor")
    add_log(
        "File uploaded via legacy /api/upload/excel endpoint "
        "(will be auto-assigned as Doctor/Clinic during comparison)"
    )
    return response


@app.post("/api/compare")
async def start_comparison(background_tasks: BackgroundTasks):
    """Start comparison process"""
    if app_state["processing"]:
        raise HTTPException(status_code=409, detail="Comparison already in progress")

    # At least one Excel file (doctor or legacy)
    if not app_state["uploaded_doctor_excel"] and not app_state["uploaded_clinic_excel"]:
        raise HTTPException(
            status_code=400,
            detail="Please upload at least one Excel/CSV file (doctor or clinic)",
        )

    background_tasks.add_task(run_comparison)
    return JSONResponse(
        {
            "success": True,
            "message": "Comparison started",
            "mode": app_state["comparison_mode"],
        }
    )


@app.get("/api/status")
async def get_status():
    """Get current processing status"""
    return JSONResponse(
        {
            "processing": app_state["processing"],
            "stats": app_state["stats"],
            "logs": app_state["logs"][-50:],  # last 50 log lines
            "uploaded_files": {
                "pdfs": app_state["uploaded_pdfs"],
                "doctor_excel": app_state["uploaded_doctor_excel"],
                "clinic_excel": app_state["uploaded_clinic_excel"],
            },
            "report_ready": app_state["results"] is not None,
        }
    )


@app.get("/api/download")
async def download_report():
    """Download comparison report"""
    if not app_state["results"] or not os.path.exists(app_state["results"]):
        raise HTTPException(status_code=404, detail="Report not found")

    filename = f"patient_comparison_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return FileResponse(
        app_state["results"],
        media_type=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
        filename=filename,
    )


@app.post("/api/reset")
async def reset_application():
    """Reset application state and clear uploaded files"""
    if app_state["processing"]:
        raise HTTPException(status_code=409, detail="Cannot reset while processing")

    try:
        for directory in [PDF_DIR, DOCTOR_EXCEL_DIR, CLINIC_EXCEL_DIR]:
            if directory.exists():
                shutil.rmtree(directory)
                directory.mkdir(exist_ok=True)

        app_state["logs"] = []
        app_state["results"] = None
        app_state["uploaded_pdfs"] = []
        app_state["uploaded_doctor_excel"] = []
        app_state["uploaded_clinic_excel"] = []
        app_state["stats"] = {
            "pdf_patients": 0,
            "doctor_excel_records": 0,
            "clinic_excel_records": 0,
            "missing_in_clinic": 0,
            "missing_in_pdf": 0,
            "found_in_both": 0,
        }

        add_log("Application reset successfully")
        return JSONResponse({"success": True, "message": "Application reset successfully"})
    except Exception as e:
        logger.exception("Reset failed")
        raise HTTPException(status_code=500, detail=str(e))


@app.delete("/api/files/{file_type}/{filename}")
async def delete_file(file_type: str, filename: str):
    """Delete a specific uploaded file"""
    try:
        if file_type == "pdf":
            file_path = PDF_DIR / filename
            file_list = app_state["uploaded_pdfs"]
        elif file_type == "doctor-excel":
            file_path = DOCTOR_EXCEL_DIR / filename
            file_list = app_state["uploaded_doctor_excel"]
        elif file_type == "clinic-excel":
            file_path = CLINIC_EXCEL_DIR / filename
            file_list = app_state["uploaded_clinic_excel"]
        elif file_type == "excel":  # legacy support
            file_path = DOCTOR_EXCEL_DIR / filename
            file_list = app_state["uploaded_doctor_excel"]
        else:
            raise HTTPException(status_code=400, detail="Invalid file type")

        if file_path.exists():
            file_path.unlink()
            if filename in file_list:
                file_list.remove(filename)
            add_log(f"File deleted: {file_type} -> {filename}")
            return JSONResponse(
                {"success": True, "message": f"File {filename} deleted"}
            )
        else:
            raise HTTPException(status_code=404, detail="File not found")

    except Exception as e:
        logger.exception("File deletion failed")
        raise HTTPException(status_code=500, detail=str(e))


@app.get("/health")
async def health_check():
    """Health check endpoint for monitoring"""
    return JSONResponse(
        {"status": "healthy", "version": "3.0.1", "timestamp": datetime.now().isoformat()}
    )


if __name__ == "__main__":
    import uvicorn

    port = int(os.environ.get("PORT", 8000))
    uvicorn.run(app, host="0.0.0.0", port=port)
