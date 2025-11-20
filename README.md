# Patient Comparison Tool

A modern, production-ready web application for comparing patient records from PDFs and Excel files. Built with FastAPI and designed for easy deployment on Railway.

![Version](https://img.shields.io/badge/version-2.0.0-blue)
![Python](https://img.shields.io/badge/python-3.11-green)
![FastAPI](https://img.shields.io/badge/FastAPI-0.109-teal)
![License](https://img.shields.io/badge/license-Open%20Source-orange)

## Features

✅ **Modern UI** - Beautiful, responsive interface with Tailwind CSS
✅ **Drag & Drop** - Easy file upload with drag-and-drop support
✅ **Real-time Processing** - Live status updates during comparison
✅ **Async Architecture** - Fast, non-blocking file processing with FastAPI
✅ **Railway Ready** - Optimized for one-click Railway deployment
✅ **100% Open Source** - All free technologies, no external paid services

## What It Does

This application compares patient records between two sources:

1. **PDF Files** - Extracts patient names from medical PDF documents
2. **Excel Files** - Reads patient lists from spreadsheets

The tool identifies patients listed in Excel files but missing from PDFs, generating a comprehensive Excel report with:
- Unique missing patients
- All occurrences
- Summary by source file

## Tech Stack

- **Backend**: FastAPI (async Python web framework)
- **Frontend**: Tailwind CSS (modern utility-first CSS)
- **PDF Processing**: PyMuPDF (fitz)
- **Data Processing**: Pandas, openpyxl
- **Server**: Uvicorn (ASGI server)

## Local Development

### Prerequisites

- Python 3.11+
- pip (Python package manager)

### Installation

1. **Clone or download this repository**

2. **Install dependencies**
```bash
pip install -r requirements.txt
```

3. **Run the application**
```bash
python app.py
```

4. **Open your browser**
Navigate to `http://localhost:8080`

## Project Structure

```
patient-comparison-tool/
│
├── app.py                 # FastAPI application (main backend)
├── requirements.txt       # Python dependencies
├── Procfile              # Railway deployment config
├── runtime.txt           # Python version specification
├── .gitignore            # Git ignore rules
├── README.md             # This file
│
├── static/               # Frontend files
│   └── index.html        # Modern UI with Tailwind CSS
│
└── uploaded_files/       # Temporary file storage (auto-created)
    ├── pdfs/            # Uploaded PDF files
    ├── excel/           # Uploaded Excel files
    └── comparison_report.xlsx  # Generated report
```

## Railway Deployment Guide

### Step 1: Prepare Your Repository

1. **Create a GitHub repository**
   - Go to [GitHub](https://github.com) and create a new repository
   - Name it (e.g., `patient-comparison-tool`)

2. **Push your code to GitHub**
```bash
git init
git add .
git commit -m "Initial commit"
git remote add origin https://github.com/YOUR_USERNAME/patient-comparison-tool.git
git push -u origin main
```

### Step 2: Deploy to Railway

1. **Sign up for Railway**
   - Go to [Railway.app](https://railway.app)
   - Sign up with your GitHub account (free tier available)

2. **Create a new project**
   - Click "New Project"
   - Select "Deploy from GitHub repo"
   - Choose your repository

3. **Configure deployment**
   Railway will automatically detect:
   - `Procfile` - Deployment command
   - `runtime.txt` - Python version
   - `requirements.txt` - Dependencies

4. **Wait for deployment**
   - Railway will build and deploy automatically
   - You'll get a public URL (e.g., `your-app.railway.app`)

5. **Access your app**
   - Click the generated URL
   - Your app is now live!

### Step 3: Post-Deployment

**Important Notes:**

⚠️ **Ephemeral Storage**: Railway's free tier uses ephemeral storage. Uploaded files are deleted when the container restarts. Users should:
- Download reports immediately after processing
- Not rely on file persistence

💡 **Custom Domain** (Optional):
- Railway allows custom domain setup in the project settings

🔧 **Environment Variables** (if needed):
- Go to your Railway project settings
- Add variables under "Variables" tab

## API Endpoints

| Method | Endpoint | Description |
|--------|----------|-------------|
| GET | `/` | Serve main HTML page |
| POST | `/api/upload/pdf` | Upload PDF file |
| POST | `/api/upload/excel` | Upload Excel file |
| DELETE | `/api/files/{type}/{filename}` | Delete uploaded file |
| POST | `/api/compare` | Start comparison process |
| GET | `/api/status` | Get processing status |
| GET | `/api/download` | Download comparison report |
| GET | `/api/files` | List uploaded files |
| DELETE | `/api/clear` | Clear all files |
| GET | `/health` | Health check |

## Usage Guide

### 1. Upload Files

**PDF Files:**
- Drag and drop or click to upload medical PDF files
- These contain patient records to be verified

**Excel Files:**
- Upload Excel spreadsheets (.xlsx or .xls)
- Must contain a column with patient names (e.g., "nombre", "patient", "name")

### 2. Start Comparison

- Click "Compare Patient Records" button
- Watch real-time processing logs
- View statistics as they update

### 3. Download Report

- When processing completes, click "Download Full Report"
- Excel file contains:
  - **Unique Missing Patients** sheet
  - **All Occurrences** sheet
  - **Summary by File** sheet

## File Requirements

### PDF Files
- Must contain patient records in a structured format
- Expected pattern: Date → Order Number → Status → Patient Name

### Excel Files
- Must contain a column with patient names
- Supported column names: "nombre", "patient", "name", or similar
- Optional: Patient ID column ("id paciente" or similar)

## Configuration

### Change Port (Local Development)

Edit `app.py`:
```python
if __name__ == "__main__":
    import uvicorn
    port = int(os.getenv("PORT", 8080))  # Change 8080 to desired port
    uvicorn.run("app:app", host="0.0.0.0", port=port)
```

### Customize Patient Name Validation

Edit the `looks_like_patient_name()` function in `app.py` to adjust:
- Excluded terms
- Minimum name length
- Letter ratio requirements

## Troubleshooting

### "No module named 'fitz'"
```bash
pip install PyMuPDF
```

### Port already in use
```bash
# Change port in app.py or set PORT environment variable
export PORT=8081
python app.py
```

### Railway deployment fails
- Check Railway build logs
- Ensure `Procfile` and `runtime.txt` are in root directory
- Verify all dependencies are in `requirements.txt`

### Files not uploading
- Check file format (.pdf for PDFs, .xlsx/.xls for Excel)
- Ensure files aren't corrupted
- Check browser console for errors

## Free Storage Considerations

This application uses **ephemeral container storage**, meaning:

✅ **Free** - No external storage costs
⚠️ **Temporary** - Files deleted on restart
💡 **Solution** - Download reports immediately

For persistent storage, consider:
- AWS S3 (free tier available)
- Cloudinary (free tier available)
- Railway volumes (paid feature)

## Contributing

This is an open-source project. Contributions are welcome!

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Submit a pull request

## License

Open source - free to use and modify.

## Support

For issues or questions:
- Check the troubleshooting section
- Review Railway deployment logs
- Check browser console for errors

## Author

Built with FastAPI and modern web technologies for easy deployment and great user experience.

---

**Enjoy using the Patient Comparison Tool!** 🏥
