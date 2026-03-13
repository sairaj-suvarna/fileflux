# FileFlux Backend API
© 2026 SAIRAJ SUVARNA. All rights reserved.

## Quick Start — Local PC
```bash
# 1. Install LibreOffice: https://www.libreoffice.org/download/
# 2. Run these commands:
pip install -r requirements.txt
python app.py
# Server runs at http://localhost:5000
```

## Deploy to Railway (Free Cloud)
```bash
# 1. Go to https://railway.app — sign up free
# 2. Click "New Project" → "Deploy from GitHub" or "Empty Project"
# 3. Upload all these files
# 4. Railway auto-detects and deploys using nixpacks.toml
# 5. Get your URL from the Railway dashboard
# 6. In fileflux-pro.html, click the Server status button and enter your URL
```

## API Endpoints
- POST /convert/pdf-to-docx    — LibreOffice (perfect quality)
- POST /convert/docx-to-pdf    — LibreOffice (preserves formatting)
- POST /convert/html-to-pdf    — WeasyPrint (full CSS3)
- POST /convert/pdf-to-excel   — Camelot (table extraction)
- POST /convert/markdown-to-pdf — WeasyPrint (beautiful output)
- POST /convert/csv-to-excel   — pandas
- POST /convert/excel-to-csv   — pandas
- GET  /health                 — Check server status

## Files in this package
- app.py              → Python Flask API server
- requirements.txt    → Python packages to install
- nixpacks.toml       → Railway build config (auto-installs LibreOffice)
- Procfile            → How to start the server
- fileflux-pro.html   → Updated frontend with backend integration
- README.md           → This file
