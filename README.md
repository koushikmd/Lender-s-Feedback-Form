# Lender Feedback Form Generator — Web App

Users access via browser. No Python needed on user PCs.

## Quick Deploy Options

### Option 1: Docker (Recommended)
```bash
docker build -t lender-form .
docker run -p 5000:5000 lender-form
```
Open http://localhost:5000

### Option 2: Direct Python (on server)
```bash
pip install -r requirements.txt
python app.py
```

### Option 3: Deploy to Cloud
Works with Render, Railway, Fly.io, AWS, etc.
Just point to this directory — Dockerfile included.

## Files
- `app.py` — Flask server + HTML frontend + DOCX generator
- `pdf_extractor.py` — Exact same extraction logic as desktop tool
- `Dockerfile` — For containerized deployment
- `requirements.txt` — Python dependencies
