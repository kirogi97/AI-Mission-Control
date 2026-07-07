# AI Mission Control

AI Mission Control is a premium operating system for AI career growth. This project now includes a React frontend and a FastAPI backend so the experience can be run as a web app.

## Features
- React dashboard for your AI mission control experience
- FastAPI API for module status and future analytics endpoints
- Workbook-backed product concept connected to the current Excel suite

## Project Structure
- frontend/ - Vite + React app
- backend/ - FastAPI API
- scripts/ - Excel workbook generators

## Prerequisites
- Python 3.10+
- Node.js 18+
- npm

## Backend setup

```bash
cd backend
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
uvicorn app:app --reload --host 0.0.0.0 --port 8000
```

## Frontend setup

```bash
cd frontend
npm install
npm run dev
```

Then open http://localhost:5173.

## API endpoints
- GET /health
- GET /api/modules

## Notes
- The frontend expects the FastAPI backend at http://127.0.0.1:8000.
- The workbook generators remain available in the scripts folder for Excel export.
