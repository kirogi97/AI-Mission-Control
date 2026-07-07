from fastapi import Depends, FastAPI
from fastapi.middleware.cors import CORSMiddleware

try:
    from .auth import authenticate
    from .data import ANALYTICS, WORKBOOK_SUMMARY
except ImportError:  # pragma: no cover - allows running app.py directly
    from auth import authenticate
    from data import ANALYTICS, WORKBOOK_SUMMARY

app = FastAPI(title='AI Mission Control API')

app.add_middleware(
    CORSMiddleware,
    allow_origins=['*'],
    allow_credentials=True,
    allow_methods=['*'],
    allow_headers=['*'],
)

MODULES = [
    {'name': 'Dashboard', 'description': 'Executive mission view', 'status': 'Live'},
    {'name': 'Applications CRM', 'description': 'Track outreach and follow-ups', 'status': 'Live'},
    {'name': 'Learning Dashboard', 'description': 'Monitor skill growth', 'status': 'Live'},
    {'name': 'Resource Library', 'description': 'Search curated learning tools', 'status': 'Live'},
]


@app.get('/health')
def health():
    return {'status': 'ok'}


@app.get('/api/modules')
def modules():
    return {'message': 'AI Mission Control backend ready', 'modules': MODULES}


@app.get('/api/auth')
def auth_status(username: str = Depends(authenticate)):
    return {'message': 'Authenticated', 'user': username}


@app.get('/api/summary')
def summary(username: str = Depends(authenticate)):
    return WORKBOOK_SUMMARY


@app.get('/api/analytics')
def analytics(username: str = Depends(authenticate)):
    return ANALYTICS
