# JurisNova

A legal practice management web app built with FastAPI, SQLAlchemy and MySQL, with an HTML/JavaScript frontend. It covers cases, hearings, clients, documents, payments and a client portal.

## Run locally (Windows)

1. Install Python and MySQL (XAMPP works), then create an empty database.
2. Copy `.env.example` to `.env` and fill in your settings.
3. Install the packages: `python -m pip install -r requirements.txt`
4. Start the app: `python -m uvicorn main:app --reload`
5. Open http://127.0.0.1:8000

## Demo data (local testing only)

`python sample_data.py` adds sample records and demo logins. Do not run it on a public server.

## Screenshots

### Dashboard
![Dashboard](static/img/shot-dashboard.jpg)

### Case workspace
![Case workspace](static/img/shot-case-workspace.jpg)

### Planner
![Planner](static/img/shot-planner.jpg)

### Client portal
![Client portal](static/img/shot-client-portal.jpg)

### Client panel
![Client panel](static/img/shot-client-panel.jpg)
