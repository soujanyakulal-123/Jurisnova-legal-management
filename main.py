import json
import os, re, uuid, csv, json, calendar, statistics, zipfile, asyncio, smtplib, threading, hashlib, hmac, secrets, pathlib
import datetime as dt
from io import BytesIO, StringIO
from urllib.parse import quote
from email.message import EmailMessage

import bcrypt, jwt
from dotenv import load_dotenv
from fastapi import FastAPI, Depends, HTTPException, UploadFile, File, Form, Query
from fastapi.responses import RedirectResponse, FileResponse, StreamingResponse, Response
from fastapi.security import OAuth2PasswordBearer, OAuth2PasswordRequestForm
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field, field_validator
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import simpleSplit
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from sqlalchemy import create_engine, inspect, text, String, ForeignKey, DateTime, Date, Text, Numeric, func, case as sa_case
from sqlalchemy.orm import DeclarativeBase, Mapped, mapped_column, sessionmaker, Session

load_dotenv()
def load_secret():
    """Use SECRET_KEY from .env when it is long enough. Otherwise make a random one once and keep it in .secret_key, so logins can never be forged with a guessable key."""
    k = os.getenv("SECRET_KEY", "").strip()
    if len(k) >= 16 and k != "dev": return k, "env"
    f = pathlib.Path(".secret_key")
    try:
        if f.exists() and len(f.read_text().strip()) >= 32: return f.read_text().strip(), "file"
        k = secrets.token_urlsafe(48); f.write_text(k)
        try: os.chmod(f, 0o600)
        except OSError: pass
    except OSError: k = secrets.token_urlsafe(48)                      # read-only folder: a key for this run only
    print("NOTICE: SECRET_KEY is missing or too short in .env. A random key was created in .secret_key. Set SECRET_KEY in .env for real use.")
    return k, "file"
SECRET, SECRET_SOURCE = load_secret()
DB_URL = os.getenv("DATABASE_URL")
engine = create_engine(DB_URL, pool_pre_ping=True,
                       **({"connect_args": {"check_same_thread": False}} if DB_URL.startswith("sqlite") else {}))
SessionLocal = sessionmaker(engine)
class Base(DeclarativeBase): pass
now = dt.datetime.utcnow

COURT_ORDER = ["Supreme Court", "High Court", "District Court", "Sessions Court", "Magistrate Court", "Family Court",
               "Civil Court", "Criminal Court", "Consumer Court", "Consumer Forum", "Tribunal", "Other"]     # highest court first
DONE_STATES = ("Closed", "Disposed")            # final case statuses: the case is no longer open
OPEN_STATES = ("Pending", "In Progress")        # open task statuses
PENDING_STATES = ("pending", "partial")         # unpaid / partly paid fees

def inr(v):
    """Indian rupee format with lakh/crore grouping: 1234567.8 -> Rs 12,34,567.80 (with the rupee sign)"""
    v = round(float(v or 0), 2); neg = v < 0; v = abs(v)
    whole, frac = f"{v:.2f}".split(".")
    if len(whole) > 3:
        head, tail = whole[:-3], whole[-3:]
        parts = []
        while len(head) > 2:
            parts.insert(0, head[-2:]); head = head[:-2]
        if head: parts.insert(0, head)
        whole = ",".join(parts + [tail])
    return f"{'-' if neg else ''}\u20b9{whole}.{frac}"

# PDFs need a font that has the rupee glyph; without one the sign is printed as "Rs."
FONT_PATHS = [os.path.join(os.path.dirname(os.path.abspath(__file__)), "fonts", "DejaVuSans.ttf"),
              "C:/Windows/Fonts/segoeui.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"]
PDF_FONT, PDF_RUPEE = "Helvetica", "Rs. "
for _fp in FONT_PATHS:
    if os.path.exists(_fp):
        try:
            pdfmetrics.registerFont(TTFont("JurisSans", _fp)); PDF_FONT, PDF_RUPEE = "JurisSans", "\u20b9"; break
        except Exception:
            pass

def pdf_money(v):
    return inr(v).replace("\u20b9", PDF_RUPEE)

def court_code(i):
    """Readable court ID, shown next to the court name."""
    return f"CT-{int(i):04d}"

_NOISE = {"mr", "mrs", "ms", "miss", "mx", "smt", "shri", "sri", "shree", "dr", "adv", "advocate", "messrs",
          "pvt", "ltd", "limited", "private", "llp", "inc", "co", "company", "the"}

def norm_party(name):
    """Compare names the way a person would: ignore case, punctuation, titles (Mr., Smt., M/s) and word order."""
    t = re.sub(r"[^a-z0-9 ]+", " ", (name or "").lower().replace("m/s", " "))
    return " ".join(sorted(w for w in t.split() if w not in _NOISE))

def cases_against(s, u, name, exclude_case=0):
    """This lawyer's cases in which `name` is the opposite party."""
    key = norm_party(name)
    if not key: return []
    qs = s.query(Case).filter(Case.lawyer_id == u.id, Case.opposite_party != "")
    if exclude_case: qs = qs.filter(Case.id != exclude_case)
    return [c for c in qs if norm_party(c.opposite_party) == key]

def find_conflicts(s, u, party="", client_id=0, exclude_case=0):
    """Possible conflicts of interest, checked only against this lawyer's own clients and cases."""
    out = []
    key = norm_party(party)
    if key:
        for c in s.query(Client).filter(Client.lawyer_id == u.id):
            if norm_party(c.name) == key:
                n = s.query(func.count(Case.id)).filter(Case.client_id == c.id).scalar() or 0
                out.append(dict(kind="own_client", client_id=c.id,
                                message=f"'{party.strip()}' is already your client {client_code(c.id)} ({c.name}, {n} case{'' if n == 1 else 's'}). Acting against your own client is a conflict of interest."))
    if client_id:
        cl = s.query(Client).filter_by(id=client_id, lawyer_id=u.id).first()
        if cl:
            for c in cases_against(s, u, cl.name, exclude_case):
                out.append(dict(kind="client_is_opposite", case_id=c.id,
                                message=f"Your client {cl.name} ({client_code(cl.id)}) is named as the opposite party in case {c.case_no} ({c.title}, {c.status})."))
    return out

def conflict_text(hits):
    return "Warning: Possible conflict of interest. " + " ".join(h["message"] for h in hits) + " Continue anyway?"

def days_text(n):
    """Approximate wording for averages (a year = 365 days, a month = 30 days)."""
    n = int(round(n)); y, r = divmod(n, 365); mo, d = divmod(r, 30)
    parts = [f"{k} {w}{'' if k == 1 else 's'}" for k, w in ((y, "year"), (mo, "month"), (d, "day")) if k]
    return ", ".join(parts) or "Same day"

def duration_stats(rows, today=None):
    """How long cases take. rows: dicts with case_no, title, category, court_type, status, outcome, start, closed (a date or None)."""
    today = today or dt.date.today()
    done = []
    for r in rows:
        if r["closed"]:
            done.append(dict(r, days=max(0, (r["closed"] - r["start"]).days)))
    def group(key):
        g = {}
        for r in done: g.setdefault(r[key] or "No court selected" if key == "court_type" else r[key] or "Other", []).append(r)
        out = [dict(name=k, count=len(v), avg_days=round(sum(x["days"] for x in v) / len(v)), avg_text=days_text(sum(x["days"] for x in v) / len(v)),
                    won=sum(1 for x in v if x["outcome"] == "won"), lost=sum(1 for x in v if x["outcome"] == "lost")) for k, v in g.items()]
        return sorted(out, key=lambda x: -x["avg_days"])
    pick = lambda r: dict(case_no=r["case_no"], title=r["title"], days=r["days"], text=case_span(r["start"], r["closed"])["text"], outcome=r["outcome"] or "")
    won = sum(1 for r in done if r["outcome"] == "won"); lost = sum(1 for r in done if r["outcome"] == "lost")
    by_year = {}
    for r in done: by_year.setdefault(r["closed"].year, []).append(r["days"])
    running = sorted(({"case_no": r["case_no"], "title": r["title"], "status": r["status"], "days": (today - r["start"]).days,
                       "text": case_span(r["start"], today)["text"]} for r in rows if not r["closed"] and r["start"] <= today), key=lambda x: -x["days"])[:5]
    d = [r["days"] for r in done]
    return dict(closed=len(done), open=len(rows) - len(done),
                avg_days=round(sum(d) / len(d)) if d else 0, avg_text=days_text(sum(d) / len(d)) if d else "-",
                median_text=days_text(statistics.median(d)) if d else "-",
                shortest=pick(min(done, key=lambda r: r["days"])) if done else None, longest=pick(max(done, key=lambda r: r["days"])) if done else None,
                won=won, lost=lost, unrecorded=len(done) - won - lost, win_rate=round(100 * won / (won + lost)) if (won + lost) else None,
                by_category=group("category"), by_court_type=group("court_type"),
                by_year=[dict(year=y, closed=len(v), avg_days=round(sum(v) / len(v))) for y, v in sorted(by_year.items())],
                longest_running=running)

def duration_rows(s, u):
    q = s.query(Case, Court.court_type).outerjoin(Court, Case.court_id == Court.id).filter(Case.lawyer_id == u.id)
    return [dict(case_no=c.case_no, title=c.title, category=c.category, court_type=ct or "", status=c.status, outcome=c.outcome or "",
                 start=case_start(c), closed=c.closing_date if (c.status in DONE_STATES and c.closing_date) else None) for c, ct in q]

def client_code(i):
    """Every client gets a unique, readable ID, so two clients with the same name can always be told apart."""
    return f"CL-{int(i):04d}"

def case_start(c):
    """A case starts on the date it was filed in court; if that is unknown, on the date it was registered."""
    return c.filing_date or c.opened_at.date()

def _add_months(d, n):
    y, mo = divmod(d.month - 1 + n, 12)
    y += d.year; mo += 1
    return dt.date(y, mo, min(d.day, calendar.monthrange(y, mo)[1]))

def case_span(start, end=None):
    """Elapsed time between two dates as years, months and days (end = today while the case is still open)."""
    end = end or dt.date.today()
    if end < start: end = start
    months = (end.year - start.year) * 12 + end.month - start.month
    if _add_months(start, months) > end: months -= 1
    days = (end - _add_months(start, months)).days
    y, mth = divmod(months, 12)
    parts = [f"{n} {w}{'' if n == 1 else 's'}" for n, w in ((y, "year"), (mth, "month"), (days, "day")) if n]
    return dict(years=y, months=mth, days_part=days, days=(end - start).days, text=", ".join(parts) if parts else "Same day")

# ======================= MODELS =======================
class User(Base):
    __tablename__ = "users"
    id: Mapped[int] = mapped_column(primary_key=True)
    name: Mapped[str] = mapped_column(String(100))
    email: Mapped[str] = mapped_column(String(120), unique=True)
    password_hash: Mapped[str] = mapped_column(String(100))
    role: Mapped[str] = mapped_column(String(10))  # lawyer | client | admin
    phone: Mapped[str] = mapped_column(String(30), default="")
    avatar: Mapped[str] = mapped_column(String(80), default="")
    bar_no: Mapped[str] = mapped_column(String(40), default="")          # lawyers: Bar Council enrollment number
    firm: Mapped[str] = mapped_column(String(120), default="")
    city: Mapped[str] = mapped_column(String(80), default="")
    years_exp: Mapped[int | None] = mapped_column(nullable=True)
    practice_areas: Mapped[str] = mapped_column(String(200), default="")
    office_address: Mapped[str] = mapped_column(String(200), default="")
    qualifications: Mapped[str] = mapped_column(String(300), default="")
    consultation_fee: Mapped[float | None] = mapped_column(Numeric(10, 2), nullable=True)
    sec_q: Mapped[str] = mapped_column(String(120), default="")           # security question (chosen at sign-up)
    sec_a_hash: Mapped[str] = mapped_column(String(100), default="")      # its answer, stored hashed
    verified: Mapped[bool] = mapped_column(default=False)                 # lawyers: enrollment number checked by an admin
    is_active: Mapped[bool] = mapped_column(default=True)
    last_login: Mapped[dt.datetime | None] = mapped_column(DateTime, nullable=True)
    created_at: Mapped[dt.datetime] = mapped_column(DateTime, default=now)

class Client(Base):
    __tablename__ = "clients"
    id: Mapped[int] = mapped_column(primary_key=True)
    lawyer_id: Mapped[int] = mapped_column(ForeignKey("users.id"))
    user_id: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True)
    name: Mapped[str] = mapped_column(String(100))
    phone: Mapped[str] = mapped_column(String(30), default="")
    email: Mapped[str] = mapped_column(String(120), default="")
    is_archived: Mapped[bool] = mapped_column(default=False)
    address: Mapped[str] = mapped_column(String(300), default="")
    notes: Mapped[str] = mapped_column(String(1000), default="")                     # private notes: never shown to the client
    created_at: Mapped[dt.datetime | None] = mapped_column(DateTime, nullable=True, default=dt.datetime.now)   # registration date

class Court(Base):
    __tablename__ = "courts"
    id: Mapped[int] = mapped_column(primary_key=True)
    lawyer_id: Mapped[int] = mapped_column(ForeignKey("users.id"), index=True)
    name: Mapped[str] = mapped_column(String(120))
    court_type: Mapped[str] = mapped_column(String(30), default="District Court")
    address: Mapped[str] = mapped_column(String(200), default="")
    city: Mapped[str] = mapped_column(String(80), default="")
    phone: Mapped[str] = mapped_column(String(30), default="")
    notes: Mapped[str] = mapped_column(String(500), default="")
    created_at: Mapped[dt.datetime] = mapped_column(DateTime, default=dt.datetime.now)
    state: Mapped[str] = mapped_column(String(80), default="")
    district: Mapped[str] = mapped_column(String(80), default="")
    room: Mapped[str] = mapped_column(String(40), default="")
    judge: Mapped[str] = mapped_column(String(100), default="")
    email: Mapped[str] = mapped_column(String(120), default="")
    working_days: Mapped[str] = mapped_column(String(60), default="Mon-Fri")
    opens: Mapped[str] = mapped_column(String(5), default="10:00")
    closes: Mapped[str] = mapped_column(String(5), default="17:00")
    is_active: Mapped[bool] = mapped_column(default=True)

class Case(Base):
    __tablename__ = "cases"
    id: Mapped[int] = mapped_column(primary_key=True)
    case_no: Mapped[str] = mapped_column(String(20), unique=True)
    title: Mapped[str] = mapped_column(String(150))
    description: Mapped[str] = mapped_column(Text, default="")
    category: Mapped[str] = mapped_column(String(30), default="Civil")
    case_type: Mapped[str] = mapped_column(String(30), default="")             # kind of proceeding: Suit, Petition, Appeal ...
    status: Mapped[str] = mapped_column(String(15), default="New")
    outcome: Mapped[str | None] = mapped_column(String(10), nullable=True)
    lawyer_id: Mapped[int] = mapped_column(ForeignKey("users.id"))
    client_id: Mapped[int] = mapped_column(ForeignKey("clients.id"))
    court_id: Mapped[int | None] = mapped_column(ForeignKey("courts.id"), nullable=True)
    court_name: Mapped[str] = mapped_column(String(120), default="")
    judge: Mapped[str] = mapped_column(String(100), default="")
    court_room: Mapped[str] = mapped_column(String(40), default="")
    notes: Mapped[str | None] = mapped_column(Text, nullable=True, default="")
    official_no: Mapped[str] = mapped_column(String(60), default="")              # the court's own case number
    opposite_party: Mapped[str] = mapped_column(String(150), default="")
    opposite_details: Mapped[str] = mapped_column(String(300), default="")
    filing_date: Mapped[dt.date | None] = mapped_column(Date, nullable=True)
    closing_date: Mapped[dt.date | None] = mapped_column(Date, nullable=True)
    outcome_details: Mapped[str] = mapped_column(String(1000), default="")        # what happened: the final result of the case
    legal_act: Mapped[str] = mapped_column(String(200), default="")                  # Act / Section the case is under
    confidentiality: Mapped[str] = mapped_column(String(12), default="Restricted")   # Public | Restricted | Confidential
    plaintiff: Mapped[str] = mapped_column(String(150), default="")
    defendant: Mapped[str] = mapped_column(String(150), default="")
    opp_phone: Mapped[str] = mapped_column(String(20), default="")
    opp_address: Mapped[str] = mapped_column(String(300), default="")
    opp_advocate: Mapped[str] = mapped_column(String(150), default="")
    remind_minutes: Mapped[int | None] = mapped_column(nullable=True)             # reminder time for this case: None = my default, 0 = off
    remind_client: Mapped[bool] = mapped_column(default=True)                      # also remind the client about this case
    is_archived: Mapped[bool] = mapped_column(default=False)                       # only finished cases can be archived
    final_outcome: Mapped[str | None] = mapped_column(String(20), nullable=True)   # Won | Lost | Partially Won | Settled | Withdrawn | Dismissed | Transferred | Other
    judgment_date: Mapped[dt.date | None] = mapped_column(Date, nullable=True)
    judgment_details: Mapped[str | None] = mapped_column(String(2000), nullable=True)
    judgment_doc_id: Mapped[int | None] = mapped_column(nullable=True)             # the uploaded judgment document
    appeal_status: Mapped[str | None] = mapped_column(String(20), nullable=True)
    closure_notes: Mapped[str | None] = mapped_column(String(1000), nullable=True)
    opened_at: Mapped[dt.datetime] = mapped_column(DateTime, default=now)
    updated_at: Mapped[dt.datetime] = mapped_column(DateTime, default=now, onupdate=now)

class Appointment(Base):
    __tablename__ = "appointments"
    id: Mapped[int] = mapped_column(primary_key=True)
    title: Mapped[str] = mapped_column(String(150))
    kind: Mapped[str] = mapped_column(String(15), default="meeting")  # meeting | hearing | deadline
    starts_at: Mapped[dt.datetime] = mapped_column(DateTime)
    ends_at: Mapped[dt.datetime] = mapped_column(DateTime)
    location: Mapped[str] = mapped_column(String(150), default="")
    lawyer_id: Mapped[int] = mapped_column(ForeignKey("users.id"))
    case_id: Mapped[int | None] = mapped_column(ForeignKey("cases.id"), nullable=True)
    client_id: Mapped[int | None] = mapped_column(ForeignKey("clients.id"), nullable=True)
    hearing_id: Mapped[int | None] = mapped_column(ForeignKey("court_hearings.id"), nullable=True)

class Hearing(Base):
    __tablename__ = "court_hearings"
    id: Mapped[int] = mapped_column(primary_key=True)
    case_id: Mapped[int] = mapped_column(ForeignKey("cases.id"), index=True)
    court_id: Mapped[int | None] = mapped_column(ForeignKey("courts.id"), nullable=True, index=True)
    hearing_at: Mapped[dt.datetime] = mapped_column(DateTime, index=True)
    room: Mapped[str] = mapped_column(String(40), default="")
    judge: Mapped[str] = mapped_column(String(100), default="")
    purpose: Mapped[str] = mapped_column(String(200), default="")
    notes: Mapped[str] = mapped_column(String(1000), default="")
    outcome: Mapped[str] = mapped_column(String(1000), default="")
    next_hearing_date: Mapped[dt.date | None] = mapped_column(Date, nullable=True)
    status: Mapped[str] = mapped_column(String(12), default="Scheduled")          # Scheduled | Completed | Postponed | Cancelled
    visible: Mapped[bool] = mapped_column(default=False)                          # shown to the client
    created_by: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True)
    created_at: Mapped[dt.datetime] = mapped_column(DateTime, default=dt.datetime.now)
    reason: Mapped[str] = mapped_column(String(500), default="")                  # why it was cancelled, postponed or moved
    changed_by: Mapped[str] = mapped_column(String(10), default="")               # who asked: Lawyer | Client | Court | Other
    previous_at: Mapped[dt.datetime | None] = mapped_column(DateTime, nullable=True)   # the time it was moved from
    reschedule_count: Mapped[int] = mapped_column(default=0)

class Payment(Base):
    __tablename__ = "payments"
    id: Mapped[int] = mapped_column(primary_key=True)
    case_id: Mapped[int] = mapped_column(ForeignKey("cases.id"))
    amount: Mapped[float] = mapped_column(Numeric(10, 2))
    status: Mapped[str] = mapped_column(String(10), default="pending")  # pending | partial | paid
    amount_paid: Mapped[float] = mapped_column(Numeric(10, 2), default=0)
    kind: Mapped[str] = mapped_column(String(20), default="Case fee")
    description: Mapped[str] = mapped_column(String(200), default="")
    due_date: Mapped[dt.date | None] = mapped_column(Date, nullable=True)
    receipt_no: Mapped[str] = mapped_column(String(20), default="")
    created_at: Mapped[dt.datetime | None] = mapped_column(DateTime, default=dt.datetime.now)
    paid_at: Mapped[dt.datetime | None] = mapped_column(DateTime, nullable=True)
    method: Mapped[str] = mapped_column(String(20), default="")                      # how the latest payment was made (all payments are offline)
    reference: Mapped[str] = mapped_column(String(60), default="")                   # cheque no., UPI reference, transaction id
    claim_amount: Mapped[float | None] = mapped_column(Numeric(10, 2), nullable=True)   # the client says "I have paid this", waiting for the lawyer
    claim_method: Mapped[str] = mapped_column(String(20), default="")
    claim_ref: Mapped[str] = mapped_column(String(60), default="")
    claim_at: Mapped[dt.datetime | None] = mapped_column(DateTime, nullable=True)

class Document(Base):
    __tablename__ = "documents"
    id: Mapped[int] = mapped_column(primary_key=True)
    lawyer_id: Mapped[int] = mapped_column(ForeignKey("users.id"))
    case_id: Mapped[int] = mapped_column(ForeignKey("cases.id"))
    name: Mapped[str] = mapped_column(String(200))
    category: Mapped[str] = mapped_column(String(30))
    status: Mapped[str] = mapped_column(String(15), default="Uploaded")
    stored_name: Mapped[str] = mapped_column(String(80))
    size: Mapped[int] = mapped_column(default=0)
    shared: Mapped[bool] = mapped_column(default=False)
    remarks: Mapped[str] = mapped_column(String(300), default="")                  # why a document was rejected
    checklist_id: Mapped[int | None] = mapped_column(ForeignKey("case_checklist.id"), nullable=True)
    uploaded_by: Mapped[str | None] = mapped_column(String(10), nullable=True)      # client | lawyer
    uploaded_at: Mapped[dt.datetime] = mapped_column(DateTime, default=now)
    reviewed_by: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True)      # the lawyer who reviewed it
    reviewed_at: Mapped[dt.datetime | None] = mapped_column(DateTime, nullable=True)

class Consultation(Base):
    __tablename__ = "consultations"
    id: Mapped[int] = mapped_column(primary_key=True)
    client_id: Mapped[int] = mapped_column(ForeignKey("clients.id"))
    lawyer_id: Mapped[int] = mapped_column(ForeignKey("users.id"))
    preferred_at: Mapped[dt.datetime] = mapped_column(DateTime)
    note: Mapped[str] = mapped_column(Text, default="")
    status: Mapped[str] = mapped_column(String(10), default="Pending")  # Pending | Accepted | Rejected
    meeting_link: Mapped[str] = mapped_column(String(255), default="")
    mode: Mapped[str] = mapped_column(String(10), default="online")        # online | office | phone
    case_id: Mapped[int | None] = mapped_column(ForeignKey("cases.id"), nullable=True)
    created_at: Mapped[dt.datetime] = mapped_column(DateTime, default=now)

class Notification(Base):
    __tablename__ = "notifications"
    id: Mapped[int] = mapped_column(primary_key=True)
    user_id: Mapped[int] = mapped_column(ForeignKey("users.id"), index=True)
    kind: Mapped[str] = mapped_column(String(20))
    title: Mapped[str] = mapped_column(String(150))
    message: Mapped[str] = mapped_column(String(300), default="")
    dedupe_key: Mapped[str] = mapped_column(String(80), default="")
    link: Mapped[str | None] = mapped_column(String(200), nullable=True)           # the page this notification opens
    is_read: Mapped[bool] = mapped_column(default=False)
    created_at: Mapped[dt.datetime] = mapped_column(DateTime, default=dt.datetime.now)

class ReminderPref(Base):
    __tablename__ = "reminder_prefs"
    user_id: Mapped[int] = mapped_column(ForeignKey("users.id"), primary_key=True)
    lead_minutes: Mapped[int] = mapped_column(default=60)
    email_on: Mapped[bool] = mapped_column(default=False)

class Message(Base):
    __tablename__ = "messages"
    id: Mapped[int] = mapped_column(primary_key=True)
    client_id: Mapped[int] = mapped_column(ForeignKey("clients.id"), index=True)
    sender_id: Mapped[int] = mapped_column(ForeignKey("users.id"))
    body: Mapped[str] = mapped_column(Text, default="")
    doc_id: Mapped[int | None] = mapped_column(ForeignKey("documents.id"), nullable=True)
    created_at: Mapped[dt.datetime] = mapped_column(DateTime, default=dt.datetime.now)
    read_at: Mapped[dt.datetime | None] = mapped_column(DateTime, nullable=True)

class Activity(Base):
    __tablename__ = "case_activities"
    id: Mapped[int] = mapped_column(primary_key=True)
    case_id: Mapped[int] = mapped_column(ForeignKey("cases.id"), index=True)
    kind: Mapped[str] = mapped_column(String(10))  # Update | Hearing | Task | Status
    title: Mapped[str] = mapped_column(String(150))
    details: Mapped[str] = mapped_column(String(500), default="")
    event_at: Mapped[dt.datetime | None] = mapped_column(DateTime, nullable=True)
    done: Mapped[bool] = mapped_column(default=False)
    visible: Mapped[bool] = mapped_column(default=False)
    created_at: Mapped[dt.datetime] = mapped_column(DateTime, default=dt.datetime.now)

class CaseVersion(Base):
    __tablename__ = "case_versions"
    id: Mapped[int] = mapped_column(primary_key=True)
    case_id: Mapped[int] = mapped_column(ForeignKey("cases.id"), index=True)
    version_no: Mapped[int] = mapped_column(default=1)
    changed_by: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True)
    changed_at: Mapped[dt.datetime] = mapped_column(DateTime, default=dt.datetime.now)
    changes: Mapped[str] = mapped_column(Text, default="[]")     # JSON list of {field, old, new}

class Availability(Base):
    __tablename__ = "availability"
    id: Mapped[int] = mapped_column(primary_key=True)
    lawyer_id: Mapped[int] = mapped_column(ForeignKey("users.id"), index=True)
    weekday: Mapped[int]
    start: Mapped[str] = mapped_column(String(5))
    end: Mapped[str] = mapped_column(String(5))

class PasswordReset(Base):
    __tablename__ = "password_resets"
    id: Mapped[int] = mapped_column(primary_key=True)
    user_id: Mapped[int] = mapped_column(ForeignKey("users.id"), index=True)
    token_hash: Mapped[str] = mapped_column(String(64), index=True)
    expires_at: Mapped[dt.datetime] = mapped_column(DateTime)
    used: Mapped[bool] = mapped_column(default=False)
    created_at: Mapped[dt.datetime] = mapped_column(DateTime, default=dt.datetime.now)

class CaseDeadline(Base):
    __tablename__ = "case_deadlines"
    id: Mapped[int] = mapped_column(primary_key=True)
    case_id: Mapped[int] = mapped_column(ForeignKey("cases.id"), index=True)
    title: Mapped[str] = mapped_column(String(150))
    description: Mapped[str] = mapped_column(String(500), default="")
    due_date: Mapped[dt.date] = mapped_column(Date, index=True)
    assigned_to: Mapped[str] = mapped_column(String(10), default="lawyer")       # lawyer | client
    status: Mapped[str] = mapped_column(String(15), default="Pending")           # Pending | In Progress | Completed (Overdue is worked out from the date)
    completed_at: Mapped[dt.datetime | None] = mapped_column(DateTime, nullable=True)
    created_by: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True)
    created_at: Mapped[dt.datetime] = mapped_column(DateTime, default=dt.datetime.now)

class ChecklistItem(Base):
    __tablename__ = "case_checklist"
    id: Mapped[int] = mapped_column(primary_key=True)
    case_id: Mapped[int] = mapped_column(ForeignKey("cases.id"), index=True)
    name: Mapped[str] = mapped_column(String(120))
    category: Mapped[str] = mapped_column(String(30), default="Other")
    required: Mapped[bool] = mapped_column(default=True)
    note: Mapped[str] = mapped_column(String(300), default="")
    created_at: Mapped[dt.datetime] = mapped_column(DateTime, default=dt.datetime.now)

class CaseExpense(Base):
    __tablename__ = "case_expenses"
    id: Mapped[int] = mapped_column(primary_key=True)
    case_id: Mapped[int] = mapped_column(ForeignKey("cases.id"), index=True)
    category: Mapped[str] = mapped_column(String(40))
    description: Mapped[str] = mapped_column(String(200))
    amount: Mapped[float] = mapped_column(Numeric(10, 2))
    expense_date: Mapped[dt.date] = mapped_column(Date)
    status: Mapped[str] = mapped_column(String(10), default="Pending")           # Paid | Pending
    notes: Mapped[str] = mapped_column(String(300), default="")
    created_by: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True)
    created_at: Mapped[dt.datetime] = mapped_column(DateTime, default=dt.datetime.now)

class CaseProgress(Base):
    """One progress update on a case. A stage counts as completed only when an update says so."""
    __tablename__ = "case_progress"
    id: Mapped[int] = mapped_column(primary_key=True)
    case_id: Mapped[int] = mapped_column(ForeignKey("cases.id"), index=True)
    stage: Mapped[str] = mapped_column(String(30))
    stage_status: Mapped[str] = mapped_column(String(12), default="In Progress")      # In Progress | Completed
    update_date: Mapped[dt.date] = mapped_column(Date)
    description: Mapped[str] = mapped_column(String(1000), default="")
    next_action: Mapped[str] = mapped_column(String(300), default="")
    next_action_date: Mapped[dt.date | None] = mapped_column(Date, nullable=True)
    voided: Mapped[bool] = mapped_column(default=False)                              # set when the closing entry is undone by a reopen
    created_by: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True)
    created_at: Mapped[dt.datetime] = mapped_column(DateTime, default=dt.datetime.now)
    updated_at: Mapped[dt.datetime | None] = mapped_column(DateTime, nullable=True)

class CaseProgressHistory(Base):
    """What an update looked like before each edit, so corrections never erase the original."""
    __tablename__ = "case_progress_history"
    id: Mapped[int] = mapped_column(primary_key=True)
    progress_id: Mapped[int] = mapped_column(ForeignKey("case_progress.id"), index=True)
    changed_by: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True)
    changed_at: Mapped[dt.datetime] = mapped_column(DateTime, default=dt.datetime.now)
    before: Mapped[str] = mapped_column(Text, default="")                              # JSON of the old values

class RecoveryCode(Base):
    __tablename__ = "recovery_codes"
    id: Mapped[int] = mapped_column(primary_key=True)
    user_id: Mapped[int] = mapped_column(ForeignKey("users.id"), index=True)
    code_hash: Mapped[str] = mapped_column(String(64), index=True)
    used: Mapped[bool] = mapped_column(default=False)
    created_at: Mapped[dt.datetime] = mapped_column(DateTime, default=dt.datetime.now)

class AuditLog(Base):
    __tablename__ = "audit_log"
    id: Mapped[int] = mapped_column(primary_key=True)
    user_id: Mapped[int | None] = mapped_column(ForeignKey("users.id"), nullable=True, index=True)
    action: Mapped[str] = mapped_column(String(30), index=True)
    detail: Mapped[str] = mapped_column(String(200), default="")
    created_at: Mapped[dt.datetime] = mapped_column(DateTime, default=dt.datetime.now, index=True)

class DocRequest(Base):
    __tablename__ = "doc_requests"
    id: Mapped[int] = mapped_column(primary_key=True)
    case_id: Mapped[int] = mapped_column(ForeignKey("cases.id"), index=True)
    category: Mapped[str] = mapped_column(String(30))
    note: Mapped[str] = mapped_column(String(300), default="")
    due_date: Mapped[dt.date] = mapped_column(Date)
    created_at: Mapped[dt.datetime] = mapped_column(DateTime, default=now)

def ensure_columns():
    """Tiny auto-migration: add columns that the models define but an older database does not have yet."""
    try:
        insp = inspect(engine)
        q = engine.dialect.identifier_preparer.quote
        for table in Base.metadata.sorted_tables:
            if not insp.has_table(table.name): continue
            have = {c["name"] for c in insp.get_columns(table.name)}
            for col in table.columns:
                if col.name in have: continue
                ddl = f"ALTER TABLE {q(table.name)} ADD COLUMN {q(col.name)} {col.type.compile(engine.dialect)}"
                dflt = col.default.arg if (col.default is not None and getattr(col.default, "is_scalar", False)) else None
                if isinstance(col.type, Text) or dflt is None: ddl += " NULL"
                elif isinstance(dflt, bool): ddl += f" NOT NULL DEFAULT {int(dflt)}"
                elif isinstance(dflt, (int, float)): ddl += f" NOT NULL DEFAULT {dflt}"
                else: ddl += " NOT NULL DEFAULT '" + str(dflt).replace("'", "''") + "'"
                try:
                    with engine.begin() as conn: conn.execute(text(ddl))
                    print(f"Database updated: added {table.name}.{col.name}")
                except Exception as e:
                    print(f"Could not add {table.name}.{col.name}: {e}")
    except Exception as e:
        print("Column check skipped:", e)

try:
    Base.metadata.create_all(engine)
except Exception as e:
    msg = str(e).lower()
    if "2003" in msg or "refused" in msg:
        hint = "MySQL is not running. Open the XAMPP Control Panel and click Start next to MySQL, then run uvicorn again."
    elif "1049" in msg or "unknown database" in msg:
        hint = "The database does not exist. In phpMyAdmin create an empty database named jurisnova."
    elif "1045" in msg or "access denied" in msg:
        hint = "MySQL rejected the username or password. Check DATABASE_URL in your .env file."
    else:
        hint = "Could not set up the database. Check DATABASE_URL in your .env file. Details: " + str(e)[:300]
    raise SystemExit("\n\n*** DATABASE ERROR: " + hint + "\n")
ensure_columns()

def relax_obsolete_columns():
    """Old databases may keep columns that the models no longer have. If they are NOT NULL
    with no default, every insert fails, so make them nullable."""
    try:
        insp = inspect(engine)
        q = engine.dialect.identifier_preparer.quote
        for table in Base.metadata.sorted_tables:
            if not insp.has_table(table.name): continue
            known = {c.name for c in table.columns}
            for c in insp.get_columns(table.name):
                if c["name"] in known or c.get("nullable", True) or c.get("default") is not None or c.get("autoincrement"):
                    continue
                try:
                    with engine.begin() as conn:
                        conn.execute(text(f"ALTER TABLE {q(table.name)} MODIFY {q(c['name'])} {c['type'].compile(engine.dialect)} NULL"))
                    print(f"Database updated: {table.name}.{c['name']} is now nullable")
                except Exception as e:
                    print(f"Could not relax {table.name}.{c['name']}: {e}")
    except Exception as e:
        print("Obsolete-column check skipped:", e)
relax_obsolete_columns()

def drop_priority_columns():
    """Priority was removed from JurisNova. Drop the old columns (once) so inserts never depend on them."""
    try:
        insp = inspect(engine)
        q = engine.dialect.identifier_preparer.quote
        for table in ("cases", "appointments", "case_deadlines"):
            if insp.has_table(table) and "priority" in {c["name"] for c in insp.get_columns(table)}:
                with engine.begin() as conn: conn.execute(text(f"ALTER TABLE {q(table)} DROP COLUMN priority"))
                print(f"Database updated: removed {table}.priority")
    except Exception as e:
        print("Clean-up of old columns skipped:", e)
drop_priority_columns()

def ensure_updates():
    """One-time data fixes that are safe to repeat on every start."""
    try:
        with engine.begin() as conn:
            conn.execute(text("UPDATE payments SET amount_paid = amount WHERE status = 'paid' AND (amount_paid IS NULL OR amount_paid = 0)"))
            conn.execute(text("UPDATE case_deadlines SET assigned_to = 'lawyer' WHERE assigned_to IS NULL OR assigned_to = ''"))
        if not DB_URL.startswith("sqlite"):                  # 'In Progress' is longer than the old 10-character column
            with engine.begin() as conn:
                conn.execute(text("ALTER TABLE case_deadlines MODIFY status VARCHAR(15) NOT NULL DEFAULT 'Pending'"))
    except Exception as e:
        print("Update check skipped:", e)
ensure_updates()

app = FastAPI(title="JurisNova")
oauth = OAuth2PasswordBearer(tokenUrl="/api/auth/login")

# ======================= HELPERS =======================
def db():
    with SessionLocal() as s: yield s

def hash_pw(p): return bcrypt.hashpw(p.encode(), bcrypt.gensalt()).decode()

def current_user(token: str = Depends(oauth), s: Session = Depends(db)) -> User:
    try:
        uid = jwt.decode(token, SECRET, algorithms=["HS256"])["sub"]
    except jwt.PyJWTError:
        raise HTTPException(401, "Invalid or expired token")
    u = s.get(User, int(uid))
    if not u or not u.is_active: raise HTTPException(401, "Account unavailable")
    return u

def require(*roles):
    def dep(u: User = Depends(current_user)):
        if u.role not in roles: raise HTTPException(403, "Access denied")
        return u
    return dep

def log(s, user_id, action, detail=""):
    s.add(AuditLog(user_id=user_id, action=action, detail=detail[:200]))

def my_client(u, s):
    return s.query(Client).filter_by(user_id=u.id).first()

def find_clash(s, lawyer_id, start, end):
    return s.query(Appointment).filter(Appointment.lawyer_id == lawyer_id,
           Appointment.starts_at < end, Appointment.ends_at > start).first()

def send_email(to, subject, body):
    host = os.getenv("SMTP_HOST")
    if not host: return
    try:
        m = EmailMessage()
        m["From"] = os.getenv("SMTP_FROM") or os.getenv("SMTP_USER"); m["To"] = to; m["Subject"] = subject
        m.set_content(body)
        with smtplib.SMTP(host, int(os.getenv("SMTP_PORT", "587")), timeout=15) as srv:
            srv.starttls(); srv.login(os.getenv("SMTP_USER"), os.getenv("SMTP_PASS")); srv.send_message(m)
    except Exception as e:
        print("Email failed:", e)

def notify(s, user_id, kind, title, message="", key="", link=""):
    if key and s.query(Notification.id).filter_by(user_id=user_id, dedupe_key=key).first(): return
    s.add(Notification(user_id=user_id, kind=kind, title=title, message=message, dedupe_key=key, link=link or None))
    pref, u = s.get(ReminderPref, user_id), s.get(User, user_id)
    if pref and pref.email_on and u:
        threading.Thread(target=send_email, args=(u.email, "JurisNova: " + title, message or title), daemon=True).start()

# ======================= AUTH =======================
PRACTICE_AREAS = ["Civil", "Criminal", "Property", "Family", "Consumer", "Cybercrime", "Corporate", "Employment"]

def norm_bar(x): return "".join(str(x).split()).upper()

def bar_taken(s, bar_no, exclude_id=None):
    q = s.query(User.id).filter(User.role == "lawyer", func.upper(func.replace(User.bar_no, " ", "")) == norm_bar(bar_no))
    if exclude_id: q = q.filter(User.id != exclude_id)
    return q.first() is not None

def clean_areas(txt):
    items = [a.strip() for a in (txt or "").split(",") if a.strip()]
    bad = [a for a in items if a not in PRACTICE_AREAS]
    if bad: raise HTTPException(422, "Unknown practice area: " + bad[0])
    return ", ".join(dict.fromkeys(items))

SEC_QUESTIONS = ["What was the name of your first school?", "In which city or town were you born?",
                 "What was the name of your first pet?", "What is your mother's maiden name?",
                 "What was the make of your first vehicle?", "What is the name of your childhood best friend?"]

def norm_ans(x): return "".join(str(x).lower().split())
def phone_tail(x): return "".join(ch for ch in str(x) if ch.isdigit())[-10:]      # ignores +91, spaces and dashes

@app.get("/api/auth/demo")
def demo_accounts(s: Session = Depends(db)):
    """Lets the login page offer one-click demo sign-in. Only when SEED_DEMO=1 and the demo accounts exist."""
    if os.getenv("SEED_DEMO", "0") != "1": return {"enabled": False}
    try: import sample_data
    except Exception: return {"enabled": False}
    out = []
    for role, email in (("lawyer", sample_data.LAWYER_EMAIL), ("client", sample_data.CLIENT_EMAIL)):
        u = s.query(User).filter_by(email=email).first()
        if u: out.append(dict(role=role, name=u.name, email=u.email))
    return dict(enabled=bool(out), password=sample_data.PASSWORD, accounts=out) if out else {"enabled": False}

@app.get("/api/auth/security-questions")
def security_questions(): return SEC_QUESTIONS

RC_ALPHABET = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"        # no 0/O/1/I, so codes are easy to read and type

def rc_hash(code, key=None):
    return hmac.new((key or SECRET).encode(), code.replace("-", "").replace(" ", "").upper().encode(), hashlib.sha256).hexdigest()

def rc_hashes(code):
    """Accepted hashes for a code. Codes created while no SECRET_KEY was set were hashed with the old default, so they stay valid."""
    return [rc_hash(code)] + ([rc_hash(code, "dev")] if SECRET_SOURCE != "env" else [])

def make_recovery_codes(s, u, n=8):
    """Replace the user's unused codes with n fresh single-use codes (shown to the user once)."""
    s.query(RecoveryCode).filter_by(user_id=u.id, used=False).delete(synchronize_session=False)
    codes = []
    for _ in range(n):
        raw = "".join(secrets.choice(RC_ALPHABET) for _ in range(12))
        codes.append(f"{raw[:4]}-{raw[4:8]}-{raw[8:]}")
        s.add(RecoveryCode(user_id=u.id, code_hash=rc_hash(raw)))
    return codes

class Register(BaseModel):
    name: str = Field(min_length=2, max_length=100)
    email: str = Field(pattern=r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
    password: str = Field(min_length=8, max_length=72)
    phone: str = Field(default="", pattern=r"^[0-9+\-\s]{0,20}$")
    role: str = Field(pattern="^(lawyer|client)$")
    sec_q: str = Field(default="", max_length=120)
    sec_a: str = Field(default="", max_length=100)
    # lawyer-only details
    bar_no: str = Field(default="", pattern=r"^[A-Za-z0-9/\-\s.]{0,40}$")
    firm: str = Field(default="", max_length=120)
    city: str = Field(default="", max_length=80)
    years_exp: int | None = Field(default=None, ge=0, le=70)
    practice_areas: str = Field(default="", max_length=200)
    office_address: str = Field(default="", max_length=200)

@app.post("/api/auth/register", status_code=201)
def register(d: Register, s: Session = Depends(db)):
    if s.query(User).filter_by(email=d.email.lower()).first():
        raise HTTPException(409, "Email already registered")
    if len(phone_tail(d.phone)) < 7: raise HTTPException(422, "Enter your phone number")
    if d.sec_q not in SEC_QUESTIONS or len(norm_ans(d.sec_a)) < 3:
        raise HTTPException(422, "Choose a security question and answer it (at least 3 characters)")
    extra = {}
    if d.role == "lawyer":
        if len(norm_bar(d.bar_no)) < 4: raise HTTPException(422, "Enter your Bar Council enrollment number")
        if not d.city.strip(): raise HTTPException(422, "Enter your city")
        if bar_taken(s, d.bar_no): raise HTTPException(409, "This enrollment number is already registered")
        extra = dict(bar_no=d.bar_no.strip(), firm=d.firm.strip(), city=d.city.strip(), years_exp=d.years_exp,
                     practice_areas=clean_areas(d.practice_areas), office_address=d.office_address.strip())
    extra.update(sec_q=d.sec_q, sec_a_hash=hash_pw(norm_ans(d.sec_a)))
    u = User(name=d.name.strip(), email=d.email.lower(), phone=d.phone.strip(),
             password_hash=hash_pw(d.password), role=d.role, **extra)
    s.add(u); s.flush()
    if d.role == "client":
        s.query(Client).filter(func.lower(Client.email) == d.email.lower(), Client.user_id.is_(None)) \
            .update({"user_id": u.id}, synchronize_session=False)
    log(s, u.id, "register", u.role)
    codes = make_recovery_codes(s, u)
    if d.role == "lawyer":
        for a in s.query(User).filter_by(role="admin"):
            notify(s, a.id, "admin", "New lawyer awaiting verification", f"{u.name} · enrollment {u.bar_no} · {u.city}")
    s.commit(); return {"ok": True, "recovery_codes": codes}

LOCK_AFTER, LOCK_MINUTES = 5, 15           # 5 wrong passwords for one email locks sign-in for that email for 15 minutes

@app.post("/api/auth/login")
def login(f: OAuth2PasswordRequestForm = Depends(), s: Session = Depends(db)):
    who = f.username.strip().lower()[:100]
    recent = s.query(func.count(AuditLog.id)).filter(AuditLog.action == "login_failed", func.lower(AuditLog.detail) == who,
                                                     AuditLog.created_at >= dt.datetime.now() - dt.timedelta(minutes=LOCK_MINUTES)).scalar() or 0
    if recent >= LOCK_AFTER:                    # stops password guessing; the lock ends by itself
        raise HTTPException(429, f"Too many failed sign-in attempts. Please try again in {LOCK_MINUTES} minutes.")
    u = s.query(User).filter_by(email=f.username.lower()).first()
    if not u or not bcrypt.checkpw(f.password.encode(), u.password_hash.encode()):
        log(s, None, "login_failed", f.username[:100]); s.commit()
        raise HTTPException(401, "Incorrect email or password")
    if not u.is_active:
        raise HTTPException(403, "This account has been disabled. Please contact the administrator.")
    u.last_login = dt.datetime.now(); log(s, u.id, "login", u.role); s.commit()
    token = jwt.encode({"sub": str(u.id), "exp": now() + dt.timedelta(hours=8)}, SECRET)
    return {"id": u.id, "access_token": token, "role": u.role, "name": u.name, "email": u.email, "verified": bool(u.verified)}

# ---------- Profile, password change & recovery ----------
class ProfileIn(BaseModel):
    name: str = Field(min_length=2, max_length=100)
    phone: str = Field(default="", pattern=r"^[0-9+\-\s]{0,20}$")
    # lawyer-only details (ignored for other roles)
    bar_no: str = Field(default="", pattern=r"^[A-Za-z0-9/\-\s.]{0,40}$")
    firm: str = Field(default="", max_length=120)
    city: str = Field(default="", max_length=80)
    years_exp: int | None = Field(default=None, ge=0, le=70)
    practice_areas: str = Field(default="", max_length=200)
    office_address: str = Field(default="", max_length=200)
    qualifications: str = Field(default="", max_length=300)
    consultation_fee: float | None = Field(default=None, ge=0, le=1000000)

class PwChange(BaseModel):
    current: str
    new: str = Field(min_length=8, max_length=72)

class Forgot(BaseModel):
    email: str

class Reset(BaseModel):
    token: str = Field(min_length=20, max_length=100)
    new_password: str = Field(min_length=8, max_length=72)

@app.get("/api/me")
def get_me(u: User = Depends(current_user)):
    return dict(id=u.id, name=u.name, email=u.email, phone=u.phone, role=u.role, joined=u.created_at.strftime("%b %d, %Y"),
                bar_no=u.bar_no, firm=u.firm, city=u.city, years_exp=u.years_exp,
                practice_areas=u.practice_areas, office_address=u.office_address,
                qualifications=u.qualifications,
                consultation_fee=float(u.consultation_fee) if u.consultation_fee is not None else None,
                has_security=bool(u.sec_a_hash), sec_q=u.sec_q)

@app.put("/api/me")
def update_me(d: ProfileIn, u: User = Depends(current_user), s: Session = Depends(db)):
    changed = [x for x, a, b in (("name", u.name, d.name.strip()), ("phone", u.phone, d.phone.strip())) if (a or "") != (b or "")]
    u.name, u.phone = d.name.strip(), d.phone.strip()
    if changed and u.role == "client":                         # a client changing their own details is part of the case history too
        for cl_ in s.query(Client).filter_by(user_id=u.id): log(s, u.id, "client_profile_edit", f"client:{cl_.id} - the client changed their own {', '.join(changed)}")
    if u.role == "lawyer":
        if d.bar_no.strip() and not u.bar_no:                 # the enrollment number can be set once, then it is locked
            if len(norm_bar(d.bar_no)) < 4: raise HTTPException(422, "Enter a valid enrollment number")
            if bar_taken(s, d.bar_no, u.id): raise HTTPException(409, "This enrollment number is already registered")
            u.bar_no = d.bar_no.strip()
        fs = d.model_fields_set                                # only fields the page actually sent are changed
        if "firm" in fs: u.firm = d.firm.strip()
        if "city" in fs: u.city = d.city.strip()
        if "years_exp" in fs: u.years_exp = d.years_exp
        if "practice_areas" in fs: u.practice_areas = clean_areas(d.practice_areas)
        if "office_address" in fs: u.office_address = d.office_address.strip()
        if "qualifications" in fs: u.qualifications = d.qualifications.strip()
        if "consultation_fee" in fs: u.consultation_fee = d.consultation_fee
    s.commit(); return {"name": u.name}

@app.post("/api/me/password")
def change_password(d: PwChange, u: User = Depends(current_user), s: Session = Depends(db)):
    if not bcrypt.checkpw(d.current.encode(), u.password_hash.encode()):
        raise HTTPException(400, "Current password is incorrect")
    u.password_hash = hash_pw(d.new); s.commit(); return {"ok": True}

def reset_link_for(s, u):
    raw = secrets.token_urlsafe(32)
    s.add(PasswordReset(user_id=u.id, token_hash=hashlib.sha256(raw.encode()).hexdigest(),
                        expires_at=dt.datetime.now() + dt.timedelta(minutes=30)))
    return f"{os.getenv('APP_URL', 'http://127.0.0.1:8000')}/static/login.html?reset={raw}"

@app.post("/api/auth/forgot")
def forgot(d: Forgot, s: Session = Depends(db)):
    generic = {"message": "If that email is registered, a reset link has been sent."}
    u = s.query(User).filter_by(email=d.email.strip().lower()).first()
    if not u: return generic
    if s.query(PasswordReset).filter(PasswordReset.user_id == u.id,
            PasswordReset.created_at > dt.datetime.now() - dt.timedelta(seconds=60)).first():
        return generic
    link = reset_link_for(s, u); s.commit()
    if os.getenv("SMTP_HOST"):
        threading.Thread(target=send_email, daemon=True, args=(u.email, "Reset your JurisNova password",
            f"Hello {u.name},\n\nUse this link to set a new password (valid for 30 minutes):\n{link}\n\n"
            "If you didn't ask for this, you can ignore this email.")).start()
    else:
        print("\nPASSWORD RESET LINK (dev mode, SMTP not configured):", link, "\n")
    return generic

@app.post("/api/auth/reset")
def reset_password(d: Reset, s: Session = Depends(db)):
    r = s.query(PasswordReset).filter_by(token_hash=hashlib.sha256(d.token.encode()).hexdigest(), used=False).first()
    if not r or r.expires_at < dt.datetime.now():
        raise HTTPException(400, "This reset link is invalid or has expired")
    u = s.get(User, r.user_id); u.password_hash = hash_pw(d.new_password)
    s.query(PasswordReset).filter_by(user_id=u.id, used=False).update({"used": True})
    s.commit(); return {"ok": True}

# ---------- Reset with a recovery code (no email needed) ----------
_recover_fails = {}                                     # email -> recent failure times (in memory; resets on restart)

class Recover(BaseModel):
    email: str
    code: str = Field(min_length=8, max_length=24)
    new_password: str = Field(min_length=8, max_length=72)

def check_recovery(s, email, code):
    """Shared by the check and reset steps: throttle, then find a matching unused code."""
    key, t = email.strip().lower(), dt.datetime.now()
    fails = [x for x in _recover_fails.get(key, []) if t - x < dt.timedelta(minutes=15)]
    if len(fails) >= 5: raise HTTPException(429, "Too many attempts. Try again in 15 minutes.")
    u = s.query(User).filter_by(email=key).first()
    rc = s.query(RecoveryCode).filter(RecoveryCode.user_id == u.id, RecoveryCode.code_hash.in_(rc_hashes(code)), RecoveryCode.used == False).first() if u else None
    if not rc or not u.is_active:
        _recover_fails[key] = fails + [t]
        log(s, u.id if u else None, "recover_failed", key); s.commit()
        raise HTTPException(400, "Invalid email or recovery code")
    return u, rc, key

class RecoverCheck(BaseModel):
    email: str
    code: str = Field(min_length=8, max_length=24)

@app.post("/api/auth/recover/check")                    # step 1: is this email + code valid? (the code is not used up yet)
def recover_check(d: RecoverCheck, s: Session = Depends(db)):
    check_recovery(s, d.email, d.code)
    return {"ok": True}

@app.post("/api/auth/recover")                          # step 2: set the new password and use up the code
def recover(d: Recover, s: Session = Depends(db)):
    u, rc, key = check_recovery(s, d.email, d.code)
    rc.used = True; u.password_hash = hash_pw(d.new_password)
    _recover_fails.pop(key, None)
    log(s, u.id, "recover_ok", "recovery code used"); s.commit()
    return {"ok": True, "codes_left": s.query(func.count(RecoveryCode.id)).filter_by(user_id=u.id, used=False).scalar()}

class DetailsIn(BaseModel):
    email: str
    phone: str = Field(max_length=20)
    question: str = Field(max_length=120)
    answer: str = Field(max_length=100)
    bar_no: str = Field(default="", max_length=40)

@app.post("/api/auth/recover/details")                  # verify with registered details -> one-time reset token
def recover_details(d: DetailsIn, s: Session = Depends(db)):
    key, t = d.email.strip().lower(), dt.datetime.now()
    fails = [x for x in _recover_fails.get(key, []) if t - x < dt.timedelta(minutes=15)]
    if len(fails) >= 5: raise HTTPException(429, "Too many attempts. Try again in 15 minutes.")
    u = s.query(User).filter_by(email=key).first()
    ok = bool(u and u.is_active and u.sec_a_hash and u.sec_q == d.question and len(phone_tail(u.phone)) >= 7
              and phone_tail(u.phone) == phone_tail(d.phone)
              and bcrypt.checkpw(norm_ans(d.answer).encode(), u.sec_a_hash.encode())
              and (u.role != "lawyer" or not u.bar_no or norm_bar(u.bar_no) == norm_bar(d.bar_no)))
    if not ok:                                          # one generic answer, so nothing is revealed about which detail was wrong
        _recover_fails[key] = fails + [t]
        log(s, u.id if u else None, "recover_failed", key); s.commit()
        raise HTTPException(400, "Those details did not match our records")
    raw = secrets.token_urlsafe(32)
    s.add(PasswordReset(user_id=u.id, token_hash=hashlib.sha256(raw.encode()).hexdigest(),
                        expires_at=dt.datetime.now() + dt.timedelta(minutes=10)))
    _recover_fails.pop(key, None)
    log(s, u.id, "recover_details_ok", "verified with registered details"); s.commit()
    return {"token": raw}

class SecIn(BaseModel):
    password: str
    question: str = Field(max_length=120)
    answer: str = Field(min_length=3, max_length=100)

@app.put("/api/me/security")
def set_security(d: SecIn, u: User = Depends(current_user), s: Session = Depends(db)):
    if not bcrypt.checkpw(d.password.encode(), u.password_hash.encode()): raise HTTPException(400, "Password is incorrect")
    if d.question not in SEC_QUESTIONS or len(norm_ans(d.answer)) < 3: raise HTTPException(422, "Choose a question and an answer of at least 3 characters")
    u.sec_q, u.sec_a_hash = d.question, hash_pw(norm_ans(d.answer))
    log(s, u.id, "security_set", ""); s.commit(); return {"ok": True}

class RegenIn(BaseModel):
    password: str

@app.get("/api/me/recovery-codes")
def rc_status(u: User = Depends(current_user), s: Session = Depends(db)):
    return {"remaining": s.query(func.count(RecoveryCode.id)).filter_by(user_id=u.id, used=False).scalar()}

@app.post("/api/me/recovery-codes")
def rc_regen(d: RegenIn, u: User = Depends(current_user), s: Session = Depends(db)):
    if not bcrypt.checkpw(d.password.encode(), u.password_hash.encode()):
        raise HTTPException(400, "Password is incorrect")
    codes = make_recovery_codes(s, u); log(s, u.id, "recovery_regen", ""); s.commit()
    return {"codes": codes}

# ======================= CLIENTS =======================
class ClientIn(BaseModel):
    name: str = Field(min_length=2, max_length=100)
    phone: str = Field(default="", pattern=r"^[0-9+\-\s]{0,20}$")
    email: str = Field(default="", max_length=120, pattern=r"^$|^[^@\s]+@[^@\s]+\.[^@\s]+$")
    address: str = Field(default="", max_length=300)
    notes: str = Field(default="", max_length=1000)
    force: bool = False                                  # confirms that a second client with the same name is really a different person

def link_client_user(s, c):
    cu = s.query(User).filter(func.lower(User.email) == c.email.lower(), User.role == "client").first() if c.email else None
    c.user_id = cu.id if cu else None

def lawyer_client(client_id, u, s):
    cl = s.query(Client).filter_by(id=client_id, lawyer_id=u.id).first()
    if not cl: raise HTTPException(404, "Client not found")
    return cl

def client_query(s, u, q="", archived=0):
    qs = s.query(Client).filter(Client.lawyer_id == u.id)
    if archived == 0: qs = qs.filter(Client.is_archived == False)      # 0 = active, 1 = archived, 2 = everyone
    elif archived == 1: qs = qs.filter(Client.is_archived == True)
    q = q.strip()
    if q:
        like = f"%{q}%"
        qs = qs.filter(Client.name.like(like) | Client.phone.like(like) | Client.email.like(like)
                       | (Client.id == (int(q) if q.isdigit() else -1)))
    return qs

def client_row(c):
    return dict(id=c.id, code=client_code(c.id), name=c.name, phone=c.phone, email=c.email, portal=bool(c.user_id), user_id=c.user_id, archived=c.is_archived,
                address=c.address or "", registered=c.created_at.strftime("%d %b %Y") if c.created_at else "")

@app.get("/api/clients")                                  # plain list, used by dropdowns on other pages
def clients(q: str = "", archived: int = 0, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    return [client_row(c) for c in client_query(s, u, q, archived).order_by(Client.name)]

@app.get("/api/clients/search")                           # Clients page: search + pagination
def clients_search(q: str = "", archived: int = 0, page: int = 1, size: int = 20,
                   u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    qs = client_query(s, u, q, archived)
    size = max(1, min(size, 100)); total = qs.count()
    pages = max(1, -(-total // size)); page = min(max(1, page), pages)
    rows = qs.order_by(Client.name, Client.id).offset((page - 1) * size).limit(size).all()
    return dict(total=total, page=page, size=size, pages=pages, items=[client_row(c) for c in rows])

@app.post("/api/clients", status_code=201)
def add_client(d: ClientIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    name, phone, email = d.name.strip(), d.phone.strip(), d.email.strip()
    same = s.query(Client).filter(Client.lawyer_id == u.id, func.lower(Client.name) == name.lower()).all()
    exact = [x for x in same if (phone and x.phone.replace(" ", "") == phone.replace(" ", "")) or (email and x.email.lower() == email.lower())]
    if exact:
        x = exact[0]
        raise HTTPException(409, f"This client already exists as {client_code(x.id)} ({x.name}, {x.phone or x.email}). Open that client instead of adding a duplicate.")
    against = cases_against(s, u, name)
    if (same or against) and not d.force:
        msgs = []
        if same:
            who = "; ".join(f"{client_code(x.id)} ({x.phone or x.email or 'no contact details'})" for x in same[:4])
            msgs.append(f"You already have {len(same)} client(s) named '{name}': {who}. Every client gets a different Client ID, so you can tell them apart.")
        for c in against[:3]:
            msgs.append(f"'{name}' is named as the opposite party in case {c.case_no} ({c.title}, {c.status}). Taking them as a client may be a conflict of interest.")
        raise HTTPException(409, "Warning: " + " ".join(msgs) + " Add this client anyway?")
    if against: log(s, u.id, "conflict_override", f"new client {name}: opposite party in {', '.join(c.case_no for c in against[:3])}")
    c = Client(lawyer_id=u.id, name=name, phone=phone, email=email, address=d.address.strip(), notes=d.notes.strip(), created_at=dt.datetime.now())
    link_client_user(s, c); s.add(c); s.commit(); return {"id": c.id, "code": client_code(c.id)}

@app.get("/api/clients/{cid}")
def client_detail(cid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    c = lawyer_client(cid, u, s)
    cs = s.query(Case).filter_by(client_id=c.id).order_by(Case.updated_at.desc()).all()
    pays = s.query(Payment).join(Case, Payment.case_id == Case.id).filter(Case.client_id == c.id).all()
    ids = [x.id for x in cs]
    hs = (s.query(Hearing, Case.case_no, Court.name).join(Case, Hearing.case_id == Case.id).outerjoin(Court, Hearing.court_id == Court.id)
          .filter(Hearing.case_id.in_(ids), Hearing.status == "Scheduled", Hearing.hearing_at >= dt.datetime.now())
          .order_by(Hearing.hearing_at).limit(10).all()) if ids else []
    cons = s.query(Consultation).filter_by(client_id=c.id, lawyer_id=u.id).order_by(Consultation.id.desc()).limit(20).all()
    return dict(id=c.id, code=client_code(c.id), name=c.name, phone=c.phone, email=c.email, portal=bool(c.user_id), user_id=c.user_id,
                archived=c.is_archived, address=c.address or "", notes=c.notes or "",
                registered=c.created_at.strftime("%d %b %Y") if c.created_at else "",
                hearings=[dict(at=h.hearing_at.strftime("%d %b %Y, %H:%M"), case_no=no, court=cn or "", purpose=h.purpose or "") for h, no, cn in hs],
                appointments=[dict(when=(getattr(a, "starts_at", None) or getattr(a, "preferred_at", None) or a.created_at).strftime("%d %b %Y, %H:%M"),
                                   mode=getattr(a, "mode", "") or "", status=a.status, note=getattr(a, "note", "") or "") for a in cons],
                paid=sum(got(p) for p in pays),
                pending=sum(bal(p) for p in pays if p.status in PENDING_STATES),
                cases=[dict(id=x.id, case_no=x.case_no, title=x.title, category=x.category, status=x.status,
                            opened=x.opened_at.strftime("%b %d, %Y"), started=case_start(x).strftime("%b %d, %Y"),
                            closed=x.closing_date.strftime("%b %d, %Y") if (x.closing_date and x.status in DONE_STATES) else "",
                            duration=case_span(case_start(x), x.closing_date if x.status in DONE_STATES else None)["text"],
                            outcome=x.outcome or "", result=x.outcome_details if x.status in DONE_STATES else "") for x in cs])

@app.put("/api/clients/{cid}")
def edit_client(cid: int, d: ClientIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    c = lawyer_client(cid, u, s)
    new = dict(name=d.name.strip(), phone=d.phone.strip(), email=d.email.strip(), address=d.address.strip(), notes=d.notes.strip())
    label = dict(name="name", phone="phone", email="email", address="address", notes="private notes")
    changed = [label[k] for k, v in new.items() if getattr(c, k) != v]
    c.name, c.phone, c.email, c.address, c.notes = new["name"], new["phone"], new["email"], new["address"], new["notes"]
    if changed: log(s, u.id, "client_profile_edit", f"client:{c.id} - {u.name} changed {', '.join(changed)}")
    link_client_user(s, c); s.commit(); return {"ok": True}

@app.delete("/api/clients/{cid}")
def delete_client(cid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    c = lawyer_client(cid, u, s)
    cases_l = s.query(Case).filter_by(client_id=c.id).all()
    open_cases = [x.case_no for x in cases_l if x.status not in DONE_STATES]
    if open_cases:
        raise HTTPException(409, "Close these cases first: " + ", ".join(open_cases))
    ids = [x.id for x in cases_l]
    if ids:
        unpaid = s.query(func.count(Payment.id)).filter(Payment.case_id.in_(ids), Payment.status.in_(PENDING_STATES)).scalar()
        if unpaid:
            raise HTTPException(409, f"{unpaid} unpaid fee(s) remain. Mark them paid or delete them first.")
    s.query(Message).filter_by(client_id=c.id).delete(synchronize_session=False)
    s.query(Consultation).filter_by(client_id=c.id).delete(synchronize_session=False)
    s.query(Appointment).filter(Appointment.client_id == c.id).delete(synchronize_session=False)
    if ids:
        for d in s.query(Document).filter(Document.case_id.in_(ids)):
            (UPLOADS / d.stored_name).unlink(missing_ok=True)
        for model in (Document, Activity, DocRequest, Payment, Appointment, Hearing, CaseDeadline, CaseExpense, ChecklistItem):
            s.query(model).filter(model.case_id.in_(ids)).delete(synchronize_session=False)
        s.query(Case).filter(Case.id.in_(ids)).delete(synchronize_session=False)
    log(s, u.id, "delete_client", f"client {c.id}")
    s.delete(c); s.commit(); return {"ok": True}

# ======================= CASES & TIMELINE =======================
CASE_CATS = "^(Civil|Criminal|Property|Family|Consumer|Cybercrime|Corporate|Employment|Commercial|Labour|Other)$"
def status_group(st):
    """The three headline statuses. The detailed status (Adjourned, On Hold...) stays as the sub-label."""
    if st in DONE_STATES: return "Disposed"
    if st in ("Pending", "Draft", "On Hold"): return "Pending"
    return "Ongoing"

CASE_STATUSES = "^(Draft|Filed|New|Active|Pending|In Progress|Adjourned|On Hold|Closed|Disposed)$"
ACTIVE_STATES = ("New", "Active", "Filed", "In Progress", "Adjourned")
CASE_TYPES = "^(|Suit|Petition|Appeal|Complaint|Writ Petition|Revision|Execution Petition|Arbitration|Application|Other)$"

class CaseIn(BaseModel):
    title: str = Field(min_length=3, max_length=150)
    description: str = Field(default="", max_length=5000)
    category: str = Field(default="Civil", pattern=CASE_CATS)
    case_type: str = Field(default="", pattern=CASE_TYPES)
    client_id: int
    court_id: int | None = None
    judge: str = Field(default="", max_length=100)
    court_room: str = Field(default="", max_length=40)
    notes: str = Field(default="", max_length=5000)
    official_no: str = Field(default="", max_length=60)
    opposite_party: str = Field(default="", max_length=150)
    opposite_details: str = Field(default="", max_length=300)
    filing_date: dt.date | None = None
    opened_on: dt.date | None = None
    legal_act: str = Field(default="", max_length=200)
    confidentiality: str = Field(default="Restricted", pattern="^(Public|Restricted|Confidential)$")
    plaintiff: str = Field(default="", max_length=150)
    defendant: str = Field(default="", max_length=150)
    opp_phone: str = Field(default="", max_length=20, pattern=r"^[0-9+\-\s()]*$")
    opp_address: str = Field(default="", max_length=300)
    opp_advocate: str = Field(default="", max_length=150)
    remind_minutes: int | None = Field(default=None, ge=0, le=10080)              # minutes before; None = use my default; 0 = no reminders
    remind_client: bool = True
    force: bool = False                                  # confirms a conflict-of-interest warning

class CaseCreate(CaseIn):
    status: str = Field(default="Active", pattern=CASE_STATUSES)      # starting status (editing a case uses CaseIn)

def own_case(cid, u, s):
    c = s.query(Case).filter_by(id=cid, lawyer_id=u.id).first()
    if not c: raise HTTPException(404, "Case not found")
    return c

def pick_court(s, u, court_id):
    if not court_id: return None
    ct = s.query(Court).filter_by(id=court_id, lawyer_id=u.id).first()
    if not ct: raise HTTPException(404, "Court not found")
    return ct

def case_query(s, u, status="", q="", court_id=0, category="", client_id=0, court_type="", archived=0):
    qs = s.query(Case, Client.name).join(Client, Case.client_id == Client.id).filter(Case.lawyer_id == u.id)
    if archived == 0: qs = qs.filter(Case.is_archived == False)
    elif archived == 1: qs = qs.filter(Case.is_archived == True)
    if status == "@active": qs = qs.filter(Case.status.notin_(DONE_STATES))            # open cases: everything that is not Closed / Disposed
    elif status == "@closed": qs = qs.filter(Case.status.in_(DONE_STATES))
    elif status: qs = qs.filter(Case.status == status)
    if category: qs = qs.filter(Case.category == category)
    if court_id: qs = qs.filter(Case.court_id == court_id)
    if client_id: qs = qs.filter(Case.client_id == client_id)
    if court_type == "none":                                  # cases that have no court selected yet
        qs = qs.filter(Case.court_id.is_(None))
    elif court_type:
        qs = qs.join(Court, Case.court_id == Court.id).filter(Court.court_type == court_type)
    q = q.strip()
    if q:
        like = f"%{q}%"
        qs = qs.filter(Case.title.like(like) | Case.case_no.like(like) | Case.official_no.like(like) | Client.name.like(like) | Case.court_name.like(like))
    return qs

def case_rows(s, rows):
    ids = [c.id for c, _ in rows]
    cids = {c.court_id for c, _ in rows if c.court_id}
    ctype = dict(s.query(Court.id, Court.court_type).filter(Court.id.in_(cids)).all()) if cids else {}
    nxt = dict(s.query(Hearing.case_id, func.min(Hearing.hearing_at)).filter(
        Hearing.case_id.in_(ids), Hearing.status == "Scheduled", Hearing.hearing_at >= dt.datetime.now()).group_by(Hearing.case_id).all()) if ids else {}
    clids = {c.client_id for c, _ in rows}
    contact = {i: (ph or em) for i, ph, em in s.query(Client.id, Client.phone, Client.email).filter(Client.id.in_(clids)).all()} if clids else {}
    out = []
    for c, n in rows:
        fin = c.status in DONE_STATES
        out.append(dict(id=c.id, case_no=c.case_no, official_no=c.official_no, title=c.title, description=c.description, category=c.category, case_type=c.case_type or "",
                        status=c.status, status_group=status_group(c.status), archived=bool(c.is_archived), client=n, client_id=c.client_id, client_code=client_code(c.client_id), client_contact=contact.get(c.client_id, ""),
                        court=c.court_name, court_id=c.court_id, court_type=ctype.get(c.court_id, ""),
                        started=case_start(c).isoformat(), closed=c.closing_date.isoformat() if (fin and c.closing_date) else "",
                        duration=case_span(case_start(c), c.closing_date if fin else None)["text"],
                        next_hearing=nxt[c.id].isoformat() if c.id in nxt else None))
    return out

@app.get("/api/cases")                                    # plain list, used by dropdowns on other pages
def cases(status: str = "", q: str = "", court_id: int = 0, category: str = "", client_id: int = 0, court_type: str = "", archived: int = 0,
          u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    qs = case_query(s, u, status, q, court_id, category, client_id, court_type, archived)
    return case_rows(s, qs.order_by(Case.updated_at.desc()).all())

@app.get("/api/cases/search")                             # Cases page: filters + pagination, grouped by court type
def cases_search(status: str = "", q: str = "", court_id: int = 0, category: str = "", client_id: int = 0, court_type: str = "", archived: int = 0,
                 page: int = 1, size: int = 20, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    qs = case_query(s, u, status, q, court_id, category, client_id, court_type, archived)
    if not court_type:                                    # keep cases of the same court type together, highest court first
        qs = qs.outerjoin(Court, Case.court_id == Court.id)
        rank = sa_case(*[(Court.court_type == t, i) for i, t in enumerate(COURT_ORDER)], else_=len(COURT_ORDER))
        qs = qs.order_by(rank, Case.updated_at.desc(), Case.id.desc())
    else:
        qs = qs.order_by(Case.updated_at.desc(), Case.id.desc())
    size = max(1, min(size, 100)); total = qs.count()
    pages = max(1, -(-total // size)); page = min(max(1, page), pages)
    rows = qs.offset((page - 1) * size).limit(size).all()
    return dict(total=total, page=page, size=size, pages=pages, items=case_rows(s, rows))

@app.get("/api/cases/court-types")                        # tab counts: how many of my cases sit in each type of court
def case_court_types(archived: int = 0, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    keep = [Case.lawyer_id == u.id] + ([Case.is_archived == False] if archived == 0 else [Case.is_archived == True] if archived == 1 else [])
    got_ = dict(s.query(Court.court_type, func.count(Case.id)).select_from(Case).join(Court, Case.court_id == Court.id)
                .filter(*keep).group_by(Court.court_type).all())
    none = s.query(func.count(Case.id)).filter(*keep, Case.court_id.is_(None)).scalar()
    out = [dict(type=t, count=got_[t]) for t in COURT_ORDER if got_.get(t)]
    out += [dict(type=t, count=n) for t, n in got_.items() if t not in COURT_ORDER and n]
    if none: out.append(dict(type="none", count=none))
    return dict(total=sum(x["count"] for x in out), items=out)

@app.post("/api/cases", status_code=201)
def add_case(d: CaseCreate, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    if not s.query(Client).filter_by(id=d.client_id, lawyer_id=u.id).first():
        raise HTTPException(404, "Client not found")
    cl0 = s.query(Client).filter_by(id=d.client_id, lawyer_id=u.id).first()
    if d.status != "Draft" and not (d.court_id and d.filing_date):        # a draft may be incomplete; a real case needs a court and a filing date
        raise HTTPException(422, "Choose the court and the filing date, or save the case as a draft.")
    if not d.opposite_party.strip():                                      # the opposite party is whichever of plaintiff / defendant is not the client
        cn = norm_party(cl0.name)
        if d.plaintiff.strip() and norm_party(d.plaintiff) != cn: d.opposite_party = d.plaintiff.strip()
        elif d.defendant.strip() and norm_party(d.defendant) != cn: d.opposite_party = d.defendant.strip()
    if d.official_no.strip():
        dup = s.query(Case).filter(Case.lawyer_id == u.id, Case.official_no == d.official_no.strip(), Case.court_id == d.court_id).first()
        if dup: raise HTTPException(409, f"A case with this case number already exists in this court ({dup.case_no}: {dup.title}).")
    dup = s.query(Case).filter(Case.lawyer_id == u.id, Case.client_id == d.client_id, func.lower(Case.title) == d.title.strip().lower(),
                               Case.filing_date == d.filing_date).first()
    if dup: raise HTTPException(409, f"This looks like a duplicate of {dup.case_no} (same client, title and filing date).")
    hits = find_conflicts(s, u, d.opposite_party, d.client_id)
    if hits and not d.force: raise HTTPException(409, conflict_text(hits))
    ct = pick_court(s, u, d.court_id)
    n = (s.query(func.max(Case.id)).scalar() or 0) + 1
    opened = dt.datetime.combine(d.opened_on, dt.time()) if d.opened_on else dt.datetime.now()
    c = Case(case_no=f"CS-{dt.datetime.now().year}-{n:04d}", lawyer_id=u.id, status=d.status, opened_at=opened,
             court_name=ct.name if ct else "", **d.model_dump(exclude={"opened_on", "status", "force"}))
    if d.status in DONE_STATES: c.closing_date = dt.date.today()
    s.add(c); s.flush()
    for nm, ct_ in CHECKLIST_DEFAULTS.get(c.category, CHECKLIST_DEFAULTS["Civil"]):      # the client sees these as "Required documents" in their portal
        s.add(ChecklistItem(case_id=c.id, name=nm, category=ct_, required=True))
    if hits: log(s, u.id, "conflict_override", f"{c.case_no}: " + "; ".join(h["kind"] for h in hits))
    add_version(s, c.id, u.id, [dict(field="Case", old="", new="Created")])
    s.commit(); return {"id": c.id, "case_no": c.case_no}

TRACKED = {"title": "Title", "official_no": "Official case no.", "description": "Description", "category": "Case type", "case_type": "Case category", "legal_act": "Act / Section", "confidentiality": "Confidentiality",
           "plaintiff": "Plaintiff", "defendant": "Defendant", "opp_phone": "Opposite party phone", "opp_address": "Opposite party address", "opp_advocate": "Opposite party advocate",
           "judge": "Judge", "court_room": "Court room", "opposite_party": "Opposite party",
           "opposite_details": "Opposite party details", "filing_date": "Filing date", "notes": "Notes"}

def _plain(v):
    return "" if v is None else str(v)

def _show(v):
    t = _plain(v)
    return t if len(t) <= 300 else "(long text, see the case itself)"

def add_version(s, case_id, user_id, changes):
    n = s.query(func.count(CaseVersion.id)).filter_by(case_id=case_id).scalar() or 0
    s.add(CaseVersion(case_id=case_id, version_no=n + 1, changed_by=user_id, changes=json.dumps(changes)))

@app.put("/api/cases/{cid}")
def edit_case(cid: int, d: CaseIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    c = own_case(cid, u, s)
    if not s.query(Client).filter_by(id=d.client_id, lawyer_id=u.id).first(): raise HTTPException(404, "Client not found")
    ct = pick_court(s, u, d.court_id)
    had = c.court_id
    before = {k: getattr(c, k) for k in TRACKED}
    old_client, old_court = c.client_id, c.court_name
    if _plain(d.opposite_party).strip() != _plain(before["opposite_party"]).strip() or d.client_id != old_client:
        hits = find_conflicts(s, u, d.opposite_party, d.client_id, exclude_case=c.id)
        if hits and not d.force: raise HTTPException(409, conflict_text(hits))
        if hits: log(s, u.id, "conflict_override", f"{c.case_no}: " + "; ".join(h["kind"] for h in hits))
    for k, v in d.model_dump(exclude={"opened_on", "force"}).items(): setattr(c, k, v)
    if ct: c.court_name = ct.name
    elif had: c.court_name = ""                 # a linked court was removed; older free-text court names stay as they are
    if d.opened_on: c.opened_at = dt.datetime.combine(d.opened_on, dt.time())
    c.updated_at = dt.datetime.now()

    changes = [dict(field=label, old=_show(before[k]), new=_show(getattr(c, k)))
               for k, label in TRACKED.items() if _plain(before[k]) != _plain(getattr(c, k))]
    if old_client != c.client_id:
        nm = lambda i: (s.get(Client, i).name if s.get(Client, i) else "")
        changes.append(dict(field="Client", old=nm(old_client), new=nm(c.client_id)))
    if (old_court or "") != (c.court_name or ""):
        changes.append(dict(field="Court", old=old_court or "", new=c.court_name or ""))
    if changes:
        add_version(s, c.id, u.id, changes)
        log(s, u.id, "case_edit", f"{c.case_no}: " + ", ".join(x["field"] for x in changes))
    s.commit(); return {"ok": True, "changed": len(changes)}

class ArchiveIn(BaseModel):
    archived: bool

@app.patch("/api/cases/{cid}/archive")
def case_archive(cid: int, d: ArchiveIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    c = own_case(cid, u, s)
    if d.archived and c.status not in DONE_STATES:
        raise HTTPException(409, "Only Closed or Disposed cases can be archived. Close the case first.")
    c.is_archived = d.archived; c.updated_at = dt.datetime.now()
    log(s, u.id, "case_archive" if d.archived else "case_unarchive", f"{c.case_no}: {c.title}"[:190])
    s.commit(); return {"ok": True}

def delete_report(s, c):
    """What stops a case from being deleted, and what deleting it would remove."""
    n = lambda model, *f: s.query(func.count(model.id)).filter(model.case_id == c.id, *f).scalar() or 0
    keep = []
    got_money = n(Payment, (Payment.status == "paid") | (Payment.amount_paid > 0))
    if got_money: keep.append(f"{got_money} payment(s) with money received")
    if n(CaseExpense): keep.append(f"{n(CaseExpense)} expense record(s)")
    if n(Document): keep.append(f"{n(Document)} uploaded document(s)")
    done_h = n(Hearing, Hearing.status == "Completed")
    if done_h: keep.append(f"{done_h} completed hearing(s)")
    removes = {"timeline entries": n(Activity), "change history versions": n(CaseVersion), "scheduled, postponed or cancelled hearings": n(Hearing),
               "tasks and deadlines": n(CaseDeadline), "fees with no money received": n(Payment), "checklist items": n(ChecklistItem),
               "document requests": n(DocRequest), "calendar entries": n(Appointment)}
    return dict(case_no=c.case_no, title=c.title, blockers=keep, removes={k: v for k, v in removes.items() if v})

@app.get("/api/cases/{cid}/delete-check")
def case_delete_check(cid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    return delete_report(s, own_case(cid, u, s))

@app.delete("/api/cases/{cid}")
def case_delete(cid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    c = own_case(cid, u, s)
    rep = delete_report(s, c)
    if rep["blockers"]:
        raise HTTPException(409, "This case cannot be deleted because it has " + "; ".join(rep["blockers"]) + ". These records must be kept. Archive the case instead.")
    for model in (Appointment, Hearing, Activity, CaseVersion, CaseDeadline, Payment, ChecklistItem, DocRequest):
        s.query(model).filter(model.case_id == c.id).delete(synchronize_session=False)
    s.query(Consultation).filter(Consultation.case_id == c.id).update({"case_id": None}, synchronize_session=False)   # requests stay, without the link
    log(s, u.id, "case_delete", f"{c.case_no}: {c.title}"[:190])
    s.delete(c); s.commit(); return {"ok": True}

@app.get("/api/cases/{cid}/history")                    # lawyer only: clients never see the change history
def case_history(cid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    own_case(cid, u, s)
    rows = (s.query(CaseVersion, User.name).outerjoin(User, CaseVersion.changed_by == User.id)
            .filter(CaseVersion.case_id == cid).order_by(CaseVersion.version_no.desc()).all())
    return [dict(version=v.version_no, at=v.changed_at.isoformat(), by=n or "Unknown", changes=json.loads(v.changes)) for v, n in rows]

def build_timeline(s, case, for_client):
    items = []
    acts = s.query(Activity).filter_by(case_id=case.id)
    if for_client: acts = acts.filter(Activity.visible == True)
    for a in acts:
        items.append(dict(id=a.id, type=a.kind, title=a.title, details=a.details, done=a.done,
                          visible=a.visible, at=(a.event_at or a.created_at).isoformat()))
    docs = s.query(Document).filter_by(case_id=case.id)
    if for_client: docs = docs.filter(Document.shared == True)
    for d in docs:
        items.append(dict(type="Document", title=f"Document submitted: {d.name}",
                          details=f"{d.category} - {d.status}", done=True, visible=True, at=d.uploaded_at.isoformat()))
    items.append(dict(type="Registered", title="Case registered", details=f"{case.case_no} - {case.category}",
                      done=True, visible=True, at=case.opened_at.isoformat()))
    items.sort(key=lambda i: i["at"], reverse=True)
    info = dict(id=case.id, case_no=case.case_no, title=case.title, status=case.status, category=case.category)
    start = case_start(case); finished = case.status in DONE_STATES
    sp = case_span(start, case.closing_date if finished else None)
    info.update(archived=bool(case.is_archived), started=start.isoformat(), closed=case.closing_date.isoformat() if (finished and case.closing_date) else "",
                duration=sp["text"], duration_days=sp["days"], outcome=case.outcome or "",
                result=case.outcome_details if finished else "")
    lw = s.get(User, case.lawyer_id); ct0 = s.get(Court, case.court_id) if case.court_id else None
    info.update(case_type=case.case_type or "", lawyer_name=lw.name if lw else "", lawyer_bar_no=lw.bar_no if lw else "",
                lawyer_phone=lw.phone if lw else "", court_name=case.court_name or "", court_type=ct0.court_type if ct0 else "",
                official_no=case.official_no or "", filing_date=case.filing_date.isoformat() if case.filing_date else "",
                opposite_party=case.opposite_party or "")                    # opposite party DETAILS, notes and description stay lawyer-only
    if not for_client:
        cl = s.get(Client, case.client_id)
        info.update(remind_minutes=case.remind_minutes, remind_client=bool(case.remind_client), legal_act=case.legal_act or "", confidentiality=case.confidentiality or "Restricted", plaintiff=case.plaintiff or "",
                    defendant=case.defendant or "", opp_phone=case.opp_phone or "", opp_address=case.opp_address or "", opp_advocate=case.opp_advocate or "",
                    created=case.opened_at.strftime("%d %b %Y"), updated=case.updated_at.strftime("%d %b %Y, %H:%M") if case.updated_at else "")
        info.update(client_id=case.client_id, client_name=cl.name if cl else "", client_code=client_code(case.client_id),
                    client_phone=cl.phone if cl else "", client_email=cl.email if cl else "")                          # court details and notes are never sent to clients
        ct = s.get(Court, case.court_id) if case.court_id else None
        info.update(description=case.description or "", client_id=case.client_id, court_id=case.court_id,
                    court_name=case.court_name or "", court_address=", ".join(p for p in [ct.address, ct.city] if p) if ct else "",
                    judge=case.judge or "", court_room=case.court_room or "", notes=case.notes or "",
                    opened=case.opened_at.strftime("%Y-%m-%d"), official_no=case.official_no or "",
                    opposite_party=case.opposite_party or "", opposite_details=case.opposite_details or "",
                    filing_date=case.filing_date.isoformat() if case.filing_date else "",
                    closing_date=case.closing_date.isoformat() if case.closing_date else "")
    return {"case": info, "items": items}

class ActIn(BaseModel):
    kind: str = Field(pattern="^(Update|Hearing|Task)$")
    title: str = Field(min_length=3, max_length=150)
    details: str = Field(default="", max_length=500)
    event_at: dt.datetime | None = None
    visible: bool = False

class StatusChange(BaseModel):
    status: str = Field(pattern=CASE_STATUSES)
    outcome: str | None = Field(default=None, pattern="^(won|lost)$")
    result: str = Field(default="", max_length=1000)            # what happened / the court's final decision
    closed_on: dt.date | None = None                            # the real closing date (defaults to today)

@app.get("/api/cases/{cid}/timeline")
def timeline(cid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    return build_timeline(s, own_case(cid, u, s), False)

@app.post("/api/cases/{cid}/activities", status_code=201)
def add_activity(cid: int, d: ActIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    case = own_case(cid, u, s)
    if d.kind == "Hearing":
        if not d.event_at: raise HTTPException(422, "Choose the hearing date and time")
        save_hearing(s, u, case, dict(hearing_at=d.event_at, purpose=d.title, notes=d.details, visible=d.visible, force=True,
                                      status="Scheduled" if d.event_at >= dt.datetime.now() else "Completed"), log_activity=False)
    s.add(Activity(case_id=case.id, **d.model_dump()))
    case.updated_at = dt.datetime.now()
    cu = s.get(Client, case.client_id).user_id
    if d.visible and cu: notify(s, cu, "case", f"Case update: {case.case_no}", d.title, link=f"/static/progress.html?id={case.id}")
    s.commit(); return {"ok": True}

@app.patch("/api/cases/{cid}/status")
def case_status(cid: int, d: StatusChange, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    case = own_case(cid, u, s)
    done, start, closed = d.status in DONE_STATES, None, None
    start = case_start(case)
    if done:
        closed = d.closed_on or dt.date.today()
        if closed > dt.date.today(): raise HTTPException(422, "The closing date cannot be in the future")
        if closed < start: raise HTTPException(422, f"The closing date cannot be before the case started ({start:%b %d, %Y})")
    case.status = d.status
    case.outcome = d.outcome if done else None
    if not done:                                          # a reopened case is no longer archived and has no final result
        case.is_archived = False
        case.final_outcome = case.judgment_date = case.judgment_details = case.judgment_doc_id = case.appeal_status = case.closure_notes = None
    else: case.final_outcome = {"won": "Won", "lost": "Lost"}.get(d.outcome) or case.final_outcome
    case.closing_date = closed
    case.outcome_details = d.result.strip() if done else ""
    title = f"Status changed to {d.status}" + (f" ({d.outcome})" if case.outcome else "") + (f" - took {case_span(start, closed)['text']}" if done else "")
    s.add(Activity(case_id=case.id, kind="Status", title=title, visible=True))
    cu = s.get(Client, case.client_id).user_id
    if cu: notify(s, cu, "case", f"Case status: {case.case_no}", title, link=f"/static/progress.html?id={case.id}")
    s.commit(); return {"ok": True}

def own_activity(aid, u, s):
    a = s.query(Activity).join(Case, Activity.case_id == Case.id).filter(Activity.id == aid, Case.lawyer_id == u.id).first()
    if not a: raise HTTPException(404, "Item not found")
    return a

@app.patch("/api/activities/{aid}/done")
def toggle_done(aid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    a = own_activity(aid, u, s)
    if a.kind != "Task": raise HTTPException(422, "Only tasks can be completed")
    a.done = not a.done; s.commit(); return {"done": a.done}

@app.delete("/api/activities/{aid}")
def delete_activity(aid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    a = own_activity(aid, u, s)
    if a.kind not in ("Update", "Task"): raise HTTPException(409, "Hearings and status changes are part of the case record")
    s.delete(a); s.commit(); return {"ok": True}

@app.get("/api/portal/cases/{cid}/timeline")
def portal_timeline(cid: int, u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    case = s.query(Case).filter_by(id=cid, client_id=c.id).first() if c else None
    if not case: raise HTTPException(404, "Case not found")
    return build_timeline(s, case, True)

# ======================= CASE PROGRESS, CLOSE / REOPEN, WORKSPACE =======================
STAGES = ["Case Filed", "Notice Issued", "Defendant's Reply", "Evidence Submission", "Witness Examination",
          "Final Arguments", "Judgment Reserved", "Judgment Delivered", "Case Closed"]
OUTCOMES = ["Won", "Lost", "Partially Won", "Settled", "Withdrawn", "Dismissed", "Transferred", "Other"]
APPEALS = ["Not Applicable", "Not Filed", "Appeal Filed", "Appeal Pending", "Appeal Decided"]

class ProgressIn(BaseModel):
    stage: str
    stage_status: str = Field(default="In Progress", pattern="^(In Progress|Completed)$")
    update_date: dt.date
    description: str = Field(min_length=3, max_length=1000)
    next_action: str = Field(default="", max_length=300)
    next_action_date: dt.date | None = None
    @field_validator("stage")
    @classmethod
    def _stage(cls, v):
        if v not in STAGES: raise ValueError("Choose one of the listed case stages")
        return v
    @field_validator("update_date")
    @classmethod
    def _not_future(cls, v):
        if v > dt.date.today(): raise ValueError("The update date cannot be in the future")
        return v

def progress_row(p, s, hist=True):
    n = s.query(func.count(CaseProgressHistory.id)).filter_by(progress_id=p.id).scalar() if hist else 0
    return dict(id=p.id, stage=p.stage, stage_status=p.stage_status, update_date=p.update_date.isoformat(), description=p.description,
                next_action=p.next_action, next_action_date=p.next_action_date.isoformat() if p.next_action_date else "",
                voided=p.voided, edited=bool(p.updated_at), edits=n,
                recorded=p.created_at.strftime("%d %b %Y, %H:%M"), by=(s.get(User, p.created_by).name if p.created_by else ""))

def progress_state(s, case):
    ups = s.query(CaseProgress).filter_by(case_id=case.id, voided=False).order_by(CaseProgress.update_date, CaseProgress.id).all()
    done = {p.stage for p in ups if p.stage_status == "Completed"}
    cur = ups[-1].stage if ups else ""
    stages = []
    for st in STAGES:
        dates = [p.update_date for p in ups if p.stage == st and p.stage_status == "Completed"]
        stages.append(dict(name=st, state="completed" if st in done else ("current" if st == cur else "upcoming"),
                           date=max(dates).isoformat() if dates else ""))
    last = ups[-1] if ups else None
    return dict(stages=stages, current=cur, latest_date=last.update_date.isoformat() if last else "",
                next_action=last.next_action if last else "", next_action_date=(last.next_action_date.isoformat() if last and last.next_action_date else ""))

@app.get("/api/cases/{cid}/progress")
def get_progress(cid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    case = own_case(cid, u, s)
    ups = s.query(CaseProgress).filter_by(case_id=cid).order_by(CaseProgress.update_date.desc(), CaseProgress.id.desc()).all()
    return dict(**progress_state(s, case), updates=[progress_row(p, s) for p in ups], stage_names=STAGES,
                closed=case.status in DONE_STATES)

@app.post("/api/cases/{cid}/progress", status_code=201)
def add_progress(cid: int, d: ProgressIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    case = own_case(cid, u, s)
    if case.status in DONE_STATES: raise HTTPException(409, "This case is closed. Reopen it before adding progress updates.")
    if d.next_action_date and not d.next_action.strip(): raise HTTPException(422, "Describe the next action that is due on that date")
    if d.update_date < case_start(case): raise HTTPException(422, f"The update date cannot be before the case started ({case_start(case):%b %d, %Y})")
    p = CaseProgress(case_id=cid, created_by=u.id, **{**d.model_dump(), "description": d.description.strip(), "next_action": d.next_action.strip()})
    s.add(p)
    s.add(Activity(case_id=cid, kind="Update", title=f"Progress: {d.stage}" + (" completed" if d.stage_status == "Completed" else ""),
                   details=d.description.strip()[:500], visible=True))
    case.updated_at = dt.datetime.now()
    cu = s.get(Client, case.client_id).user_id
    if cu: notify(s, cu, "case", f"Case progress: {case.case_no}", d.stage, link=f"/static/progress.html?id={case.id}")
    log(s, u.id, "case_progress", f"{case.case_no}: {d.stage} ({d.stage_status})")
    s.commit(); return {"id": p.id}

@app.put("/api/progress/{pid}")
def edit_progress(pid: int, d: ProgressIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    p = s.query(CaseProgress).join(Case, CaseProgress.case_id == Case.id).filter(CaseProgress.id == pid, Case.lawyer_id == u.id).first()
    if not p: raise HTTPException(404, "Update not found")
    if p.voided: raise HTTPException(409, "This entry was reversed when the case was reopened and cannot be edited")
    if d.next_action_date and not d.next_action.strip(): raise HTTPException(422, "Describe the next action that is due on that date")
    old = progress_row(p, s, hist=False)
    s.add(CaseProgressHistory(progress_id=p.id, changed_by=u.id, before=json.dumps(old)))     # keep the original before changing it
    p.stage, p.stage_status, p.update_date = d.stage, d.stage_status, d.update_date
    p.description, p.next_action, p.next_action_date = d.description.strip(), d.next_action.strip(), d.next_action_date
    p.updated_at = dt.datetime.now()
    log(s, u.id, "case_progress_edit", f"{s.get(Case, p.case_id).case_no}: update {p.id} corrected")
    s.commit(); return {"ok": True}

@app.get("/api/progress/{pid}/history")
def progress_history(pid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    p = s.query(CaseProgress).join(Case, CaseProgress.case_id == Case.id).filter(CaseProgress.id == pid, Case.lawyer_id == u.id).first()
    if not p: raise HTTPException(404, "Update not found")
    rows = s.query(CaseProgressHistory).filter_by(progress_id=pid).order_by(CaseProgressHistory.id.desc()).all()
    return [dict(at=h.changed_at.strftime("%d %b %Y, %H:%M"), by=(s.get(User, h.changed_by).name if h.changed_by else ""), before=json.loads(h.before or "{}")) for h in rows]

class CloseIn(BaseModel):
    final_status: str = Field(pattern="^(Closed|Disposed)$")
    final_outcome: str
    judgment_date: dt.date | None = None
    judgment_details: str = Field(default="", max_length=2000)
    closure_date: dt.date | None = None
    appeal_status: str = "Not Applicable"
    notes: str = Field(default="", max_length=1000)
    judgment_doc_id: int | None = None
    confirm: bool = False
    @field_validator("final_outcome")
    @classmethod
    def _o(cls, v):
        if v not in OUTCOMES: raise ValueError("Choose the final outcome")
        return v
    @field_validator("appeal_status")
    @classmethod
    def _a(cls, v):
        if v not in APPEALS: raise ValueError("Choose the appeal status")
        return v

@app.post("/api/cases/{cid}/close")
def close_case(cid: int, d: CloseIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    case = own_case(cid, u, s)
    if case.status in DONE_STATES: raise HTTPException(409, "This case is already closed")
    if not d.confirm: raise HTTPException(422, "Please confirm that you want to close this case")
    today, start = dt.date.today(), case_start(case)
    closed = d.closure_date or today
    if closed > today: raise HTTPException(422, "The closure date cannot be in the future")
    if closed < start: raise HTTPException(422, f"The closure date cannot be before the case started ({start:%b %d, %Y})")
    if d.judgment_date and d.judgment_date > today: raise HTTPException(422, "The judgment date cannot be in the future")
    if d.judgment_date and d.judgment_date < start: raise HTTPException(422, "The judgment date cannot be before the case started")
    if d.judgment_doc_id and not s.query(Document).filter_by(id=d.judgment_doc_id, case_id=cid, lawyer_id=u.id).first():
        raise HTTPException(404, "The judgment document must be one uploaded to this case")
    case.status, case.closing_date, case.final_outcome = d.final_status, closed, d.final_outcome
    case.outcome = {"Won": "won", "Lost": "lost"}.get(d.final_outcome)            # the older won/lost reports keep working
    case.judgment_date, case.judgment_details = d.judgment_date, d.judgment_details.strip()
    case.judgment_doc_id, case.appeal_status, case.closure_notes = d.judgment_doc_id, d.appeal_status, d.notes.strip()
    case.outcome_details = (d.judgment_details.strip() or d.notes.strip() or d.final_outcome)[:1000]
    # recording the closure is itself an authorised update, so the timeline shows it was done by the lawyer
    s.add(CaseProgress(case_id=cid, stage="Case Closed", stage_status="Completed", update_date=closed, created_by=u.id,
                       description=f"Case {d.final_status.lower()} - outcome: {d.final_outcome}." + (f" {d.notes.strip()}" if d.notes.strip() else "")))
    title = f"Case {d.final_status.lower()}: {d.final_outcome}"
    s.add(Activity(case_id=cid, kind="Status", title=title, details=d.judgment_details.strip()[:500], visible=True))
    cu = s.get(Client, case.client_id).user_id
    if cu: notify(s, cu, "case", f"Case {d.final_status.lower()}: {case.case_no}", d.final_outcome, link=f"/static/progress.html?id={case.id}")
    case.updated_at = dt.datetime.now()
    log(s, u.id, "case_closed", f"{case.case_no}: {d.final_status}, {d.final_outcome}")
    s.commit(); return {"ok": True}

class ReopenIn(BaseModel):
    reason: str = Field(min_length=5, max_length=300)

@app.post("/api/cases/{cid}/reopen")
def reopen_case(cid: int, d: ReopenIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    case = own_case(cid, u, s)
    if case.status not in DONE_STATES: raise HTTPException(409, "Only a closed case can be reopened")
    prev = f"{case.status}, outcome {case.final_outcome or case.outcome or 'not recorded'}, closed {case.closing_date or 'date not recorded'}"
    for p in s.query(CaseProgress).filter_by(case_id=cid, stage="Case Closed", voided=False):   # the closing entry no longer applies
        s.add(CaseProgressHistory(progress_id=p.id, changed_by=u.id, before=json.dumps(progress_row(p, s, hist=False))))
        p.voided = True
    case.status, case.is_archived = "Active", False
    case.outcome = case.outcome_details = None
    case.final_outcome = case.judgment_date = case.judgment_details = case.judgment_doc_id = case.appeal_status = case.closure_notes = case.closing_date = None
    case.outcome_details = ""
    s.add(Activity(case_id=cid, kind="Status", title="Case reopened", details=f"Reason: {d.reason.strip()}. Earlier closure: {prev}"[:500], visible=True))
    cu = s.get(Client, case.client_id).user_id
    if cu: notify(s, cu, "case", f"Case reopened: {case.case_no}", d.reason.strip()[:120], link=f"/static/progress.html?id={case.id}")
    case.updated_at = dt.datetime.now()
    log(s, u.id, "case_reopened", f"{case.case_no}: {d.reason.strip()} (was {prev})")
    s.commit(); return {"ok": True}

@app.get("/api/portal/cases/{cid}/progress")
def portal_progress(cid: int, u: User = Depends(require("client")), s: Session = Depends(db)):
    """What the client may see of the progress: the stages and the plain updates, never edit history or internal notes."""
    c = my_client(u, s)
    case = s.query(Case).filter_by(id=cid, client_id=c.id).first() if c else None
    if not case: raise HTTPException(404, "Case not found")
    ups = s.query(CaseProgress).filter_by(case_id=cid, voided=False).order_by(CaseProgress.update_date.desc(), CaseProgress.id.desc()).all()
    return dict(**progress_state(s, case), updates=[dict(stage=p.stage, stage_status=p.stage_status, update_date=p.update_date.isoformat(), description=p.description,
                next_action=p.next_action, next_action_date=p.next_action_date.isoformat() if p.next_action_date else "") for p in ups],
                outcome=(case.final_outcome or "") if case.status in DONE_STATES else "")

@app.get("/api/cases/{cid}/workspace")
def workspace(cid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    """Everything for ONE case of ONE client. Nothing from the client's other cases is mixed in (they are only listed as links)."""
    case = own_case(cid, u, s)
    cl = s.get(Client, case.client_id)
    n = dt.datetime.now(); finished = case.status in DONE_STATES
    hs = s.query(Hearing).filter_by(case_id=cid).order_by(Hearing.hearing_at.desc()).all()
    docs = s.query(Document).filter_by(case_id=cid).order_by(Document.uploaded_at.desc()).all()
    pays = s.query(Payment).filter_by(case_id=cid).order_by(Payment.id.desc()).all()
    exps = s.query(CaseExpense).filter_by(case_id=cid).order_by(CaseExpense.expense_date.desc()).all()
    cons = s.query(Consultation).filter_by(case_id=cid, lawyer_id=u.id).order_by(Consultation.preferred_at.desc()).all()
    cons_all = s.query(Consultation).filter_by(client_id=cl.id, lawyer_id=u.id).order_by(Consultation.preferred_at.desc()).all()
    tasks = s.query(CaseDeadline).filter_by(case_id=cid).order_by(CaseDeadline.due_date).all()
    others = s.query(Case).filter(Case.client_id == cl.id, Case.lawyer_id == u.id, Case.id != cid).order_by(Case.id.desc()).all()
    paid = lambda p: float(p.amount_paid or 0) if p.status != "paid" else float(p.amount)
    fees_total = sum(float(p.amount) for p in pays); fees_paid = sum(paid(p) for p in pays)
    court = s.get(Court, case.court_id) if case.court_id else None
    jdoc = s.get(Document, case.judgment_doc_id) if case.judgment_doc_id else None
    cons_row = lambda c: dict(id=c.id, at=c.preferred_at.isoformat(), mode=c.mode, status=c.status, note=c.note, link=c.meeting_link)
    # one merged history of what happened in this case only
    ev = [dict(type="Case", title=a.title, details=a.details, at=(a.event_at or a.created_at).isoformat()) for a in s.query(Activity).filter_by(case_id=cid)]
    ev += [dict(type="Document", title=f"Document uploaded: {d.name}", details=f"{d.category} - {d.status}", at=d.uploaded_at.isoformat()) for d in docs]
    ev += [dict(type="Payment", title=f"Payment of Rs. {paid(p):,.0f} received - {p.kind}", details=p.receipt_no, at=p.paid_at.isoformat()) for p in pays if p.paid_at]
    ev += [dict(type="Payment", title=f"Payment recorded: {p.kind} Rs. {float(p.amount):,.0f}", details=p.description, at=(p.created_at or n).isoformat()) for p in pays]
    ev += [dict(type="Expense", title=f"Expense added: {e.description}", details=f"Rs. {float(e.amount):,.0f} - {e.category}", at=e.created_at.isoformat()) for e in exps]
    ev += [dict(type="Progress", title=f"Progress: {p.stage}" + (" (reversed)" if p.voided else ""), details=p.description[:200], at=p.created_at.isoformat()) for p in s.query(CaseProgress).filter_by(case_id=cid)]
    ev += [dict(type="Audit", title="Progress update corrected", details=a.detail, at=a.created_at.isoformat())
           for a in s.query(AuditLog).filter(AuditLog.detail.like(f"{case.case_no}%"), AuditLog.user_id == u.id, AuditLog.action == "case_progress_edit")]
    ev += [dict(type="Profile", title="Client profile updated", details=a.detail.split(" - ", 1)[-1], at=a.created_at.isoformat())
           for a in s.query(AuditLog).filter(AuditLog.action == "client_profile_edit", AuditLog.detail.like(f"client:{cl.id} - %"))]
    ev.sort(key=lambda x: x["at"], reverse=True)
    return dict(
        client=dict(id=cl.id, code=f"CL-{cl.id:04d}", user_id=cl.user_id, name=cl.name, phone=cl.phone, email=cl.email, address=cl.address,
                    notes=cl.notes, since=cl.created_at.strftime("%d %b %Y") if cl.created_at else "",
                    consultations=[cons_row(c) for c in cons_all],
                    other_cases=[dict(id=o.id, case_no=o.case_no, title=o.title, status=o.status) for o in others]),
        case=dict(id=case.id, case_no=case.case_no, official_no=case.official_no, title=case.title, case_type=case.case_type, category=case.category,
                  description=case.description, status=case.status, status_group=status_group(case.status), plaintiff=case.plaintiff, defendant=case.defendant, opposite_party=case.opposite_party,
                  opp_advocate=case.opp_advocate, court=court.name if court else case.court_name, court_room=case.court_room, judge=case.judge,
                  filing_date=case.filing_date.isoformat() if case.filing_date else "", opened=case.opened_at.strftime("%d %b %Y"),
                  legal_act=case.legal_act, notes=case.notes or "", closed=finished,
                  final=dict(outcome=case.final_outcome or "", judgment_date=case.judgment_date.isoformat() if case.judgment_date else "",
                             details=case.judgment_details or "", doc_id=case.judgment_doc_id, doc_name=jdoc.name if jdoc else "",
                             appeal=case.appeal_status or "", closed_on=case.closing_date.isoformat() if case.closing_date else "", notes=case.closure_notes or "")),
        progress=dict(**progress_state(s, case), stage_names=STAGES),
        hearings=[dict(id=h.id, at=h.hearing_at.isoformat(), room=h.room or case.court_room, purpose=h.purpose, status=h.status, outcome=h.outcome,
                       next=h.next_hearing_date.isoformat() if h.next_hearing_date else "", upcoming=h.status == "Scheduled" and h.hearing_at >= n) for h in hs],
        documents=[dict(id=d.id, name=d.name, category=d.category, status=d.status, uploaded=d.uploaded_at.strftime("%d %b %Y"), size=d.size,
                        remarks=d.remarks, previewable=pathlib.Path(d.stored_name).suffix.lower() in MIME) for d in docs],
        payments=dict(total=fees_total, paid=fees_paid, pending=fees_total - fees_paid,
                      items=[dict(id=p.id, kind=p.kind, description=p.description, amount=float(p.amount), paid=paid(p), status=p.status,
                                  due=p.due_date.isoformat() if p.due_date else "", receipt=p.receipt_no,
                                  paid_at=p.paid_at.strftime("%d %b %Y") if p.paid_at else "") for p in pays]),
        expenses=dict(total=sum(float(e.amount) for e in exps),
                      items=[dict(id=e.id, category=e.category, description=e.description, amount=float(e.amount), date=e.expense_date.isoformat(), status=e.status) for e in exps]),
        consultations=[cons_row(c) for c in cons],
        tasks=[dict(id=t.id, title=t.title, description=t.description, due=t.due_date.isoformat(), assigned_to=t.assigned_to, status=t.status,
                    overdue=t.status != "Completed" and t.due_date < n.date()) for t in tasks],
        activity=ev[:120])

# ======================= COURTS =======================
COURT_TYPES = "^(Supreme Court|High Court|District Court|Sessions Court|Magistrate Court|Family Court|Civil Court|Criminal Court|Consumer Court|Consumer Forum|Tribunal|Other)$"
_HM = r"^([01]\d|2[0-3]):[0-5]\d$"

class CourtIn(BaseModel):
    name: str = Field(min_length=2, max_length=120)
    court_type: str = Field(default="District Court", pattern=COURT_TYPES)
    state: str = Field(default="", max_length=80)
    district: str = Field(default="", max_length=80)
    city: str = Field(default="", max_length=80)
    address: str = Field(default="", max_length=200)
    room: str = Field(default="", max_length=40)
    judge: str = Field(default="", max_length=100)
    phone: str = Field(default="", pattern=r"^[0-9+\-\s()]{0,20}$")
    email: str = Field(default="", max_length=120, pattern=r"^$|^[^@\s]+@[^@\s]+\.[^@\s]+$")
    working_days: str = Field(default="Mon-Fri", max_length=60)
    opens: str = Field(default="10:00", pattern=_HM)
    closes: str = Field(default="17:00", pattern=_HM)
    notes: str = Field(default="", max_length=500)
    is_active: bool = True

def court_loc(s, case):
    """Location text for a hearing: court name, address, city and room."""
    if not case: return ""
    ct = s.get(Court, case.court_id) if case.court_id else None
    loc = ", ".join(p for p in ([ct.name, ct.address, ct.city] if ct else [case.court_name]) if p)
    room = case.court_room or (ct.room if ct else "")
    if loc and room: loc += f" · Room {room}"
    return loc[:150]

def own_court(cid, u, s):
    c = s.query(Court).filter_by(id=cid, lawyer_id=u.id).first()
    if not c: raise HTTPException(404, "Court not found")
    return c

def court_counts(s, u):
    total = dict(s.query(Case.court_id, func.count(Case.id)).filter(Case.lawyer_id == u.id, Case.court_id.isnot(None)).group_by(Case.court_id).all())
    open_ = dict(s.query(Case.court_id, func.count(Case.id)).filter(Case.lawyer_id == u.id, Case.court_id.isnot(None), Case.status.notin_(DONE_STATES)).group_by(Case.court_id).all())
    return total, open_

def court_row(c, total=0, open_cases=0):
    return dict(id=c.id, code=court_code(c.id), name=c.name, court_type=c.court_type, state=c.state, district=c.district, city=c.city, address=c.address,
                room=c.room, judge=c.judge, phone=c.phone, email=c.email, working_days=c.working_days, opens=c.opens, closes=c.closes,
                notes=c.notes, active=c.is_active, cases=total, open_cases=open_cases)

@app.get("/api/courts")                                  # plain list, used by dropdowns and filters
def list_courts(u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    tot, opn = court_counts(s, u)
    return [court_row(c, tot.get(c.id, 0), opn.get(c.id, 0)) for c in s.query(Court).filter_by(lawyer_id=u.id).order_by(Court.name)]

@app.get("/api/courts/search")                           # management page: search, filters, sorting, pagination
def search_courts(q: str = "", court_type: str = Query("", alias="type"), state: str = "", district: str = "", city: str = "",
                  status: str = "", sort: str = "name", direction: str = Query("asc", alias="dir"), page: int = 1, size: int = 15,
                  u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    qs = s.query(Court).filter(Court.lawyer_id == u.id)
    if q:
        like = f"%{q}%"
        qs = qs.filter(Court.name.like(like) | Court.court_type.like(like) | Court.city.like(like) | Court.state.like(like)
                       | Court.district.like(like) | Court.address.like(like) | Court.judge.like(like))
    if court_type: qs = qs.filter(Court.court_type == court_type)
    if state: qs = qs.filter(Court.state == state)
    if district: qs = qs.filter(Court.district == district)
    if city: qs = qs.filter(Court.city == city)
    if status == "active": qs = qs.filter(Court.is_active == True)
    elif status == "inactive": qs = qs.filter(Court.is_active == False)
    cols = dict(name=Court.name, type=Court.court_type, city=Court.city, state=Court.state, judge=Court.judge, status=Court.is_active)
    col = cols.get(sort, Court.name); col = col.desc() if direction == "desc" else col.asc()
    size, page = max(1, min(size, 100)), max(1, page)
    total = qs.count()
    rows = qs.order_by(col, Court.id).offset((page - 1) * size).limit(size).all()
    tot, opn = court_counts(s, u)
    mine = s.query(Court).filter_by(lawyer_id=u.id).all()
    opts = lambda f: sorted({getattr(c, f) for c in mine if getattr(c, f)})
    return dict(total=total, page=page, size=size, items=[court_row(c, tot.get(c.id, 0), opn.get(c.id, 0)) for c in rows],
                options=dict(states=opts("state"), districts=opts("district"), cities=opts("city")))

@app.get("/api/courts/{cid}")
def court_detail(cid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    c = own_court(cid, u, s); n = dt.datetime.now(); day0 = n.replace(hour=0, minute=0, second=0, microsecond=0)
    cs = s.query(Case, Client.name).join(Client, Case.client_id == Client.id).filter(Case.court_id == c.id, Case.lawyer_id == u.id).order_by(Case.updated_at.desc()).all()
    hs = s.query(Hearing, Case, Client.name).join(Case, Hearing.case_id == Case.id).join(Client, Case.client_id == Client.id).filter(
        Hearing.court_id == c.id, Case.lawyer_id == u.id, Hearing.status == "Scheduled", Hearing.hearing_at >= day0).order_by(Hearing.hearing_at).limit(15).all()
    stats = dict(total=len(cs), active=sum(1 for x, _ in cs if x.status in ACTIVE_STATES), pending=sum(1 for x, _ in cs if x.status == "Pending"),
                 closed=sum(1 for x, _ in cs if x.status == "Closed"), disposed=sum(1 for x, _ in cs if x.status == "Disposed"))
    stats["today"] = sum(1 for h, _, _ in hs if h.hearing_at < day0 + dt.timedelta(days=1))
    stats["upcoming"] = sum(1 for h, _, _ in hs if h.hearing_at >= n)
    return dict(court=court_row(c), stats=stats,
                cases=[dict(id=x.id, case_no=x.case_no, title=x.title, status=x.status, client=nm) for x, nm in cs],
                hearings=[hearing_row(h, cs_, nm, c, n) for h, cs_, nm in hs])

@app.post("/api/courts", status_code=201)
def add_court(d: CourtIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    c = Court(lawyer_id=u.id, **d.model_dump()); s.add(c); s.flush()
    log(s, u.id, "court_add", f"{c.name} (id {c.id})"); s.commit(); return {"id": c.id}

@app.put("/api/courts/{cid}")
def edit_court(cid: int, d: CourtIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    c = own_court(cid, u, s)
    changed = [k for k, v in d.model_dump().items() if getattr(c, k) != v]
    for k, v in d.model_dump().items(): setattr(c, k, v)
    s.query(Case).filter_by(court_id=c.id).update({"court_name": d.name})
    log(s, u.id, "court_edit", f"{c.name} (id {c.id}): " + ", ".join(changed)[:140]); s.commit(); return {"ok": True}

class CourtActive(BaseModel):
    active: bool

@app.patch("/api/courts/{cid}/active")
def court_active(cid: int, d: CourtActive, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    c = own_court(cid, u, s); c.is_active = d.active
    log(s, u.id, "court_activate" if d.active else "court_deactivate", f"{c.name} (id {c.id})"); s.commit(); return {"ok": True}

@app.delete("/api/courts/{cid}")
def delete_court(cid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    c = own_court(cid, u, s)
    k = s.query(func.count(Case.id)).filter(Case.court_id == c.id, Case.status.notin_(DONE_STATES)).scalar()
    if k: raise HTTPException(409, f"{k} open case(s) are linked to this court. Close or move them first, or deactivate the court instead.")
    s.query(Case).filter_by(court_id=c.id).update({"court_id": None})          # closed cases keep the court name as text
    s.query(Hearing).filter_by(court_id=c.id).update({"court_id": None})
    log(s, u.id, "court_delete", f"{c.name} (id {c.id})")
    s.delete(c); s.commit(); return {"ok": True}

# ======================= APPOINTMENTS =======================
class ApptIn(BaseModel):
    title: str = Field(min_length=2, max_length=150)
    kind: str = Field(default="meeting", pattern="^(meeting|hearing|deadline)$")
    starts_at: dt.datetime; ends_at: dt.datetime
    location: str = Field(default="", max_length=150)
    case_id: int | None = None

class Resched(BaseModel):
    starts_at: dt.datetime; ends_at: dt.datetime

def check_case(s, u, case_id):
    if case_id and not s.query(Case.id).filter_by(id=case_id, lawyer_id=u.id).first():
        raise HTTPException(404, "Case not found")

def case_client(s, case_id):
    return s.query(Case.client_id).filter_by(id=case_id).scalar() if case_id else None

def notify_case_client(s, case_id, title, msg):
    if not case_id: return
    cl = s.query(Client).join(Case, Case.client_id == Client.id).filter(Case.id == case_id).first()
    if cl and cl.user_id: notify(s, cl.user_id, "reschedule", title, msg)

def own_appt(aid, u, s):
    a = s.get(Appointment, aid)
    if not a or a.lawyer_id != u.id: raise HTTPException(404, "Appointment not found")
    return a

@app.post("/api/appointments", status_code=201)
def add_appt(d: ApptIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    if d.ends_at <= d.starts_at: raise HTTPException(422, "End must be after start")
    if d.starts_at < dt.datetime.now() - dt.timedelta(minutes=1): raise HTTPException(422, "Cannot schedule an appointment in the past")
    check_case(s, u, d.case_id)
    clash = find_clash(s, u.id, d.starts_at, d.ends_at)
    if clash: raise HTTPException(409, f"Conflicts with '{clash.title}' at {clash.starts_at:%b %d, %H:%M}")
    data = d.model_dump()
    if d.kind == "hearing" and not data["location"] and d.case_id: data["location"] = court_loc(s, s.get(Case, d.case_id))
    a = Appointment(lawyer_id=u.id, client_id=case_client(s, d.case_id), **data)
    s.add(a)
    if a.client_id and d.kind != "deadline":
        cu = s.get(Client, a.client_id).user_id
        if cu: notify(s, cu, "appointment", f"New appointment: {d.title}", f"{d.starts_at:%a, %b %d at %H:%M}" + (f" - {d.location}" if d.location else ""))
    s.commit(); return {"id": a.id}

@app.get("/api/appointments")
def appts(court_id: int = 0, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    qs = s.query(Appointment).filter(Appointment.lawyer_id == u.id)
    if court_id: qs = qs.join(Case, Appointment.case_id == Case.id).filter(Case.court_id == court_id)
    return [dict(id=a.id, title=a.title, start=a.starts_at.isoformat(), end=a.ends_at.isoformat(),
                 extendedProps=dict(kind=a.kind, location=a.location, case_id=a.case_id))
            for a in qs]

@app.patch("/api/appointments/{aid}")
def reschedule(aid: int, d: Resched, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    a = own_appt(aid, u, s)
    if d.ends_at <= d.starts_at: raise HTTPException(422, "End must be after start")
    if d.starts_at < dt.datetime.now(): raise HTTPException(422, "Cannot move an appointment into the past")
    clash = s.query(Appointment).filter(Appointment.lawyer_id == u.id, Appointment.id != aid,
            Appointment.starts_at < d.ends_at, Appointment.ends_at > d.starts_at).first()
    if clash: raise HTTPException(409, f"Conflicts with '{clash.title}' at {clash.starts_at:%b %d, %H:%M}")
    a.starts_at, a.ends_at = d.starts_at, d.ends_at
    msg = f"New time: {a.starts_at:%b %d, %H:%M}"
    notify(s, u.id, "reschedule", f"Rescheduled: {a.title}", msg)
    if a.kind != "deadline": notify_case_client(s, a.case_id, f"Rescheduled: {a.title}", msg)
    s.commit(); return {"ok": True}

@app.put("/api/appointments/{aid}")
def edit_appt(aid: int, d: ApptIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    a = own_appt(aid, u, s)
    if d.ends_at <= d.starts_at: raise HTTPException(422, "End must be after start")
    check_case(s, u, d.case_id)
    moved = d.starts_at != a.starts_at or d.ends_at != a.ends_at
    if moved:
        if d.starts_at < dt.datetime.now(): raise HTTPException(422, "Cannot move an appointment into the past")
        clash = s.query(Appointment).filter(Appointment.lawyer_id == u.id, Appointment.id != aid,
                Appointment.starts_at < d.ends_at, Appointment.ends_at > d.starts_at).first()
        if clash: raise HTTPException(409, f"Conflicts with '{clash.title}' at {clash.starts_at:%b %d, %H:%M}")
    had_case = a.case_id
    data = d.model_dump()
    if d.kind == "hearing" and not data["location"] and d.case_id: data["location"] = court_loc(s, s.get(Case, d.case_id))
    for k, v in data.items(): setattr(a, k, v)
    if d.case_id: a.client_id = case_client(s, d.case_id)
    elif had_case: a.client_id = None
    if moved:
        msg = f"New time: {a.starts_at:%b %d, %H:%M}"
        notify(s, u.id, "reschedule", f"Rescheduled: {a.title}", msg)
        if a.kind != "deadline": notify_case_client(s, a.case_id, f"Rescheduled: {a.title}", msg)
    s.commit(); return {"ok": True}

@app.delete("/api/appointments/{aid}")
def cancel_appt(aid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    a = own_appt(aid, u, s)
    if a.kind != "deadline":
        notify_case_client(s, a.case_id, f"Cancelled: {a.title}", f"Was scheduled for {a.starts_at:%b %d, %H:%M}")
    s.delete(a); s.commit(); return {"ok": True}

# ======================= CONSULTATIONS & AVAILABILITY =======================
@app.get("/api/consultations")
def consults(u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    rows = s.query(Consultation, Client.name).join(Client, Consultation.client_id == Client.id) \
            .filter(Consultation.lawyer_id == u.id).order_by(Consultation.preferred_at.desc())
    cases_by_id = {x.id: x.case_no for x in s.query(Case).filter_by(lawyer_id=u.id)}
    return [dict(id=c.id, client=n, at=c.preferred_at.strftime("%b %d, %Y %H:%M"), note=c.note,
                 status=c.status, link=c.meeting_link, mode=c.mode, case=cases_by_id.get(c.case_id, "")) for c, n in rows]

class Decision(BaseModel):
    status: str = Field(pattern="^(Accepted|Rejected)$"); meeting_link: str = Field(default="", max_length=255)

@app.patch("/api/consultations/{cid}")
def decide(cid: int, d: Decision, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    c = s.get(Consultation, cid)
    if not c or c.lawyer_id != u.id: raise HTTPException(404, "Request not found")
    if c.status != "Pending": raise HTTPException(409, "Already answered")
    if d.status == "Accepted":
        end = c.preferred_at + dt.timedelta(hours=1)
        clash = find_clash(s, u.id, c.preferred_at, end)
        if clash: raise HTTPException(409, f"Conflicts with '{clash.title}' at {clash.starts_at:%b %d, %H:%M}")
        loc = {"online": d.meeting_link or "Online", "office": u.office_address or "Lawyer's office", "phone": "Phone call"}.get(c.mode, "Online")
        s.add(Appointment(title=f"Consultation: {s.get(Client, c.client_id).name}", kind="meeting",
              starts_at=c.preferred_at, ends_at=end, location=loc[:150],
              lawyer_id=u.id, client_id=c.client_id, case_id=c.case_id))
    c.status, c.meeting_link = d.status, d.meeting_link
    cl = s.get(Client, c.client_id)
    if cl.user_id:
        notify(s, cl.user_id, "consultation", f"Consultation {d.status.lower()}",
               f"{c.preferred_at:%b %d, %H:%M}" + (f" - {d.meeting_link}" if d.meeting_link else ""))
    s.commit(); return {"ok": True}

HHMM = r"^([01]\d|2[0-3]):[0-5]\d$"
class AvIn(BaseModel):
    weekday: int = Field(ge=0, le=6)
    start: str = Field(pattern=HHMM)
    end: str = Field(pattern=HHMM)
class AvSet(BaseModel):
    items: list[AvIn] = Field(max_length=7)

def open_slots(s, lawyer_id, days=14):
    n, hour = dt.datetime.now(), dt.timedelta(hours=1)
    rules = {}
    for r in s.query(Availability).filter_by(lawyer_id=lawyer_id): rules.setdefault(r.weekday, []).append((r.start, r.end))
    if not rules: return []
    busy = s.query(Appointment.starts_at, Appointment.ends_at).filter(Appointment.lawyer_id == lawyer_id,
           Appointment.ends_at > n, Appointment.starts_at < n + dt.timedelta(days=days + 1)).all()
    taken = {c for (c,) in s.query(Consultation.preferred_at).filter(Consultation.lawyer_id == lawyer_id,
            Consultation.status.in_(["Pending", "Accepted"]), Consultation.preferred_at > n)}
    out = []
    for i in range(days + 1):
        day = (n + dt.timedelta(days=i)).date()
        for st, en in rules.get(day.weekday(), []):
            cur = dt.datetime.combine(day, dt.time.fromisoformat(st)); stop = dt.datetime.combine(day, dt.time.fromisoformat(en))
            while cur + hour <= stop:
                if cur >= n + hour and cur not in taken and not any(a < cur + hour and b > cur for a, b in busy): out.append(cur)
                cur += hour
    return out

@app.get("/api/availability")
def get_availability(u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    return [dict(weekday=r.weekday, start=r.start, end=r.end) for r in s.query(Availability).filter_by(lawyer_id=u.id)]

@app.put("/api/availability")
def set_availability(d: AvSet, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    seen = set()
    for i in d.items:
        if i.start >= i.end: raise HTTPException(422, "End time must be after start time")
        if i.weekday in seen: raise HTTPException(422, "Only one window per day")
        seen.add(i.weekday)
    s.query(Availability).filter_by(lawyer_id=u.id).delete()
    for i in d.items: s.add(Availability(lawyer_id=u.id, **i.model_dump()))
    s.commit(); return {"ok": True}

# ======================= NOTIFICATIONS & REMINDERS =======================
def run_reminders():
    with SessionLocal() as s:
        t, today = dt.datetime.now(), dt.date.today()
        prefs = {p.user_id: p.lead_minutes for p in s.query(ReminderPref)}
        seen = {}
        def case_of(cid):
            if cid not in seen: seen[cid] = s.get(Case, cid) if cid else None
            return seen[cid]
        for a in s.query(Appointment).filter(Appointment.starts_at > t, Appointment.starts_at <= t + dt.timedelta(days=8)):
            cs_ = case_of(a.case_id)
            case_lead = cs_.remind_minutes if cs_ is not None else None          # None: each person's own default; 0: switched off for this case
            if case_lead == 0: continue
            label = {"hearing": "Court hearing", "deadline": "Deadline"}.get(a.kind, "Meeting")
            msg = f"{a.starts_at:%b %d, %H:%M}" + (f" at {a.location}" if a.location else "")
            key = f"appt-{a.id}-{a.starts_at:%Y%m%d%H%M}"
            if a.starts_at - t <= dt.timedelta(minutes=case_lead if case_lead is not None else prefs.get(a.lawyer_id, 60)):
                notify(s, a.lawyer_id, a.kind, f"{label} coming up: {a.title}", msg, key)
            cl = s.get(Client, a.client_id) if a.client_id and a.kind != "deadline" else None
            if cl and cl.user_id and (cs_ is None or cs_.remind_client) and \
                    a.starts_at - t <= dt.timedelta(minutes=case_lead if case_lead is not None else prefs.get(cl.user_id, 60)):
                notify(s, cl.user_id, a.kind, f"{label} coming up: {a.title}", msg, key + "-c")
        for p, case, cl in s.query(Payment, Case, Client).join(Case, Payment.case_id == Case.id) \
                .join(Client, Case.client_id == Client.id).filter(Payment.status.in_(PENDING_STATES),
                Payment.due_date.isnot(None), Payment.due_date <= today + dt.timedelta(days=3)):
            title = f"Payment {'overdue' if p.due_date < today else 'due'}: {inr(bal(p))}"
            msg, key = f"{cl.name} - {case.case_no}, due {p.due_date:%b %d, %Y}", f"pay-{p.id}-{p.due_date}"
            notify(s, case.lawyer_id, "payment", title, msg, key)
            if cl.user_id: notify(s, cl.user_id, "payment", title, msg, key)
        for a, case in s.query(Activity, Case).join(Case, Activity.case_id == Case.id).filter(
                Activity.kind == "Task", Activity.done == False, Activity.event_at.isnot(None),
                Activity.event_at <= t + dt.timedelta(days=1), Activity.event_at >= t - dt.timedelta(days=7)):
            if a.event_at <= t + dt.timedelta(minutes=prefs.get(case.lawyer_id, 60)):
                notify(s, case.lawyer_id, "task", f"Task {'overdue' if a.event_at < t else 'due soon'}: {a.title}",
                       f"{case.case_no} · {a.event_at:%b %d, %H:%M}", f"task-{a.id}-{a.event_at:%Y%m%d%H%M}")
        for r, case, cl in s.query(DocRequest, Case, Client).join(Case, DocRequest.case_id == Case.id) \
                .join(Client, Case.client_id == Client.id).filter(DocRequest.due_date <= today + dt.timedelta(days=3)):
            if req_state(s, r) == "fulfilled": continue
            title = f"Document {'overdue' if r.due_date < today else 'due soon'}: {r.category}"
            msg, key = f"{cl.name} · {case.case_no} · due {r.due_date:%b %d, %Y}", f"docreq-{r.id}-{r.due_date}"
            notify(s, case.lawyer_id, "document", title, msg, key)
            if cl.user_id: notify(s, cl.user_id, "document", title, msg, key)
        for d, case in s.query(CaseDeadline, Case).join(Case, CaseDeadline.case_id == Case.id).filter(
                CaseDeadline.status.in_(OPEN_STATES), CaseDeadline.due_date <= today + dt.timedelta(days=8)):
            if case.remind_minutes == 0: continue                                   # no reminders for this case
            lead_days = 3 if case.remind_minutes is None else case.remind_minutes // 1440
            if d.due_date > today + dt.timedelta(days=lead_days): continue
            over = d.due_date < today
            title = f"Deadline {'overdue' if over else 'due soon'}: {d.title}"
            msg, key = f"{case.case_no} · due {d.due_date:%b %d, %Y}", f"cdl-{d.id}-{'over' if over else d.due_date}"
            notify(s, case.lawyer_id, "deadline", title, msg, key)
            cl = s.get(Client, case.client_id) if d.assigned_to == "client" else None   # a task given to the client reminds the client too
            if cl and cl.user_id and case.remind_client: notify(s, cl.user_id, "deadline", title, msg, key + "-c")
        s.commit()
        try: scan_clashes(s, t); s.commit()
        except Exception as e: s.rollback(); print("Clash check error:", e)

CLASH_DAYS = 7                                           # how far ahead clashes are looked for
CLASH_TRAVEL_MIN = 60                                    # two hearings in different courts closer than this need travel time

def scan_clashes(s, t):
    """Tell the lawyer (bell, and email if switched on) about clashes in the next 7 days, once per clash:
       1. a hearing and another hearing / appointment overlap,
       2. two hearings in different courts are less than an hour apart (travel time),
       3. another lawyer has a hearing in the same courtroom at an overlapping time (only room and time are revealed)."""
    rows = (s.query(Appointment).filter(Appointment.kind != "deadline", Appointment.ends_at > t,
            Appointment.starts_at <= t + dt.timedelta(days=CLASH_DAYS)).order_by(Appointment.lawyer_id, Appointment.starts_at).all())
    if not rows: return
    hids = [a.hearing_id for a in rows if a.hearing_id]
    hear = {h.id: h for h in s.query(Hearing).filter(Hearing.id.in_(hids))} if hids else {}
    lab = lambda a: f"{a.title} ({a.starts_at:%H:%M})"
    link = lambda d: f"/static/calendar.html?date={d:%Y-%m-%d}"
    by = {}
    for a in rows: by.setdefault(a.lawyer_id, []).append(a)
    for lid, items in by.items():
        for i, a in enumerate(items):
            for b in items[i + 1:]:
                if b.starts_at >= a.ends_at + dt.timedelta(minutes=CLASH_TRAVEL_MIN): break      # sorted by start: nothing later can touch a
                day = max(a.starts_at, b.starts_at)
                stamp = f"{a.id}-{b.id}-{a.starts_at:%m%d%H%M}-{b.starts_at:%m%d%H%M}"
                if a.starts_at < b.ends_at and b.starts_at < a.ends_at:
                    notify(s, lid, "clash", f"Schedule clash on {day:%b %d}", f"{lab(a)} overlaps {lab(b)}"[:290], "clash-" + stamp, link(day))
                else:
                    ha, hb = hear.get(a.hearing_id), hear.get(b.hearing_id)
                    if ha and hb and ha.court_id != hb.court_id:
                        gap = int((b.starts_at - a.ends_at).total_seconds() / 60)
                        notify(s, lid, "clash", f"Tight schedule between courts on {day:%b %d}",
                               f"Only {gap} min between {lab(a)} and {lab(b)} in different courts (travel time)"[:290], "tight-" + stamp, link(day))
    for a in rows:                                       # courtroom already used by another lawyer
        h = hear.get(a.hearing_id)
        if not h or h.status != "Scheduled": continue
        case, lawyer = s.get(Case, h.case_id), s.get(User, a.lawyer_id)
        if not case or not lawyer: continue
        for w in courtroom_warnings(s, lawyer, case, h.hearing_at, h.room, h.id):
            tag = hashlib.md5(w.encode()).hexdigest()[:8]
            notify(s, a.lawyer_id, "clash", f"Courtroom clash on {h.hearing_at:%b %d}", f"{case.case_no}: {w}"[:290],
                   f"room-{h.id}-{h.hearing_at:%m%d%H%M}-{tag}", link(h.hearing_at))

async def reminder_loop():
    while True:
        try: await asyncio.to_thread(run_reminders)
        except Exception as e: print("Reminder error:", e)
        await asyncio.sleep(60)

@app.on_event("startup")
async def start_reminders():
    asyncio.create_task(reminder_loop())

def default_link(kind, role):
    """Where a notification without its own link should open (older notifications and general reminders)."""
    if role == "client":
        return {"message": "/static/messages.html", "document": "/static/portal.html#sec-documents", "payment": "/static/portal.html#sec-payments", "task": "/static/portal.html",
                "case": "/static/portal.html#sec-cases", "hearing": "/static/portal.html#sec-hearings", "reschedule": "/static/portal.html#sec-hearings",
                "appointment": "/static/portal.html#sec-appointments", "consultation": "/static/portal.html#sec-appointments", "deadline": "/static/portal.html"}.get(kind, "")
    if role == "admin": return "/static/admin.html" if kind in ("admin", "account") else ""
    return {"message": "/static/messages.html", "document": "/static/planner.html", "payment": "/static/reports.html", "task": "/static/tasks.html", "deadline": "/static/tasks.html",
            "hearing": "/static/calendar.html", "reschedule": "/static/calendar.html", "appointment": "/static/calendar.html", "consultation": "/static/consultations.html",
            "meeting": "/static/calendar.html", "clash": "/static/calendar.html"}.get(kind, "")

@app.post("/api/notifications/{nid}/read")
def read_one(nid: int, u: User = Depends(current_user), s: Session = Depends(db)):
    s.query(Notification).filter_by(id=nid, user_id=u.id).update({"is_read": True}); s.commit()
    return {"ok": True}

@app.get("/api/notifications")
def my_notifs(u: User = Depends(current_user), s: Session = Depends(db)):
    rows = s.query(Notification).filter_by(user_id=u.id).order_by(Notification.id.desc()).limit(30).all()
    unread = s.query(func.count(Notification.id)).filter_by(user_id=u.id, is_read=False).scalar()
    return {"unread": unread, "items": [dict(id=n.id, kind=n.kind, title=n.title, message=n.message,
            read=n.is_read, at=n.created_at.isoformat(), link=n.link or default_link(n.kind, u.role)) for n in rows]}

@app.post("/api/notifications/read")
def mark_read(u: User = Depends(current_user), s: Session = Depends(db)):
    s.query(Notification).filter_by(user_id=u.id, is_read=False).update({"is_read": True}); s.commit()
    return {"ok": True}

class PrefIn(BaseModel):
    lead_minutes: int = Field(ge=5, le=1440); email_on: bool

@app.get("/api/reminder-settings")
def get_pref(u: User = Depends(current_user), s: Session = Depends(db)):
    p = s.get(ReminderPref, u.id)
    return {"lead_minutes": p.lead_minutes if p else 60, "email_on": p.email_on if p else False}

@app.put("/api/reminder-settings")
def put_pref(d: PrefIn, u: User = Depends(current_user), s: Session = Depends(db)):
    p = s.get(ReminderPref, u.id)
    if not p: p = ReminderPref(user_id=u.id); s.add(p)
    p.lead_minutes, p.email_on = d.lead_minutes, d.email_on; s.commit(); return {"ok": True}

# ======================= DOCUMENTS =======================
UPLOADS = pathlib.Path("uploads"); UPLOADS.mkdir(exist_ok=True)
ALLOWED = {".pdf", ".doc", ".docx", ".jpg", ".jpeg", ".png"}
MAX_SIZE = 10 * 1024 * 1024
def content_ok(ext, data):
    """The first bytes must match the type the file name claims (a renamed program or script is refused)."""
    head = data[:1024]
    if ext == ".pdf": return b"%PDF" in head
    if ext in (".jpg", ".jpeg"): return head.startswith(b"\xff\xd8\xff")
    if ext == ".png": return head.startswith(b"\x89PNG\r\n\x1a\n")
    if ext == ".docx": return head.startswith(b"PK\x03\x04")
    if ext == ".doc": return head.startswith((b"\xd0\xcf\x11\xe0", b"{\\rtf", b"PK\x03\x04"))
    return False
CATS = ["Identity Proof", "Agreements", "Evidence", "Court Orders", "Legal Notices", "Petition", "Supporting Documents", "Other"]
REQUIRED = ["Identity Proof", "Agreements"]
MIME = {".pdf": "application/pdf", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png"}

def own_doc(doc_id, u, s):
    d = s.get(Document, doc_id)
    if not d or d.lawyer_id != u.id: raise HTTPException(404, "Document not found")
    return d

async def save_upload(file: UploadFile, category: str):
    if category not in CATS: raise HTTPException(422, "Invalid category")
    name = pathlib.Path(file.filename or "").name
    ext = pathlib.Path(name).suffix.lower()
    if ext not in ALLOWED: raise HTTPException(422, "Only PDF, DOC, DOCX, JPG and PNG files are allowed")
    data = await file.read()
    if not data: raise HTTPException(422, "File is empty")
    if len(data) > MAX_SIZE: raise HTTPException(422, "File exceeds 10 MB")
    if not content_ok(ext, data): raise HTTPException(422, f"This file is not a real {ext[1:].upper()} file. Please upload the original document.")
    stored = uuid.uuid4().hex + ext
    (UPLOADS / stored).write_bytes(data)
    return name, stored, len(data)

@app.post("/api/documents", status_code=201)
async def upload_doc(case_id: int = Form(...), category: str = Form(...), file: UploadFile = File(...),
                     u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    if not s.query(Case).filter_by(id=case_id, lawyer_id=u.id).first(): raise HTTPException(404, "Case not found")
    name, stored, size = await save_upload(file, category)
    d = Document(lawyer_id=u.id, case_id=case_id, name=name, category=category, stored_name=stored, size=size, uploaded_by="lawyer")
    s.add(d); s.commit(); return {"id": d.id}

@app.get("/api/documents")
def list_docs(q: str = "", category: str = "", status: str = "", case_id: int = 0, client_id: int = 0,
              u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    qs = s.query(Document, Case.case_no, Client).join(Case, Document.case_id == Case.id) \
          .join(Client, Case.client_id == Client.id).filter(Document.lawyer_id == u.id)
    if q: qs = qs.filter(Document.name.like(f"%{q}%"))
    if category: qs = qs.filter(Document.category == category)
    if status: qs = qs.filter(Document.status == status)
    if case_id: qs = qs.filter(Document.case_id == case_id)
    if client_id: qs = qs.filter(Case.client_id == client_id)
    return [dict(id=d.id, name=d.name, category=d.category, status=d.status, case_no=n, size=d.size, shared=d.shared,
                 client_id=cl.id, client=cl.name, uploaded=d.uploaded_at.strftime("%b %d, %Y"),
                 by=d.uploaded_by or ("client" if d.shared and d.checklist_id else ""))
            for d, n, cl in qs.order_by(Document.uploaded_at.desc())]

@app.get("/api/documents/missing")
def missing_docs(u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    out = []
    for c in s.query(Case).filter(Case.lawyer_id == u.id, Case.status.notin_(DONE_STATES), Case.is_archived == False):
        rows = checklist_rows(s, c)
        if rows:                                           # the case has a checklist: list the required items still missing or rejected
            m = [r["name"] for r in rows if r["required"] and r["status"] in ("Required", "Rejected")]
        else:
            have = {r[0] for r in s.query(Document.category).filter_by(case_id=c.id)}
            m = [r for r in REQUIRED if r not in have]
        if m: out.append(dict(case_no=c.case_no, title=c.title, missing=m, client_id=c.client_id))
    return out

class StatusIn(BaseModel):
    status: str = Field(pattern="^(Uploaded|Under Review|Reviewed|Approved|Rejected|Correction|Submitted)$")
    remarks: str = Field(default="", max_length=300)

@app.patch("/api/documents/{doc_id}")
def set_status(doc_id: int, d: StatusIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    doc = own_doc(doc_id, u, s); apply_review(s, u, doc, d.status, d.remarks)      # same rules as /review: only the lawyer, reason required, client told
    s.commit(); return {"ok": True}

@app.patch("/api/documents/{doc_id}/share")
def toggle_share(doc_id: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    d = own_doc(doc_id, u, s); d.shared = not d.shared
    if d.shared:
        cl = s.query(Client).join(Case, Case.client_id == Client.id).filter(Case.id == d.case_id).first()
        if cl and cl.user_id: notify(s, cl.user_id, "document", "New document shared with you", d.name, f"doc-{d.id}-shared")
    s.commit(); return {"shared": d.shared}

@app.get("/api/documents/{doc_id}/download")
def download(doc_id: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    d = own_doc(doc_id, u, s)
    path = UPLOADS / d.stored_name
    if not path.exists(): raise HTTPException(404, "File missing on server")
    return FileResponse(path, filename=d.name)

def preview_response(d):
    ext = pathlib.Path(d.stored_name).suffix.lower()
    if ext not in MIME: raise HTTPException(415, "Preview is available for PDF and image files only")
    path = UPLOADS / d.stored_name
    if not path.exists(): raise HTTPException(404, "File missing on server")
    return FileResponse(path, media_type=MIME[ext], filename=d.name, content_disposition_type="inline",
                        headers={"X-Content-Type-Options": "nosniff"})

@app.get("/api/documents/{doc_id}/preview")
def preview(doc_id: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    return preview_response(own_doc(doc_id, u, s))

@app.delete("/api/documents/{doc_id}")
def delete_doc(doc_id: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    d = own_doc(doc_id, u, s)
    s.query(Message).filter_by(doc_id=d.id).update({"doc_id": None})
    (UPLOADS / d.stored_name).unlink(missing_ok=True)
    s.delete(d); s.commit(); return {"ok": True}

# ---------- Document requests ----------
class DocReqIn(BaseModel):
    category: str = Field(pattern="^(Identity Proof|Agreements|Evidence|Court Orders|Legal Notices|Petition|Supporting Documents|Other)$")
    note: str = Field(default="", max_length=300)
    due_date: dt.date

def req_state(s, r):
    done = s.query(Document.id).filter(Document.case_id == r.case_id, Document.category == r.category,
                                       Document.uploaded_at >= r.created_at).first()
    return "fulfilled" if done else ("overdue" if r.due_date < dt.date.today() else "open")

@app.post("/api/cases/{cid}/doc-requests", status_code=201)
def add_doc_request(cid: int, d: DocReqIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    case = own_case(cid, u, s)
    if d.due_date < dt.date.today(): raise HTTPException(422, "Due date cannot be in the past")
    s.add(DocRequest(case_id=case.id, **d.model_dump()))
    cu = s.get(Client, case.client_id).user_id
    if cu: notify(s, cu, "document", f"Document requested: {d.category}", f"{case.case_no}, due {d.due_date:%b %d, %Y}")
    s.commit(); return {"ok": True}

@app.get("/api/doc-requests")
def list_doc_requests(client_id: int = 0, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    qs = s.query(DocRequest, Case.case_no, Client.name).join(Case, DocRequest.case_id == Case.id) \
          .join(Client, Case.client_id == Client.id).filter(Case.lawyer_id == u.id)
    if client_id: qs = qs.filter(Case.client_id == client_id)
    return [dict(id=r.id, case_no=no, client=cl, category=r.category, note=r.note,
                 due=r.due_date.strftime("%b %d, %Y"), state=req_state(s, r))
            for r, no, cl in qs.order_by(DocRequest.due_date).limit(100)]

@app.delete("/api/doc-requests/{rid}")
def delete_doc_request(rid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    r = s.query(DocRequest).join(Case, DocRequest.case_id == Case.id).filter(DocRequest.id == rid, Case.lawyer_id == u.id).first()
    if not r: raise HTTPException(404, "Request not found")
    s.delete(r); s.commit(); return {"ok": True}

# ======================= PROFILE PHOTOS =======================
AVATARS = UPLOADS / "avatars"; AVATARS.mkdir(exist_ok=True)
AV_MIME = {".jpg": "image/jpeg", ".png": "image/png", ".webp": "image/webp"}

def sniff_image(b):
    if b[:3] == b"\xff\xd8\xff": return ".jpg"
    if b[:8] == b"\x89PNG\r\n\x1a\n": return ".png"
    if b[:4] == b"RIFF" and b[8:12] == b"WEBP": return ".webp"
    return None

@app.post("/api/me/avatar")
async def set_avatar(file: UploadFile = File(...), u: User = Depends(current_user), s: Session = Depends(db)):
    data = await file.read()
    if len(data) > 2 * 1024 * 1024: raise HTTPException(422, "Photo must be under 2 MB")
    ext = sniff_image(data)
    if not ext: raise HTTPException(422, "Use a JPG, PNG or WebP photo")
    name = uuid.uuid4().hex + ext
    (AVATARS / name).write_bytes(data)
    if u.avatar: (AVATARS / u.avatar).unlink(missing_ok=True)
    u.avatar = name; s.commit(); return {"ok": True}

@app.delete("/api/me/avatar")
def remove_avatar(u: User = Depends(current_user), s: Session = Depends(db)):
    if u.avatar: (AVATARS / u.avatar).unlink(missing_ok=True)
    u.avatar = ""; s.commit(); return {"ok": True}

@app.get("/api/avatar/{uid}")
def get_avatar(uid: int, u: User = Depends(current_user), s: Session = Depends(db)):
    ok = (u.id == uid or u.role == "admin"
          or (u.role == "lawyer" and bool(s.query(Client.id).filter_by(lawyer_id=u.id, user_id=uid).first()))
          or (u.role == "client" and bool(s.query(Client.id).filter_by(user_id=u.id, lawyer_id=uid).first())))
    t = s.get(User, uid) if ok else None
    if not t or not t.avatar: raise HTTPException(404, "No photo")
    path = AVATARS / t.avatar
    if not path.exists(): raise HTTPException(404, "No photo")
    return FileResponse(path, media_type=AV_MIME[path.suffix.lower()],
                        headers={"X-Content-Type-Options": "nosniff", "Cache-Control": "private, max-age=300"})

# ======================= PAYMENTS =======================
class PayIn(BaseModel):
    case_id: int
    kind: str = Field(pattern="^(Consultation fee|Case fee|Other)$")
    description: str = Field(default="", max_length=200)
    amount: float = Field(gt=0, le=100000000)
    due_date: dt.date | None = None

def got(p):
    """Money received so far (a fee marked paid always counts in full)."""
    return float(p.amount) if p.status == "paid" else float(p.amount_paid or 0)

def bal(p):
    return max(0.0, round(float(p.amount) - got(p), 2))

PAY_METHODS = "^(Cash|UPI|Bank transfer|Cheque|Demand draft|Other)$"      # payments are made offline, directly to the lawyer

def claim_of(p):
    """A payment the client has reported but the lawyer has not confirmed yet."""
    if not p.claim_amount: return None
    return dict(amount=float(p.claim_amount), method=p.claim_method or "", ref=p.claim_ref or "", at=p.claim_at.strftime("%b %d, %Y") if p.claim_at else "")

def clear_claim(p):
    p.claim_amount, p.claim_method, p.claim_ref, p.claim_at = None, "", "", None

def pay_row(p, case_no, client):
    if p.status == "paid" and p.paid_at: when, kind = p.paid_at.date(), "paid"            # the date the unified Payments & Expenses page shows and sorts by
    elif p.due_date: when, kind = p.due_date, "due"
    else: when, kind = (p.created_at.date() if p.created_at else None), "added"
    return dict(id=p.id, case_id=p.case_id, when=when.isoformat() if when else "", when_kind=kind, case_no=case_no, client=client, kind=p.kind, description=p.description, method=p.method or "", reference=p.reference or "", claim=claim_of(p),
                amount=float(p.amount), amount_paid=got(p), balance=bal(p), status=p.status,
                due=p.due_date.strftime("%b %d, %Y") if p.due_date else "",
                overdue=bool(p.status in PENDING_STATES and p.due_date and p.due_date < dt.date.today()),
                paid=p.paid_at.strftime("%b %d, %Y") if p.paid_at else "", receipt=p.receipt_no)

class PartIn(BaseModel):
    amount: float | None = Field(default=None, gt=0, le=100000000)     # empty = pay the whole balance
    method: str = Field(default="Cash", pattern=PAY_METHODS)
    reference: str = Field(default="", max_length=60)

def apply_payment(s, p, amount=None, method="", reference=""):
    left = bal(p)
    amt = left if amount is None else round(float(amount), 2)
    if amt <= 0 or amt > left:
        raise HTTPException(422, f"Enter an amount between 0.01 and {left:.2f}")
    p.amount_paid = round(got(p) + amt, 2)
    p.paid_at = dt.datetime.now()                                       # date of the latest payment
    p.method, p.reference = method or p.method or "", (reference or "").strip()
    p.status = "paid" if bal(p) <= 0 else "partial"
    if not p.receipt_no: p.receipt_no = f"RCT-{p.paid_at.year}-{p.id:05d}"
    return amt

def lawyer_payment(pid, u, s):
    row = s.query(Payment, Case).join(Case, Payment.case_id == Case.id).filter(Payment.id == pid, Case.lawyer_id == u.id).first()
    if not row: raise HTTPException(404, "Payment not found")
    return row

@app.get("/api/payments")
def list_payments(status: str = "", u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    allrows = s.query(Payment, Case.case_no, Client.name).join(Case, Payment.case_id == Case.id) \
               .join(Client, Case.client_id == Client.id).filter(Case.lawyer_id == u.id).order_by(Payment.id.desc()).all()
    rows = [pay_row(p, n, c) for p, n, c in allrows]
    month = dt.datetime.now().replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    summary = dict(paid=sum(r["amount_paid"] for r in rows),
                   pending=sum(r["balance"] for r in rows if r["status"] in PENDING_STATES),
                   overdue=sum(r["balance"] for r in rows if r["overdue"]),
                   month=sum(got(p) for p, _, _ in allrows if p.paid_at and p.paid_at >= month))
    if status == "overdue": rows = [r for r in rows if r["overdue"]]
    elif status: rows = [r for r in rows if r["status"] == status]
    return {"summary": summary, "items": rows}

@app.post("/api/payments", status_code=201)
def add_payment(d: PayIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    case = s.query(Case).filter_by(id=d.case_id, lawyer_id=u.id).first()
    if not case: raise HTTPException(404, "Case not found")
    p = Payment(case_id=case.id, amount=d.amount, kind=d.kind, description=d.description, due_date=d.due_date)
    s.add(p); s.flush()
    cl = s.get(Client, case.client_id)
    if cl.user_id:
        notify(s, cl.user_id, "payment", f"New fee: {inr(d.amount)}",
               f"{d.kind} for {case.case_no}" + (f", due {d.due_date:%b %d, %Y}" if d.due_date else ""))
    s.commit(); return {"id": p.id}

@app.post("/api/payments/{pid}/paid")
def record_paid(pid: int, d: PartIn | None = None, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    p, case = lawyer_payment(pid, u, s)
    if p.status == "paid": raise HTTPException(409, "Already paid")
    amt = apply_payment(s, p, d.amount if d else None, d.method if d else "Cash", d.reference if d else "")
    if p.claim_amount and (amt >= float(p.claim_amount) - 0.005 or bal(p) <= 0): clear_claim(p)      # what the client reported has now been recorded
    cl = s.get(Client, case.client_id)
    if cl and cl.user_id:
        notify(s, cl.user_id, "payment", f"Payment recorded: {inr(amt)}", f"{p.method} - {case.case_no} ({p.receipt_no})")
    s.commit(); return {"receipt": p.receipt_no, "paid": amt, "balance": bal(p), "status": p.status}

@app.post("/api/payments/{pid}/claim/confirm")          # the lawyer confirms the payment the client reported
def confirm_claim(pid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    p, case = lawyer_payment(pid, u, s)
    if not p.claim_amount: raise HTTPException(409, "The client has not reported a payment for this fee")
    if bal(p) <= 0:
        clear_claim(p); s.commit(); raise HTTPException(409, "This fee is already paid in full")
    amt = apply_payment(s, p, min(float(p.claim_amount), bal(p)), p.claim_method or "Other", p.claim_ref)
    clear_claim(p)
    cl = s.get(Client, case.client_id)
    if cl and cl.user_id:
        notify(s, cl.user_id, "payment", f"Payment confirmed: {inr(amt)}", f"{p.method} - {case.case_no} ({p.receipt_no})")
    log(s, u.id, "payment_confirmed", f"{case.case_no}: {inr(amt)} ({p.method})"[:190])
    s.commit(); return {"receipt": p.receipt_no, "paid": amt, "balance": bal(p), "status": p.status}

class ClaimRejectIn(BaseModel):
    reason: str = Field(min_length=3, max_length=200)

@app.post("/api/payments/{pid}/claim/reject")           # the lawyer did not receive it
def reject_claim(pid: int, d: ClaimRejectIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    p, case = lawyer_payment(pid, u, s)
    if not p.claim_amount: raise HTTPException(409, "The client has not reported a payment for this fee")
    amt = float(p.claim_amount); clear_claim(p)
    cl = s.get(Client, case.client_id)
    if cl and cl.user_id:
        notify(s, cl.user_id, "payment", f"Payment not received: {inr(amt)}", f"{case.case_no}: {d.reason.strip()}")
    log(s, u.id, "payment_not_received", f"{case.case_no}: {inr(amt)}"[:190])
    s.commit(); return {"ok": True}

@app.delete("/api/payments/{pid}")
def delete_payment(pid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    p, _ = lawyer_payment(pid, u, s)
    if got(p) > 0: raise HTTPException(409, "Fees with money received cannot be deleted")
    s.delete(p); s.commit(); return {"ok": True}

def build_receipt(p, case, client, lawyer):
    buf = BytesIO(); c = canvas.Canvas(buf, pagesize=A4); w, h = A4
    c.setFillColorRGB(.243, .149, .247); c.rect(0, h - 90, w, 90, fill=1, stroke=0)          # Legal Plum
    c.setFillColorRGB(.706, .604, .396); c.setFont("Helvetica-Bold", 24); c.drawString(40, h - 52, "JURISNOVA")   # Antique Gold
    c.setFillColorRGB(1, 1, 1); c.setFont("Helvetica", 11); c.drawString(40, h - 74, "Payment Receipt")
    c.setFillColorRGB(.16, .15, .17); y = h - 140
    label = {"paid": "Paid in full", "partial": "Partially paid"}.get(p.status, p.status)
    for k, v in [("Receipt No.", p.receipt_no), ("Last payment", p.paid_at.strftime("%b %d, %Y %H:%M")),
                 ("Payment method", p.method or "-"), ("Reference", p.reference or "-"),
                 ("Client", client.name), ("Lawyer", lawyer.name), ("Case", f"{case.case_no} - {case.title}"),
                 ("Type", p.kind), ("Description", p.description or "-"),
                 ("Total fee", pdf_money(p.amount)), ("Amount paid", pdf_money(got(p))),
                 ("Balance due", pdf_money(bal(p))), ("Status", label)]:
        c.setFont("Helvetica-Bold", 11); c.drawString(40, y, k)
        c.setFont(PDF_FONT, 11); c.drawString(170, y, str(v)[:70]); y -= 28
    c.setFont("Helvetica-Oblique", 9)
    c.drawString(40, y - 24, "Computer-generated receipt. Payment received directly by the lawyer and recorded in JurisNova.")
    c.showPage(); c.save(); buf.seek(0); return buf

def invoice_no(p): return f"INV-{(p.created_at or dt.datetime.now()):%Y}-{p.id:05d}"

def build_invoice(p, case, client, lawyer):
    buf = BytesIO(); c = canvas.Canvas(buf, pagesize=A4); w, h = A4
    c.setFillColorRGB(.243, .149, .247); c.rect(0, h - 90, w, 90, fill=1, stroke=0)          # Legal Plum
    c.setFillColorRGB(.706, .604, .396); c.setFont("Helvetica-Bold", 24); c.drawString(40, h - 52, "JURISNOVA")   # Antique Gold
    c.setFillColorRGB(1, 1, 1); c.setFont("Helvetica", 11); c.drawString(40, h - 74, "Fee Invoice")
    c.setFont("Helvetica-Bold", 13); c.drawRightString(w - 40, h - 52, invoice_no(p))
    c.setFont("Helvetica", 10); c.drawRightString(w - 40, h - 70, f"Issued {(p.created_at or dt.datetime.now()):%b %d, %Y}")
    c.setFillColorRGB(.16, .15, .17)
    def block(x, y, head, lines):
        c.setFont("Helvetica-Bold", 10); c.setFillColorRGB(.53, .46, .54); c.drawString(x, y, head.upper()); c.setFillColorRGB(.16, .15, .17)
        for i, ln in enumerate([l for l in lines if l]):
            c.setFont("Helvetica-Bold" if i == 0 else PDF_FONT, 11 if i == 0 else 10); c.drawString(x, y - 18 - i * 15, str(ln)[:44])
    block(40, h - 130, "From", [lawyer.name, lawyer.firm, f"Enrollment No. {lawyer.bar_no}" if lawyer.bar_no else "", lawyer.city, lawyer.email, lawyer.phone])
    block(320, h - 130, "Bill to", [client.name, client.address[:44] if client.address else "", client.phone, client.email])
    y = h - 270
    c.setFont("Helvetica-Bold", 10); c.drawString(40, y, "Case"); c.setFont(PDF_FONT, 10); c.drawString(110, y, f"{case.case_no} - {case.title}"[:80])
    y -= 18; c.setFont("Helvetica-Bold", 10); c.drawString(40, y, "Due date"); c.setFont(PDF_FONT, 10); c.drawString(110, y, p.due_date.strftime("%b %d, %Y") if p.due_date else "On receipt")
    y -= 34; c.setFillColorRGB(.93, .91, .93); c.rect(40, y - 6, w - 80, 24, fill=1, stroke=0); c.setFillColorRGB(.16, .15, .17)
    c.setFont("Helvetica-Bold", 10); c.drawString(48, y + 2, "Description"); c.drawRightString(w - 48, y + 2, "Amount")
    y -= 28; c.setFont(PDF_FONT, 11); c.drawString(48, y, f"{p.kind}" + (f" - {p.description}" if p.description else "")[:70]); c.drawRightString(w - 48, y, pdf_money(p.amount))
    y -= 40
    for k, v, bold in [("Total fee", pdf_money(p.amount), False), ("Received" + (f" (last {p.paid_at:%b %d, %Y})" if p.paid_at else ""), pdf_money(got(p)), False), ("Balance due", pdf_money(bal(p)), True)]:
        c.setFont("Helvetica-Bold" if bold else PDF_FONT, 12 if bold else 11); c.drawString(300, y, k); c.drawRightString(w - 48, y, v); y -= 24
    label = {"paid": "PAID IN FULL", "partial": "PARTLY PAID"}.get(p.status, "PAYMENT PENDING")
    c.setFont("Helvetica-Bold", 12); c.setFillColorRGB(.706, .604, .396); c.drawString(40, y - 6, label); c.setFillColorRGB(.16, .15, .17)
    c.setFont("Helvetica-Oblique", 9); c.drawString(40, 72, "Computer-generated invoice issued through JurisNova.")
    c.drawString(40, 60, "Please pay your lawyer directly (cash, UPI, bank transfer or cheque). A receipt is issued when the payment is recorded.")
    c.showPage(); c.save(); buf.seek(0); return buf

@app.get("/api/payments/{pid}/invoice")
def invoice(pid: int, u: User = Depends(current_user), s: Session = Depends(db)):
    p = s.get(Payment, pid); case = s.get(Case, p.case_id) if p else None
    if not case: raise HTTPException(404, "Payment not found")
    if u.role == "lawyer": ok = case.lawyer_id == u.id
    elif u.role == "client":
        c = my_client(u, s); ok = bool(c and case.client_id == c.id)
    else: ok = False
    if not ok: raise HTTPException(404, "Payment not found")
    pdf = build_invoice(p, case, s.get(Client, case.client_id), s.get(User, case.lawyer_id))
    return StreamingResponse(pdf, media_type="application/pdf", headers={"Content-Disposition": f'attachment; filename="{invoice_no(p)}.pdf"'})

@app.get("/api/payments/{pid}/receipt")
def receipt(pid: int, u: User = Depends(current_user), s: Session = Depends(db)):
    p = s.get(Payment, pid); case = s.get(Case, p.case_id) if p else None
    if not case: raise HTTPException(404, "Payment not found")
    if u.role == "lawyer": ok = case.lawyer_id == u.id
    elif u.role == "client":
        c = my_client(u, s); ok = bool(c and case.client_id == c.id)
    else: ok = False
    if not ok: raise HTTPException(404, "Payment not found")
    if got(p) <= 0 or not p.paid_at: raise HTTPException(409, "No receipt until a payment is made")
    pdf = build_receipt(p, case, s.get(Client, case.client_id), s.get(User, case.lawyer_id))
    return StreamingResponse(pdf, media_type="application/pdf",
                             headers={"Content-Disposition": f'attachment; filename="{p.receipt_no}.pdf"'})

# ======================= MESSAGING =======================
class MsgIn(BaseModel):
    body: str = Field(default="", max_length=2000)
    doc_id: int | None = None

def read_thread(s, client, me_id, other_name):
    rows = s.query(Message).filter_by(client_id=client.id).order_by(Message.id).limit(300).all()
    ids = {m.doc_id for m in rows if m.doc_id}
    docs = {d.id: d for d in s.query(Document).filter(Document.id.in_(ids))} if ids else {}
    out = [dict(id=m.id, mine=m.sender_id == me_id, body=m.body, at=m.created_at.isoformat(), read=m.read_at is not None,
                doc=dict(id=m.doc_id, name=docs[m.doc_id].name) if m.doc_id in docs else None) for m in rows]
    for m in rows:
        if m.sender_id != me_id and m.read_at is None: m.read_at = dt.datetime.now()
    s.commit()
    return {"name": other_name, "messages": out}

@app.get("/api/chat")
def chat_list(u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    out = []
    for cl in s.query(Client).filter_by(lawyer_id=u.id, is_archived=False):
        last = s.query(Message).filter_by(client_id=cl.id).order_by(Message.id.desc()).first()
        unread = s.query(func.count(Message.id)).filter(Message.client_id == cl.id, Message.sender_id != u.id,
                                                        Message.read_at.is_(None)).scalar()
        out.append(dict(id=cl.id, name=cl.name, account=bool(cl.user_id), unread=unread,
                        last=((last.body or "Document attached")[:60] if last else ""),
                        at=last.created_at.isoformat() if last else ""))
    out.sort(key=lambda c: c["at"], reverse=True)
    return out

@app.get("/api/chat/{client_id}")
def chat_get(client_id: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    cl = lawyer_client(client_id, u, s)
    return read_thread(s, cl, u.id, cl.name)

@app.get("/api/chat/{client_id}/docs")
def chat_docs(client_id: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    cl = lawyer_client(client_id, u, s)
    rows = s.query(Document, Case.case_no).join(Case, Document.case_id == Case.id) \
            .filter(Case.client_id == cl.id, Document.lawyer_id == u.id).order_by(Document.id.desc())
    return [dict(id=d.id, name=d.name, case_no=n) for d, n in rows]

@app.post("/api/chat/{client_id}", status_code=201)
def chat_send(client_id: int, d: MsgIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    cl = lawyer_client(client_id, u, s)
    if not cl.user_id: raise HTTPException(409, "This client has not created a portal account yet")
    body = d.body.strip()
    if not body and not d.doc_id: raise HTTPException(422, "Write a message or attach a document")
    if d.doc_id:
        doc = s.query(Document).join(Case, Document.case_id == Case.id).filter(
              Document.id == d.doc_id, Case.client_id == cl.id, Document.lawyer_id == u.id).first()
        if not doc: raise HTTPException(404, "Document not found")
        doc.shared = True
    s.add(Message(client_id=cl.id, sender_id=u.id, body=body, doc_id=d.doc_id))
    notify(s, cl.user_id, "message", f"New message from {u.name}", (body or "Shared a document with you")[:120])
    s.commit(); return {"ok": True}

@app.post("/api/chat/{client_id}/upload", status_code=201)
async def chat_upload(client_id: int, file: UploadFile = File(...), body: str = Form(""),
                      u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    cl = lawyer_client(client_id, u, s)
    if not cl.user_id: raise HTTPException(409, "This client has not created a portal account yet")
    case = s.query(Case).filter_by(client_id=cl.id, lawyer_id=u.id).order_by(Case.updated_at.desc()).first()
    if not case: raise HTTPException(409, "Create a case for this client first, so the file can be filed under it")
    name, stored, size = await save_upload(file, "Other")
    d = Document(lawyer_id=u.id, case_id=case.id, name=name, category="Other", stored_name=stored, size=size, shared=True, uploaded_by="lawyer")
    s.add(d); s.flush()
    s.add(Message(client_id=cl.id, sender_id=u.id, body=body.strip()[:2000], doc_id=d.id))
    notify(s, cl.user_id, "message", f"New message from {u.name}", (body.strip() or f"Sent you a file: {name}")[:120])
    s.commit(); return {"ok": True}

# ======================= CLIENT PORTAL =======================
class ConsultIn(BaseModel):
    preferred_at: dt.datetime
    note: str = Field(default="", max_length=500)
    mode: str = Field(default="online", pattern="^(online|office|phone)$")
    case_id: int | None = None

@app.get("/api/judges")
def judges(u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    """The judges this lawyer's cases are before, with how many cases, how they ended and the next hearing."""
    n = dt.datetime.now(); groups = {}
    nxt = dict(s.query(Hearing.case_id, func.min(Hearing.hearing_at)).join(Case, Hearing.case_id == Case.id).filter(
        Case.lawyer_id == u.id, Hearing.status == "Scheduled", Hearing.hearing_at >= n).group_by(Hearing.case_id).all())
    for c, court in s.query(Case, Court).outerjoin(Court, Case.court_id == Court.id).filter(Case.lawyer_id == u.id):
        judge = (c.judge or (court.judge if court else "") or "").strip() or "Not recorded"
        court_name = court.name if court else (c.court_name or "Court not set")
        g = groups.setdefault((judge, court_name), dict(judge=judge, court=court_name, cases=[], active=0, closed=0, won=0, lost=0, next=None))
        done = c.status in DONE_STATES
        g["cases"].append(dict(id=c.id, case_no=c.case_no, title=c.title, status=c.status, status_group=status_group(c.status)))
        g["closed" if done else "active"] += 1
        g["won"] += c.outcome == "won"; g["lost"] += c.outcome == "lost"
        h = nxt.get(c.id)
        if h and (g["next"] is None or h < g["next"]): g["next"] = h
    out = []
    for g in groups.values():
        g["total"] = len(g["cases"]); g["next"] = g["next"].isoformat() if g["next"] else None; out.append(g)
    return sorted(out, key=lambda g: (g["judge"] == "Not recorded", -g["total"], g["judge"]))

@app.get("/api/portal/me")
def portal_me(u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    if not c: return {"linked": False}
    cs = s.query(Case).filter_by(client_id=c.id).order_by(Case.updated_at.desc()).all()
    docs = s.query(Document, Case.case_no).join(Case, Document.case_id == Case.id) \
            .filter(Case.client_id == c.id, Document.shared == True).order_by(Document.uploaded_at.desc())
    cons = s.query(Consultation).filter_by(client_id=c.id).order_by(Consultation.preferred_at.desc())
    lw = s.get(User, c.lawyer_id)
    return {"linked": True, "lawyer": lw.name, "lawyer_id": c.lawyer_id,
            "lawyer_verified": lw.verified,
            "lawyer_info": " · ".join(x for x in [lw.firm, lw.city, ("Enrollment No. " + lw.bar_no) if lw.bar_no else ""] if x),
            "cases": [dict(id=x.id, case_no=x.case_no, title=x.title, category=x.category, status=x.status, status_group=status_group(x.status),
                           opened=x.opened_at.strftime("%b %d, %Y")) for x in cs],
            "documents": [dict(id=d.id, name=d.name, category=d.category, status=d.status, case_no=n,
                               uploaded=d.uploaded_at.strftime("%b %d, %Y")) for d, n in docs],
            "consultations": [dict(id=x.id, at=x.preferred_at.strftime("%b %d, %Y %H:%M"), status=x.status,
                                   link=x.meeting_link, note=x.note, mode=x.mode, case_id=x.case_id) for x in cons]}

@app.get("/api/portal/slots")
def portal_slots(u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    if not c: return []
    days = {}
    for sl in open_slots(s, c.lawyer_id): days.setdefault(sl.strftime("%Y-%m-%d"), []).append(sl.strftime("%H:%M"))
    return [dict(date=k, times=v) for k, v in days.items()]

@app.get("/api/portal/timetable")                       # the lawyer's weekly timetable: free / busy, with no details of what is booked
def portal_timetable(start: dt.date | None = None, u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    if not c: return dict(days=[], hours=[], has_rules=False, can_prev=False, can_next=False)
    n = dt.datetime.now(); today = n.date()
    first = min(max(start or today, today), today + dt.timedelta(days=7))        # two pages: this week and next week
    rules = {}
    for r in s.query(Availability).filter_by(lawyer_id=c.lawyer_id): rules.setdefault(r.weekday, []).append((r.start, r.end))
    free = set(open_slots(s, c.lawyer_id))
    days, hours = [], set()
    for i in range(7):
        day = first + dt.timedelta(days=i); slots = []
        for st, en in sorted(rules.get(day.weekday(), [])):
            cur = dt.datetime.combine(day, dt.time.fromisoformat(st)); stop = dt.datetime.combine(day, dt.time.fromisoformat(en))
            while cur + dt.timedelta(hours=1) <= stop:
                state = "free" if cur in free else ("past" if cur < n + dt.timedelta(hours=1) else "busy")
                slots.append(dict(time=cur.strftime("%H:%M"), state=state)); hours.add(cur.strftime("%H:%M"))
                cur += dt.timedelta(hours=1)
        days.append(dict(date=day.isoformat(), label=day.strftime("%a"), short=day.strftime("%d %b"), slots=slots))
    return dict(start=first.isoformat(), today=today.isoformat(), days=days, hours=sorted(hours), has_rules=bool(rules),
                can_prev=first > today, can_next=first < today + dt.timedelta(days=7))

@app.post("/api/portal/consultations", status_code=201)
def request_consult(d: ConsultIn, u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    if not c: raise HTTPException(404, "Your account is not linked to a lawyer yet")
    if d.preferred_at not in open_slots(s, c.lawyer_id):
        raise HTTPException(409, "That time is no longer available. Please pick another slot.")
    if d.case_id and not s.query(Case.id).filter_by(id=d.case_id, client_id=c.id).first():
        raise HTTPException(404, "Case not found")
    s.add(Consultation(client_id=c.id, lawyer_id=c.lawyer_id, preferred_at=d.preferred_at, note=d.note, mode=d.mode, case_id=d.case_id))
    label = {"online": "online consultation", "office": "office meeting", "phone": "phone call"}[d.mode]
    notify(s, c.lawyer_id, "consultation", "New appointment request", f"{c.name}: {label} on {d.preferred_at:%b %d, %H:%M}", link="/static/consultations.html")
    s.commit(); return {"ok": True}

@app.delete("/api/portal/consultations/{cid}")
def cancel_consult(cid: int, u: User = Depends(require("client")), s: Session = Depends(db)):
    c, row = my_client(u, s), s.get(Consultation, cid)
    if not (c and row and row.client_id == c.id): raise HTTPException(404, "Request not found")
    if row.status != "Pending": raise HTTPException(409, "Only pending requests can be cancelled")
    notify(s, row.lawyer_id, "consultation", "Consultation request cancelled", f"{c.name}, {row.preferred_at:%b %d, %H:%M}")
    s.delete(row); s.commit(); return {"ok": True}

@app.get("/api/portal/appointments")
def portal_appts(u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    if not c: return []
    rows = s.query(Appointment).filter(Appointment.client_id == c.id, Appointment.kind != "deadline",
           Appointment.starts_at >= dt.datetime.now()).order_by(Appointment.starts_at).limit(10)
    return [dict(title=a.title, kind=a.kind, at=a.starts_at.strftime("%a, %b %d, %Y %H:%M"), location=a.location) for a in rows]

@app.post("/api/portal/documents", status_code=201)
async def portal_upload(case_id: int = Form(...), category: str = Form(...), file: UploadFile = File(...),
                        u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    case = s.query(Case).filter_by(id=case_id, client_id=c.id).first() if c else None
    if not case: raise HTTPException(404, "Case not found")
    name, stored, size = await save_upload(file, category)
    s.add(Document(lawyer_id=case.lawyer_id, case_id=case.id, name=name, category=category,
                   stored_name=stored, size=size, shared=True, uploaded_by="client"))
    notify(s, case.lawyer_id, "document", "Client uploaded a document", f"{name} for {case.case_no}", link=f"/static/client.html?id={case.client_id}#documents")
    s.commit(); return {"ok": True}

def client_doc(doc_id, u, s):
    c, d = my_client(u, s), s.get(Document, doc_id)
    case = s.get(Case, d.case_id) if d else None
    if not (c and d and d.shared and case.client_id == c.id): raise HTTPException(404, "Document not found")
    return d

@app.get("/api/portal/documents/{doc_id}/download")
def portal_download(doc_id: int, u: User = Depends(require("client")), s: Session = Depends(db)):
    d = client_doc(doc_id, u, s)
    path = UPLOADS / d.stored_name
    if not path.exists(): raise HTTPException(404, "File missing on server")
    return FileResponse(path, filename=d.name)

@app.get("/api/portal/documents/{doc_id}/preview")
def portal_preview(doc_id: int, u: User = Depends(require("client")), s: Session = Depends(db)):
    return preview_response(client_doc(doc_id, u, s))

@app.get("/api/portal/doc-requests")
def portal_doc_requests(u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    if not c: return []
    rows = s.query(DocRequest, Case.case_no).join(Case, DocRequest.case_id == Case.id) \
            .filter(Case.client_id == c.id).order_by(DocRequest.due_date).all()
    return [dict(id=r.id, case_id=r.case_id, case_no=no, category=r.category, note=r.note,
                 due=r.due_date.strftime("%b %d, %Y"), state=st)
            for r, no in rows if (st := req_state(s, r)) != "fulfilled"]

@app.get("/api/portal/payments")
def portal_payments(u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    if not c: return {"items": [], "paid": 0, "pending": 0}
    rows = s.query(Payment, Case.case_no).join(Case, Payment.case_id == Case.id) \
            .filter(Case.client_id == c.id).order_by(Payment.id.desc()).all()
    items = [pay_row(p, n, c.name) for p, n in rows]
    return {"items": items, "paid": sum(i["amount_paid"] for i in items),
            "pending": sum(i["balance"] for i in items if i["status"] in PENDING_STATES)}

class ReportPayIn(BaseModel):
    amount: float = Field(gt=0, le=100000000)
    method: str = Field(pattern=PAY_METHODS)
    reference: str = Field(default="", max_length=60)

@app.post("/api/portal/payments/{pid}/report")      # payments are offline: the client tells the lawyer, the lawyer confirms
def portal_report_payment(pid: int, d: ReportPayIn, u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    row = s.query(Payment, Case).join(Case, Payment.case_id == Case.id).filter(Payment.id == pid, Case.client_id == c.id).first() if c else None
    if not row: raise HTTPException(404, "Payment not found")
    p, case = row
    if p.status == "paid": raise HTTPException(409, "Already paid")
    if p.claim_amount: raise HTTPException(409, "You have already told your lawyer about a payment. They will confirm it soon.")
    left = bal(p)
    if d.amount > left + 0.005: raise HTTPException(422, f"The amount cannot be more than the balance ({left:.2f})")
    p.claim_amount, p.claim_method, p.claim_ref, p.claim_at = round(d.amount, 2), d.method, d.reference.strip(), dt.datetime.now()
    notify(s, case.lawyer_id, "payment", f"{c.name} says they paid {inr(d.amount)}",
           f"{d.method}" + (f" ({d.reference.strip()})" if d.reference.strip() else "") + f" - {case.case_no}. Please confirm once you have received it.",
           link=f"/static/client.html?id={c.id}#money")
    s.commit(); return {"ok": True}

@app.get("/api/portal/chat")
def portal_chat_get(u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    if not c: raise HTTPException(404, "Your account is not linked to a lawyer yet")
    return read_thread(s, c, u.id, s.get(User, c.lawyer_id).name)

@app.get("/api/portal/chat/docs")
def portal_chat_docs(u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    if not c: return []
    rows = s.query(Document, Case.case_no).join(Case, Document.case_id == Case.id) \
            .filter(Case.client_id == c.id, Document.shared == True).order_by(Document.id.desc())
    return [dict(id=d.id, name=d.name, case_no=n) for d, n in rows]

@app.post("/api/portal/chat", status_code=201)
def portal_chat_send(d: MsgIn, u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    if not c: raise HTTPException(404, "Your account is not linked to a lawyer yet")
    body = d.body.strip()
    if not body and not d.doc_id: raise HTTPException(422, "Write a message or attach a document")
    if d.doc_id:
        doc = s.query(Document).join(Case, Document.case_id == Case.id).filter(
              Document.id == d.doc_id, Case.client_id == c.id, Document.shared == True).first()
        if not doc: raise HTTPException(404, "Document not found")
    s.add(Message(client_id=c.id, sender_id=u.id, body=body, doc_id=d.doc_id))
    notify(s, c.lawyer_id, "message", f"New message from {c.name}", (body or "Shared a document")[:120], link=f"/static/client.html?id={c.id}#messages")
    s.commit(); return {"ok": True}

@app.post("/api/portal/chat/upload", status_code=201)
async def portal_chat_upload(file: UploadFile = File(...), body: str = Form(""),
                             u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    if not c: raise HTTPException(404, "Your account is not linked to a lawyer yet")
    case = s.query(Case).filter_by(client_id=c.id).order_by(Case.updated_at.desc()).first()
    if not case: raise HTTPException(409, "You have no cases yet, so files can't be filed. Send a message instead.")
    name, stored, size = await save_upload(file, "Other")
    d = Document(lawyer_id=case.lawyer_id, case_id=case.id, name=name, category="Other", stored_name=stored, size=size, shared=True, uploaded_by="client")
    s.add(d); s.flush()
    s.add(Message(client_id=c.id, sender_id=u.id, body=body.strip()[:2000], doc_id=d.id))
    notify(s, c.lawyer_id, "message", f"New message from {c.name}", (body.strip() or f"Sent a file: {name}")[:120], link=f"/static/client.html?id={c.id}#messages")
    s.commit(); return {"ok": True}

# ======================= DASHBOARD =======================
@app.get("/api/dashboard")
def dashboard(u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    t = dt.datetime.now()
    month = t.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    day0 = t.replace(hour=0, minute=0, second=0, microsecond=0)
    cs = s.query(Case).filter_by(lawyer_id=u.id)
    closed = cs.filter(Case.status.in_(DONE_STATES)).count()
    won = cs.filter(Case.outcome == "won").count()
    paid = sum(got(p) for p in s.query(Payment).join(Case, Payment.case_id == Case.id).filter(
        Case.lawyer_id == u.id, Payment.paid_at >= month))
    pend = s.query(Payment).join(Case, Payment.case_id == Case.id).filter(Case.lawyer_id == u.id, Payment.status.in_(PENDING_STATES)).all()
    appts_q = s.query(Appointment).filter(Appointment.lawyer_id == u.id)
    deadlines = s.query(Appointment, Case.case_no).outerjoin(Case, Appointment.case_id == Case.id).filter(
        Appointment.lawyer_id == u.id, Appointment.starts_at >= t).order_by(Appointment.starts_at).limit(8)
    return {
        "clients": s.query(func.count(Client.id)).filter(Client.lawyer_id == u.id, Client.is_archived == False).scalar(),
        "active_cases": cs.filter(Case.status.in_(ACTIVE_STATES)).count(),
        "win_rate": round(won / closed * 100, 1) if closed else 0,
        "court_hearings": appts_q.filter(Appointment.kind == "hearing", Appointment.starts_at >= t).count(),
        "monthly_billings": float(paid),
        "today_appointments": appts_q.filter(Appointment.starts_at >= day0, Appointment.starts_at < day0 + dt.timedelta(days=1)).count(),
        "pending_docs": s.query(func.count(Document.id)).filter(Document.lawyer_id == u.id,
                        Document.status.in_(["Uploaded", "Under Review", "Correction"])).scalar(),
        "pending_tasks": s.query(func.count(CaseDeadline.id)).join(Case, CaseDeadline.case_id == Case.id).filter(
                         Case.lawyer_id == u.id, CaseDeadline.status.in_(OPEN_STATES)).scalar(),
        "outstanding": sum(bal(p) for p in pend),
        "overdue_count": sum(1 for p in pend if p.due_date and p.due_date < t.date()),
        "recent_cases": [dict(id=c.id, case_no=c.case_no, title=c.title, description=c.description, status=c.status,
                              court=c.court_name, category=c.category, quiet_days=((t - c.updated_at).days if c.updated_at else 0),
                              next_hearing=(lambda h: h.hearing_at.isoformat() if h else None)(
                                  s.query(Hearing).filter(Hearing.case_id == c.id, Hearing.status == "Scheduled", Hearing.hearing_at >= t)
                                  .order_by(Hearing.hearing_at).first()))
                         for c in cs.filter(Case.status.in_(ACTIVE_STATES)).order_by(Case.updated_at.desc()).limit(3)],
        "onboarding": dict(
            courts=s.query(func.count(Court.id)).filter(Court.lawyer_id == u.id).scalar() or 0,
            clients=s.query(func.count(Client.id)).filter(Client.lawyer_id == u.id).scalar() or 0,
            cases=s.query(func.count(Case.id)).filter(Case.lawyer_id == u.id).scalar() or 0,
            updates=s.query(func.count(CaseProgress.id)).join(Case, CaseProgress.case_id == Case.id).filter(Case.lawyer_id == u.id).scalar() or 0,
            linked=s.query(func.count(Client.id)).filter(Client.lawyer_id == u.id, Client.user_id.isnot(None)).scalar() or 0),
        "hearings_week": appts_q.filter(Appointment.kind == "hearing", Appointment.starts_at >= t, Appointment.starts_at < t + dt.timedelta(days=7)).count(),
        "tasks_due": [dict(id=d.id, title=d.title, due=d.due_date.isoformat(), case_no=n, overdue=d.due_date < t.date())
                      for d, n in s.query(CaseDeadline, Case.case_no).join(Case, CaseDeadline.case_id == Case.id)
                      .filter(Case.lawyer_id == u.id, CaseDeadline.status.in_(OPEN_STATES)).order_by(CaseDeadline.due_date).limit(5)],
        "deadlines": [dict(due=a.starts_at.strftime("%b %d, %Y %H:%M"), task=a.title, case_no=n or "-")
                      for a, n in deadlines],
    }

# ======================= DAILY PLANNER =======================
@app.get("/api/planner")
def planner(u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    n = dt.datetime.now()
    day0 = n.replace(hour=0, minute=0, second=0, microsecond=0); day1 = day0 + dt.timedelta(days=1)
    soon, week = n + dt.timedelta(hours=48), n + dt.timedelta(days=7)
    rank = {"urgent": 0, "high": 1, "normal": 2}; far = dt.datetime.max.isoformat()

    def by_time(at): return "urgent" if at <= soon else "high" if at <= week else "normal"
    def item(kind, title, sub, at, level, case_id=None, id_=None, **extra):
        return dict(type=kind, title=title, sub=sub, at=at.isoformat() if at else None,
                    level=level, case_id=case_id, id=id_, **extra)

    today, hearings, deadlines = [], [], []
    q = s.query(Appointment, Case.case_no).outerjoin(Case, Appointment.case_id == Case.id).filter(
        Appointment.lawyer_id == u.id, Appointment.starts_at >= day0,
        Appointment.starts_at < day0 + dt.timedelta(days=14)).order_by(Appointment.starts_at)
    for a, no in q:
        sub = " · ".join(x for x in [no, a.location] if x)
        upcoming = a.starts_at >= n
        if a.starts_at < day1:
            lv = by_time(a.starts_at) if (a.kind != "meeting" and upcoming) else "normal"
            today.append(item(a.kind.capitalize(), a.title, sub, a.starts_at, lv, a.case_id, a.id,
                              past=a.ends_at < n, location=a.location, end=a.ends_at.isoformat()))
        if upcoming and a.kind == "hearing":
            hearings.append(item("Hearing", a.title, sub, a.starts_at, by_time(a.starts_at), a.case_id, a.id))
        elif upcoming and a.kind == "deadline":
            lv = by_time(a.starts_at)
            deadlines.append(item("Deadline", a.title, sub, a.starts_at, lv, a.case_id, a.id))

    tasks = []
    for a, no in s.query(Activity, Case.case_no).join(Case, Activity.case_id == Case.id).filter(
            Case.lawyer_id == u.id, Activity.kind == "Task", Activity.done == False):
        late = bool(a.event_at and a.event_at < n)
        lv = "urgent" if late else "high" if (a.event_at and a.event_at <= soon) else "normal"
        tasks.append(item("Task", a.title, no + (" · overdue" if late else ""), a.event_at, lv, a.case_id, a.id))
    tasks.sort(key=lambda i: (rank[i["level"]], i["at"] or far))

    reviews = [item("Review", d.name, f"{cname} · {no} · {d.category}", d.uploaded_at, "normal", d.case_id, d.id,
                    client=cname, case_no=no, doc_name=d.name, category=d.category, doc_status=d.status,
                    submitted=d.uploaded_at.strftime("%d %b %Y"), can_preview=pathlib.Path(d.stored_name).suffix.lower() in MIME)
               for d, no, cname in s.query(Document, Case.case_no, Client.name).join(Case, Document.case_id == Case.id)
                   .join(Client, Case.client_id == Client.id).filter(
                   Document.lawyer_id == u.id, Document.status.in_(["Uploaded", "Under Review", "Correction"]))
                   .order_by(Document.uploaded_at).limit(15)]

    pays, td = [], dt.date.today()
    for p, no, cl in s.query(Payment, Case.case_no, Client.name).join(Case, Payment.case_id == Case.id) \
            .join(Client, Case.client_id == Client.id).filter(Case.lawyer_id == u.id, Payment.status.in_(PENDING_STATES),
            Payment.due_date.isnot(None), Payment.due_date <= td + dt.timedelta(days=3)):
        over = p.due_date < td
        pays.append(item("Payment", f"{inr(bal(p))} from {cl}",
                         f"{no} · {'overdue since' if over else 'due'} {p.due_date:%b %d}",
                         dt.datetime.combine(p.due_date, dt.time()), "urgent" if over else "high", p.case_id))

    for r, no, cl in s.query(DocRequest, Case.case_no, Client.name).join(Case, DocRequest.case_id == Case.id) \
            .join(Client, Case.client_id == Client.id).filter(Case.lawyer_id == u.id,
            DocRequest.due_date <= dt.date.today() + dt.timedelta(days=7)):
        if req_state(s, r) == "fulfilled": continue
        lv = "urgent" if r.due_date <= dt.date.today() + dt.timedelta(days=2) else "high"
        deadlines.append(item("Deadline", f"{cl} to provide: {r.category}", f"{no} · due {r.due_date:%b %d}",
                              dt.datetime.combine(r.due_date, dt.time()), lv, r.case_id))

    today_d = dt.date.today()
    for d, no, cl in s.query(CaseDeadline, Case.case_no, Client.name).join(Case, CaseDeadline.case_id == Case.id) \
            .join(Client, Case.client_id == Client.id).filter(Case.lawyer_id == u.id, CaseDeadline.status == "Pending",
            CaseDeadline.due_date <= today_d + dt.timedelta(days=7)):
        over = d.due_date < today_d
        lv = "urgent" if over or d.due_date <= today_d + dt.timedelta(days=2) else "high"
        deadlines.append(item("Deadline", d.title + (" (overdue)" if over else ""), f"{no} · {cl} · due {d.due_date:%b %d}",
                              dt.datetime.combine(d.due_date, dt.time()), lv, d.case_id))

    focus = sorted([i for grp in (hearings, deadlines, tasks, pays) for i in grp if i["level"] == "urgent"],
                   key=lambda i: i["at"] or far)
    return dict(today=today, hearings=hearings, deadlines=deadlines, tasks=tasks, reviews=reviews,
                payments=pays, focus=focus)

# ======================= REPORTS =======================
def months_back(n=6):
    d = dt.date.today().replace(day=1); out = []
    for _ in range(n):
        out.append(d); d = (d - dt.timedelta(days=1)).replace(day=1)
    return out[::-1]

def court_stats(s, u, n):
    cc = dict(s.query(Case.court_id, func.count(Case.id))
              .filter(Case.lawyer_id == u.id, Case.court_id.isnot(None)).group_by(Case.court_id).all())
    hc = dict(s.query(Case.court_id, func.count(Appointment.id)).select_from(Case)
              .join(Appointment, Appointment.case_id == Case.id)
              .filter(Case.lawyer_id == u.id, Case.court_id.isnot(None), Appointment.kind == "hearing", Appointment.starts_at >= n)
              .group_by(Case.court_id).all())
    out = [dict(name=c.name, type=c.court_type, city=c.city, address=c.address, phone=c.phone,
                cases=cc.get(c.id, 0), hearings=hc.get(c.id, 0)) for c in s.query(Court).filter_by(lawyer_id=u.id)]
    out.sort(key=lambda x: (-x["cases"], -x["hearings"], x["name"]))
    return out

@app.get("/api/reports")
def reports(u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    n = dt.datetime.now(); today = dt.date.today(); months = months_back(6)
    idx = {(m.year, m.month): i for i, m in enumerate(months)}
    start = dt.datetime.combine(months[0], dt.time())
    cases_l = s.query(Case).filter_by(lawyer_id=u.id).all()
    by_status, by_cat = {}, {}
    for c in cases_l:
        by_status[c.status] = by_status.get(c.status, 0) + 1
        by_cat[c.category] = by_cat.get(c.category, 0) + 1
    closed = sum(by_status.get(k, 0) for k in DONE_STATES)
    won = sum(1 for c in cases_l if c.outcome == "won")
    appt = {k: [0] * 6 for k in ("meeting", "hearing", "deadline")}
    for a in s.query(Appointment).filter(Appointment.lawyer_id == u.id, Appointment.starts_at >= start):
        i = idx.get((a.starts_at.year, a.starts_at.month))
        if i is not None and a.kind in appt: appt[a.kind][i] += 1
    hearings = [h for (h,) in s.query(Appointment.starts_at).filter(
        Appointment.lawyer_id == u.id, Appointment.kind == "hearing", Appointment.starts_at >= n)]
    fees, paid_total, pending, overdue = [0.0] * 6, 0.0, 0.0, 0.0
    for p in s.query(Payment).join(Case, Payment.case_id == Case.id).filter(Case.lawyer_id == u.id):
        received, left = got(p), bal(p)
        if received > 0:
            paid_total += received
            i = idx.get((p.paid_at.year, p.paid_at.month)) if p.paid_at else None
            if i is not None: fees[i] += received
        if left > 0:
            pending += left
            if p.due_date and p.due_date < today: overdue += left
    tmap = {bool(d): c for d, c in s.query(Activity.done, func.count(Activity.id))
            .join(Case, Activity.case_id == Case.id)
            .filter(Case.lawyer_id == u.id, Activity.kind == "Task").group_by(Activity.done)}
    return dict(
        labels=[m.strftime("%b %Y") for m in months],
        totals=dict(clients=s.query(func.count(Client.id)).filter(Client.lawyer_id == u.id).scalar(),
                    cases=len(cases_l), active=sum(by_status.get(k, 0) for k in ACTIVE_STATES), closed=closed,
                    win_rate=round(won / closed * 100, 1) if closed else 0,
                    hearings_7=sum(1 for h in hearings if h <= n + dt.timedelta(days=7)),
                    hearings_30=sum(1 for h in hearings if h <= n + dt.timedelta(days=30)),
                    hearings_all=len(hearings)),
        by_status=by_status, by_category=by_cat, appointments=appt,
        tasks=dict(done=tmap.get(True, 0), pending=tmap.get(False, 0)),
        fees=fees, money=dict(collected=paid_total, outstanding=pending, overdue=overdue),
        by_court=court_stats(s, u, n), no_court=sum(1 for c in cases_l if not c.court_id))

def csv_safe(v):
    v = "" if v is None else str(v)
    return "'" + v if v and v[0] in "=+-@" else v

def xl_safe(v):
    if v is None: return ""
    if isinstance(v, str) and v and v[0] in "=+-@": return "'" + v          # stops formula injection
    return v

def tabular_response(head, rows, name, fmt="csv"):
    """Send rows as an Excel (.xlsx) or CSV download."""
    if fmt == "xlsx":
        wb = Workbook(); ws = wb.active; ws.title = name[:31]
        ws.append(head)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="3E263F")
            c.alignment = Alignment(vertical="center")
        for r in rows:
            ws.append([xl_safe(v) for v in r])
            for cell in ws[ws.max_row]:
                if isinstance(cell.value, dt.date) and not isinstance(cell.value, dt.datetime):
                    cell.number_format = "yyyy-mm-dd"
        for i, col in enumerate(ws.columns, 1):
            ws.column_dimensions[get_column_letter(i)].width = min(45, max(10, max(len(str(c.value or "")) for c in col) + 2))
        ws.freeze_panes = "A2"
        buf = BytesIO(); wb.save(buf)
        return Response(buf.getvalue(), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        headers={"Content-Disposition": f'attachment; filename="{name}.xlsx"'})
    buf = StringIO(); w = csv.writer(buf); w.writerow(head)
    for r in rows: w.writerow([csv_safe(v) for v in r])
    return Response("\ufeff" + buf.getvalue(), media_type="text/csv",
                    headers={"Content-Disposition": f'attachment; filename="{name}.csv"'})

@app.get("/api/reports/export")
def export_report(report: str, fmt: str = "csv", u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    if report == "clients":
        head = ["ID", "Name", "Phone", "Email"]
        rows = [[c.id, c.name, c.phone, c.email] for c in s.query(Client).filter_by(lawyer_id=u.id)]
    elif report == "cases":
        head = ["Case No", "Court case no.", "Title", "Case type", "Category", "Status", "Court", "Opposite party", "Client ID", "Client", "Started", "Closed", "Duration", "Outcome", "What happened"]
        rows = [[c.case_no, c.official_no, c.title, c.case_type, c.category, c.status, c.court_name, c.opposite_party, client_code(c.client_id), n, case_start(c),
                 c.closing_date if (c.status in DONE_STATES and c.closing_date) else "",
                 case_span(case_start(c), c.closing_date if c.status in DONE_STATES else None)["text"],
                 c.outcome or "", c.outcome_details if c.status in DONE_STATES else ""]
                for c, n in s.query(Case, Client.name).join(Client, Case.client_id == Client.id).filter(Case.lawyer_id == u.id)]
    elif report == "payments":
        head = ["Receipt", "Case No", "Client", "Type", "Description", "Fee", "Paid", "Balance", "Status", "Due date", "Last payment"]
        rows = [[p.receipt_no, no, cl, p.kind, p.description, float(p.amount), got(p), bal(p),
                 {"partial": "Partially Paid", "paid": "Paid"}.get(p.status, "Pending"),
                 p.due_date or "", p.paid_at.strftime("%Y-%m-%d") if p.paid_at else ""]
                for p, no, cl in s.query(Payment, Case.case_no, Client.name).join(Case, Payment.case_id == Case.id)
                .join(Client, Case.client_id == Client.id).filter(Case.lawyer_id == u.id)]
    elif report == "appointments":
        head = ["Title", "Type", "Starts", "Ends", "Location"]
        rows = [[a.title, a.kind, a.starts_at.strftime("%Y-%m-%d %H:%M"),
                 a.ends_at.strftime("%Y-%m-%d %H:%M"), a.location]
                for a in s.query(Appointment).filter_by(lawyer_id=u.id).order_by(Appointment.starts_at)]
    elif report == "courts":
        head = ["Court", "Type", "City", "Address", "Phone", "Cases", "Upcoming hearings"]
        rows = [[c["name"], c["type"], c["city"], c["address"], c["phone"], c["cases"], c["hearings"]]
                for c in court_stats(s, u, dt.datetime.now())]
    elif report == "durations":
        st = duration_stats(duration_rows(s, u))
        head = ["Group", "Name", "Closed cases", "Average days", "Average time", "Won", "Lost"]
        rows = [["All", "All closed cases", st["closed"], st["avg_days"], st["avg_text"], st["won"], st["lost"]]]
        rows += [["Category", g["name"], g["count"], g["avg_days"], g["avg_text"], g["won"], g["lost"]] for g in st["by_category"]]
        rows += [["Court type", g["name"], g["count"], g["avg_days"], g["avg_text"], g["won"], g["lost"]] for g in st["by_court_type"]]
    elif report == "workload":
        w = report_workload(u, s)
        head = ["Period", "Hearings", "Tasks due", "Meetings", "Total"]
        rows = [[lab, a, b, c, a + b + c] for lab, a, b, c in zip(w["weeks"], w["hearings"], w["tasks"], w["meetings"])]
    else:
        raise HTTPException(422, "Unknown report type")
    return tabular_response(head, rows, f"{report}-report", "xlsx" if fmt == "xlsx" else "csv")

@app.get("/api/conflicts/check")                         # live check while the lawyer fills in a case form
def conflicts_check(party: str = "", client_id: int = 0, exclude_case: int = 0, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    return dict(conflicts=find_conflicts(s, u, party[:150], client_id, exclude_case))

@app.get("/api/reports/durations")
def report_durations(u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    return duration_stats(duration_rows(s, u))

@app.get("/api/reports/workload")
def report_workload(u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    today = dt.date.today(); day0 = dt.datetime.combine(today, dt.time()); end = day0 + dt.timedelta(days=28)
    open_cases = s.query(func.count(Case.id)).filter(Case.lawyer_id == u.id, Case.status.notin_(DONE_STATES)).scalar()
    hear = [h for (h,) in s.query(Hearing.hearing_at).join(Case, Hearing.case_id == Case.id).filter(
        Case.lawyer_id == u.id, Hearing.status == "Scheduled", Hearing.hearing_at >= day0, Hearing.hearing_at < end)]
    tasks = [d for (d,) in s.query(CaseDeadline.due_date).join(Case, CaseDeadline.case_id == Case.id).filter(
        Case.lawyer_id == u.id, CaseDeadline.assigned_to == "lawyer", CaseDeadline.status.in_(OPEN_STATES),
        CaseDeadline.due_date >= today, CaseDeadline.due_date < today + dt.timedelta(days=28))]
    meets = [a for (a,) in s.query(Appointment.starts_at).filter(
        Appointment.lawyer_id == u.id, Appointment.kind == "meeting", Appointment.starts_at >= day0, Appointment.starts_at < end)]
    task_base = s.query(func.count(CaseDeadline.id)).join(Case, CaseDeadline.case_id == Case.id).filter(
        Case.lawyer_id == u.id, CaseDeadline.assigned_to == "lawyer", CaseDeadline.status.in_(OPEN_STATES))
    open_tasks = task_base.scalar()
    overdue = task_base.filter(CaseDeadline.due_date < today).scalar()

    def bucket(vals):                                    # four 7-day buckets starting today
        out = [0] * 4
        for v in vals:
            d = v.date() if isinstance(v, dt.datetime) else v
            i = (d - today).days // 7
            if 0 <= i < 4: out[i] += 1
        return out
    h, t, mt = bucket(hear), bucket(tasks), bucket(meets)
    next7 = h[0] + t[0] + mt[0]
    level = "Light" if next7 <= 5 else "Moderate" if next7 <= 12 else "Heavy"     # simple indicator, adjust the limits to taste
    weeks = [f"{today + dt.timedelta(days=7 * i):%b %d} - {today + dt.timedelta(days=7 * i + 6):%b %d}" for i in range(4)]
    clients = s.query(Client.name, func.count(Case.id)).join(Case, Case.client_id == Client.id).filter(
        Case.lawyer_id == u.id, Case.status.notin_(DONE_STATES)).group_by(Client.id, Client.name).order_by(func.count(Case.id).desc()).limit(10).all()
    return dict(open_cases=open_cases, open_tasks=open_tasks, overdue_tasks=overdue, next7=next7, level=level,
                weeks=weeks, hearings=h, tasks=t, meetings=mt, clients=[dict(name=n, cases=c) for n, c in clients])

# ======================= GLOBAL SEARCH =======================
def parse_day(q):
    for f in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try: return dt.datetime.strptime(q, f).date()
        except ValueError: pass
    return None

@app.get("/api/search")
def global_search(q: str = Query(min_length=2, max_length=60), u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    q = q.strip(); like = f"%{q}%"
    cl = s.query(Client).filter(Client.lawyer_id == u.id, Client.name.like(like) | Client.phone.like(like)
            | Client.email.like(like) | (Client.id == (int(q) if q.isdigit() else -1))).limit(6)
    cs = s.query(Case, Client.name).join(Client, Case.client_id == Client.id).filter(Case.lawyer_id == u.id,
            Case.case_no.like(like) | Case.title.like(like) | Case.category.like(like) | Case.status.like(like)
            | Client.name.like(like)).order_by(Case.updated_at.desc()).limit(6)
    dc = s.query(Document, Case.case_no).join(Case, Document.case_id == Case.id).filter(Document.lawyer_id == u.id,
            Document.name.like(like) | Document.category.like(like)).limit(6)
    ap = s.query(Appointment).filter(Appointment.lawyer_id == u.id)
    day = parse_day(q)
    if day:
        start = dt.datetime.combine(day, dt.time())
        ap = ap.filter(Appointment.starts_at >= start, Appointment.starts_at < start + dt.timedelta(days=1))
    else:
        ap = ap.filter(Appointment.title.like(like) | Appointment.location.like(like))
    ap = ap.order_by(Appointment.starts_at.desc()).limit(6)
    return dict(
        clients=[dict(title=c.name, sub=f"ID {c.id} · {c.phone or c.email or 'no contact details'}",
                      url=f"/static/client.html?id={c.id}") for c in cl],
        cases=[dict(title=f"{c.case_no} · {c.title}", sub=f"{n} · {c.category} · {c.status}",
                    url=f"/static/workspace.html?id={c.id}") for c, n in cs],
        documents=[dict(title=d.name, sub=f"{no} · {d.category} · {d.status}",
                        url=f"/static/documents.html?q={quote(d.name)}") for d, no in dc],
        appointments=[dict(title=a.title, sub=f"{a.kind.capitalize()} · {a.starts_at:%b %d, %Y %H:%M}",
                           url=f"/static/calendar.html?date={a.starts_at:%Y-%m-%d}") for a in ap])

# ======================= ARCHIVE & CLIENT FILE EXPORT =======================
class ArchiveIn(BaseModel):
    archived: bool

@app.patch("/api/clients/{cid}/archive")
def archive_client(cid: int, d: ArchiveIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    c = lawyer_client(cid, u, s)
    if d.archived:
        open_cases = [x.case_no for x in s.query(Case).filter_by(client_id=c.id) if x.status not in DONE_STATES]
        if open_cases: raise HTTPException(409, "Close these cases first: " + ", ".join(open_cases))
    c.is_archived = d.archived
    log(s, u.id, "archive_client" if d.archived else "restore_client", f"client {c.id}")
    s.commit(); return {"ok": True}

def safe_name(n):
    return "".join(ch for ch in n if ch not in '\\/:*?"<>|')[:120] or "file"

def client_file_data(s, c, u):
    out = dict(generated=dt.datetime.now().strftime("%Y-%m-%d %H:%M"), lawyer=u.name,
               client=dict(id=c.id, name=c.name, phone=c.phone, email=c.email, archived=c.is_archived), cases=[])
    for cs in s.query(Case).filter_by(client_id=c.id).order_by(Case.id):
        ct = s.get(Court, cs.court_id) if cs.court_id else None
        acts = s.query(Activity).filter_by(case_id=cs.id).all()
        acts.sort(key=lambda a: a.event_at or a.created_at)
        out["cases"].append(dict(
            case_no=cs.case_no, title=cs.title, category=cs.category, status=cs.status, outcome=cs.outcome or "",
            opened=cs.opened_at.strftime("%Y-%m-%d"), description=cs.description or "", notes=cs.notes or "",
            court=cs.court_name or "", court_address=", ".join(p for p in [ct.address, ct.city] if p) if ct else "",
            room=cs.court_room or "", judge=cs.judge or "",
            timeline=[dict(at=(a.event_at or a.created_at).strftime("%Y-%m-%d %H:%M"), type=a.kind, title=a.title,
                           details=a.details, done=a.done, shared=a.visible) for a in acts],
            documents=[dict(id=d.id, name=d.name, category=d.category, status=d.status, shared=d.shared,
                            uploaded=d.uploaded_at.strftime("%Y-%m-%d")) for d in s.query(Document).filter_by(case_id=cs.id)],
            payments=[dict(id=p.id, kind=p.kind, description=p.description, amount=float(p.amount), amount_paid=got(p), status=p.status,
                           due=str(p.due_date or ""), paid=p.paid_at.strftime("%Y-%m-%d") if p.paid_at else "",
                           receipt=p.receipt_no) for p in s.query(Payment).filter_by(case_id=cs.id)]))
    return out

def client_file_pdf(data):
    buf = BytesIO(); pdf = canvas.Canvas(buf, pagesize=A4); w, h = A4; y = [h - 50]
    def line(text, size=10, bold=False, indent=0, gap=4):
        font = "Helvetica-Bold" if bold else PDF_FONT
        for part in simpleSplit(str(text), font, size, w - 90 - indent) or [""]:
            if y[0] < 60: pdf.showPage(); y[0] = h - 50
            pdf.setFont(font, size); pdf.drawString(45 + indent, y[0], part); y[0] -= size + gap
    c = data["client"]
    line("JURISNOVA - Client file", 18, True, gap=8)
    line(f"Prepared {data['generated']} by {data['lawyer']}", 9); line("", 6)
    line(c["name"], 14, True)
    line(f"Client ID {c['id']}  |  {c['phone'] or 'no phone'}  |  {c['email'] or 'no email'}")
    for cs in data["cases"]:
        line("", 8); line(f"{cs['case_no']}  {cs['title']}", 12, True)
        line(f"{cs['category']}  |  {cs['status']}" + (f" ({cs['outcome']})" if cs["outcome"] else "") + f"  |  opened {cs['opened']}")
        court = ", ".join(x for x in [cs["court"], cs["court_address"], ("Room " + cs["room"]) if cs["room"] else "",
                                      ("Judge " + cs["judge"]) if cs["judge"] else ""] if x)
        if court: line("Court: " + court)
        if cs["description"]: line("Description: " + cs["description"])
        if cs["notes"]: line("Private notes: " + cs["notes"])
        line("Timeline", 11, True)
        for t in cs["timeline"]:
            line(f"{t['at']}  [{t['type']}{', done' if t['done'] else ''}{', shared' if t['shared'] else ''}]  {t['title']}"
                 + (f" - {t['details']}" if t["details"] else ""), 9, indent=10, gap=3)
        if not cs["timeline"]: line("None", 9, indent=10)
        line("Documents", 11, True)
        for d in cs["documents"]: line(f"{d['uploaded']}  {d['name']}  ({d['category']}, {d['status']})", 9, indent=10, gap=3)
        if not cs["documents"]: line("None", 9, indent=10)
        line("Payments", 11, True)
        for p in cs["payments"]:
            line(f"{pdf_money(p['amount'])}  {p['kind']}  {p['status']}" + (f"  paid {pdf_money(p['amount_paid'])}" if p["amount_paid"] else "")
                 + (f"  receipt {p['receipt']}" if p["receipt"] else "")
                 + (f"  due {p['due']}" if p["due"] and p["status"] in PENDING_STATES else ""), 9, indent=10, gap=3)
        if not cs["payments"]: line("None", 9, indent=10)
    pdf.save(); return buf.getvalue()

@app.get("/api/clients/{cid}/panel")
def client_panel(cid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    """Money and history for ONE client across all of their cases (each row says which case it belongs to)."""
    c = lawyer_client(cid, u, s)
    cs = {x.id: x for x in s.query(Case).filter_by(client_id=c.id, lawyer_id=u.id)}
    ids = list(cs) or [0]
    paid = lambda p: float(p.amount) if p.status == "paid" else float(p.amount_paid or 0)
    pays = s.query(Payment).filter(Payment.case_id.in_(ids)).order_by(Payment.id.desc()).all()
    exps = s.query(CaseExpense).filter(CaseExpense.case_id.in_(ids)).order_by(CaseExpense.expense_date.desc()).all()
    docs = s.query(Document).filter(Document.case_id.in_(ids)).all()
    cons = s.query(Consultation).filter_by(client_id=c.id, lawyer_id=u.id).all()
    n = dt.datetime.now(); ev = []
    cn = lambda i: cs[i].case_no if i in cs else ""
    appts = s.query(Appointment).filter(Appointment.lawyer_id == u.id, Appointment.kind != "deadline",
                                        (Appointment.client_id == c.id) | Appointment.case_id.in_(ids)).order_by(Appointment.starts_at.desc()).limit(40).all()
    tasks = s.query(CaseDeadline).filter(CaseDeadline.case_id.in_(ids)).order_by(CaseDeadline.due_date).all()
    ups = s.query(CaseProgress).filter(CaseProgress.case_id.in_(ids)).order_by(CaseProgress.update_date.desc(), CaseProgress.id.desc()).limit(60).all()
    checklist = [dict(r, case_status=cs[cid_].status) for cid_ in sorted(cs, key=lambda i: cs[i].status in DONE_STATES) if cid_ in cs for r in checklist_rows(s, cs[cid_])]
    ev += [dict(type="Case", case_no=cn(a.case_id), case_id=a.case_id, title=a.title, details=a.details, at=(a.event_at or a.created_at).isoformat()) for a in s.query(Activity).filter(Activity.case_id.in_(ids))]
    ev += [dict(type="Document", case_no=cn(d.case_id), case_id=d.case_id, title=f"Document uploaded: {d.name}", details=f"{d.category} - {d.status}", at=d.uploaded_at.isoformat()) for d in docs]
    ev += [dict(type="Payment", case_no=cn(p.case_id), case_id=p.case_id, title=f"Payment received: {p.kind} Rs. {paid(p):,.0f}", details=p.receipt_no, at=p.paid_at.isoformat()) for p in pays if p.paid_at]
    ev += [dict(type="Expense", case_no=cn(e.case_id), case_id=e.case_id, title=f"Expense: {e.description}", details=f"Rs. {float(e.amount):,.0f} - {e.category}", at=e.created_at.isoformat()) for e in exps]
    ev += [dict(type="Progress", case_no=cn(p.case_id), case_id=p.case_id, title=f"Progress: {p.stage}" + (" (reversed)" if p.voided else ""), details=p.description[:200], at=p.created_at.isoformat())
           for p in s.query(CaseProgress).filter(CaseProgress.case_id.in_(ids))]
    ev += [dict(type="Consultation", case_no=cn(x.case_id) if x.case_id else "", case_id=x.case_id, title=f"Consultation {x.status.lower()} ({x.mode})", details=x.note or "", at=x.preferred_at.isoformat()) for x in cons]
    if c.created_at: ev.append(dict(type="Profile", case_no="", case_id=None, title="Client added", details="", at=c.created_at.isoformat()))
    ev += [dict(type="Profile", case_no="", case_id=None, title="Client profile updated", details=a.detail.split(" - ", 1)[-1], at=a.created_at.isoformat())
           for a in s.query(AuditLog).filter(AuditLog.action == "client_profile_edit", AuditLog.detail.like(f"client:{c.id} - %"))]
    ev.sort(key=lambda x: x["at"], reverse=True)
    return dict(payments=dict(total=sum(float(p.amount) for p in pays), paid=sum(paid(p) for p in pays),
                items=[dict(id=p.id, case_id=p.case_id, case_no=cn(p.case_id), kind=p.kind, description=p.description, amount=float(p.amount), paid=paid(p), status=p.status,
                            due=p.due_date.isoformat() if p.due_date else "", receipt=p.receipt_no, method=p.method or "", reference=p.reference or "", claim=claim_of(p)) for p in pays]),
                expenses=dict(total=sum(float(e.amount) for e in exps),
                items=[dict(id=e.id, case_id=e.case_id, case_no=cn(e.case_id), category=e.category, description=e.description, amount=float(e.amount), date=e.expense_date.isoformat(), status=e.status) for e in exps]),
                appointments=[dict(id=a.id, title=a.title, kind=a.kind, start=a.starts_at.isoformat(), end=a.ends_at.isoformat(), location=a.location, case_no=cn(a.case_id),
                                   upcoming=a.starts_at >= n) for a in appts],
                tasks=[dict(id=d.id, case_id=d.case_id, case_no=cn(d.case_id), title=d.title, description=d.description, due=d.due_date.isoformat(), assigned_to=d.assigned_to,
                            status=d.status, overdue=d.status in OPEN_STATES and d.due_date < n.date()) for d in tasks],
                updates=[dict(id=p.id, case_id=p.case_id, case_no=cn(p.case_id), stage=p.stage, stage_status=p.stage_status, update_date=p.update_date.isoformat(), description=p.description,
                              next_action=p.next_action, next_action_date=p.next_action_date.isoformat() if p.next_action_date else "", voided=p.voided) for p in ups],
                checklist=checklist, activity=ev[:150])

@app.get("/api/clients/{cid}/export")
def export_client(cid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    c = lawyer_client(cid, u, s)
    data = client_file_data(s, c, u)
    zbuf = BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("client-file.pdf", client_file_pdf(data))
        z.writestr("client-file.json", json.dumps(data, ensure_ascii=False, indent=2))
        for cs in s.query(Case).filter_by(client_id=c.id):
            for d in s.query(Document).filter_by(case_id=cs.id):
                path = UPLOADS / d.stored_name
                if path.exists(): z.write(path, f"documents/{cs.case_no}/{d.id}-{safe_name(d.name)}")
            for p in [x for x in s.query(Payment).filter_by(case_id=cs.id) if got(x) > 0 and x.paid_at]:
                z.writestr(f"receipts/{p.receipt_no}.pdf", build_receipt(p, cs, c, u).getvalue())
    zbuf.seek(0)
    log(s, u.id, "export_client", f"client {c.id}"); s.commit()
    return StreamingResponse(zbuf, media_type="application/zip",
                             headers={"Content-Disposition": f'attachment; filename="client-{c.id}-file.zip"'})

# ======================= ADMIN (account metadata only) =======================
def admin_counts(s):
    return (dict(s.query(Client.lawyer_id, func.count(Client.id)).group_by(Client.lawyer_id).all()),
            dict(s.query(Case.lawyer_id, func.count(Case.id)).group_by(Case.lawyer_id).all()))

def user_row(x, cl_n, cs_n):
    return dict(id=x.id, name=x.name, email=x.email, phone=x.phone, role=x.role, active=x.is_active, verified=x.verified,
                bar_no=x.bar_no, city=x.city, firm=x.firm, years_exp=x.years_exp, practice_areas=x.practice_areas,
                joined=x.created_at.strftime("%b %d, %Y"), last_login=x.last_login.isoformat() if x.last_login else None,
                clients=cl_n.get(x.id, 0), cases=cs_n.get(x.id, 0))

@app.get("/api/admin/overview")
def admin_overview(u: User = Depends(require("admin")), s: Session = Depends(db)):
    n = dt.datetime.now()
    cnt = lambda q: q.scalar() or 0
    days = [(n - dt.timedelta(days=i)).date() for i in range(13, -1, -1)]
    first = dt.datetime.combine(days[0], dt.time())
    per_day, signups = {d: 0 for d in days}, {d: 0 for d in days}
    for (ts,) in s.query(AuditLog.created_at).filter(AuditLog.action == "login", AuditLog.created_at >= first):
        if ts.date() in per_day: per_day[ts.date()] += 1
    for (ts,) in s.query(User.created_at).filter(User.created_at >= first):
        if ts.date() in signups: signups[ts.date()] += 1
    since = lambda **k: n - dt.timedelta(**k)
    pend = s.query(User).filter(User.role == "lawyer", User.verified == False, User.is_active == True)
    cl_n, cs_n = admin_counts(s)
    return dict(
        roles=dict(s.query(User.role, func.count(User.id)).group_by(User.role).all()),
        disabled=cnt(s.query(func.count(User.id)).filter(User.is_active == False)),
        new_7=cnt(s.query(func.count(User.id)).filter(User.created_at >= since(days=7))),
        active_7=cnt(s.query(func.count(User.id)).filter(User.last_login >= since(days=7))),
        logins_24=cnt(s.query(func.count(AuditLog.id)).filter(AuditLog.action == "login", AuditLog.created_at >= since(days=1))),
        failed_24=cnt(s.query(func.count(AuditLog.id)).filter(AuditLog.action == "login_failed", AuditLog.created_at >= since(days=1))),
        pending_lawyers=pend.count(),
        pending_list=[user_row(x, cl_n, cs_n) for x in pend.order_by(User.id.desc()).limit(5)],
        usage=dict(cases=cnt(s.query(func.count(Case.id))), documents=cnt(s.query(func.count(Document.id))),
                   storage_mb=round(float(cnt(s.query(func.sum(Document.size)))) / 1048576, 1),
                   messages=cnt(s.query(func.count(Message.id))), appointments=cnt(s.query(func.count(Appointment.id))),
                   consultations=cnt(s.query(func.count(Consultation.id)))),
        login_labels=[d.strftime("%b %d") for d in days], login_counts=[per_day[d] for d in days],
        signup_counts=[signups[d] for d in days])

def admin_user_query(s, q, role, status, verified):
    qs = s.query(User)
    if q: qs = qs.filter(User.name.like(f"%{q}%") | User.email.like(f"%{q}%") | User.bar_no.like(f"%{q}%") | User.city.like(f"%{q}%"))
    if role in ("lawyer", "client", "admin"): qs = qs.filter(User.role == role)
    if status == "active": qs = qs.filter(User.is_active == True)
    elif status == "disabled": qs = qs.filter(User.is_active == False)
    if verified == "yes": qs = qs.filter(User.role == "lawyer", User.verified == True)
    elif verified == "no": qs = qs.filter(User.role == "lawyer", User.verified == False)
    return qs

@app.get("/api/admin/users")
def admin_users(q: str = "", role: str = "", status: str = "", verified: str = "", page: int = 1, size: int = 25,
                u: User = Depends(require("admin")), s: Session = Depends(db)):
    qs = admin_user_query(s, q, role, status, verified)
    size, page = max(1, min(size, 100)), max(1, page)
    cl_n, cs_n = admin_counts(s)
    rows = qs.order_by(User.id.desc()).offset((page - 1) * size).limit(size).all()
    return dict(total=qs.count(), page=page, size=size,
                items=[dict(user_row(x, cl_n, cs_n), self=x.id == u.id) for x in rows])

@app.get("/api/admin/users/{uid}")                     # account details and counts only, never case content
def admin_user(uid: int, u: User = Depends(require("admin")), s: Session = Depends(db)):
    t = s.get(User, uid)
    if not t: raise HTTPException(404, "User not found")
    cl_n, cs_n = admin_counts(s)
    out = dict(user_row(t, cl_n, cs_n), self=t.id == u.id, office_address=t.office_address,
               has_security=bool(t.sec_a_hash), recovery_codes=s.query(func.count(RecoveryCode.id)).filter_by(user_id=t.id, used=False).scalar())
    if t.role == "lawyer":
        out["documents"] = s.query(func.count(Document.id)).filter(Document.lawyer_id == t.id).scalar()
    if t.role == "client":
        cl = my_client(t, s)
        out["lawyer"] = s.get(User, cl.lawyer_id).name if cl else None
    recent = s.query(AuditLog).filter_by(user_id=t.id).order_by(AuditLog.id.desc()).limit(8)
    out["recent"] = [dict(at=a.created_at.isoformat(), action=a.action, detail=a.detail) for a in recent]
    return out

class ActiveIn(BaseModel):
    active: bool

@app.patch("/api/admin/users/{uid}/active")
def admin_active(uid: int, d: ActiveIn, u: User = Depends(require("admin")), s: Session = Depends(db)):
    t = s.get(User, uid)
    if not t: raise HTTPException(404, "User not found")
    if t.id == u.id: raise HTTPException(409, "You cannot disable your own account")
    t.is_active = d.active
    log(s, u.id, "enable_user" if d.active else "disable_user", t.email)
    s.commit(); return {"ok": True}

class VerifyIn(BaseModel):
    verified: bool

@app.patch("/api/admin/users/{uid}/verify")
def admin_verify(uid: int, d: VerifyIn, u: User = Depends(require("admin")), s: Session = Depends(db)):
    t = s.get(User, uid)
    if not t or t.role != "lawyer": raise HTTPException(404, "Lawyer not found")
    t.verified = d.verified
    log(s, u.id, "verify_lawyer" if d.verified else "unverify_lawyer", t.email)
    notify(s, t.id, "account", "Your profile is verified" if d.verified else "Verification removed",
           "Clients now see a Verified badge next to your name." if d.verified else "Please contact the administrator.")
    s.commit(); return {"ok": True}

@app.post("/api/admin/users/{uid}/reset-link")
def admin_reset(uid: int, u: User = Depends(require("admin")), s: Session = Depends(db)):
    t = s.get(User, uid)
    if not t: raise HTTPException(404, "User not found")
    link = reset_link_for(s, t)
    log(s, u.id, "reset_link_sent", t.email); s.commit()
    if os.getenv("SMTP_HOST"):        # the link goes only to the user's own inbox, never back to the admin
        threading.Thread(target=send_email, daemon=True, args=(t.email, "Reset your JurisNova password",
            f"Hello {t.name},\n\nAn administrator started a password reset for your account. "
            f"Use this link within 30 minutes:\n{link}\n\nIf you did not expect this, contact support.")).start()
        return {"message": f"Reset link emailed to {t.email}"}
    print("\nPASSWORD RESET LINK (dev mode, SMTP not configured):", link, "\n")
    return {"message": "SMTP is not configured: the link was printed in the server terminal (dev mode)"}

@app.get("/api/admin/activity")
def admin_activity(action: str = "", q: str = "", limit: int = 100, u: User = Depends(require("admin")), s: Session = Depends(db)):
    qs = s.query(AuditLog, User.name, User.email).outerjoin(User, AuditLog.user_id == User.id)
    if action: qs = qs.filter(AuditLog.action == action)
    if q: qs = qs.filter(AuditLog.detail.like(f"%{q}%") | User.email.like(f"%{q}%") | User.name.like(f"%{q}%"))
    rows = qs.order_by(AuditLog.id.desc()).limit(max(1, min(limit, 300)))
    return [dict(at=a.created_at.isoformat(), who=f"{n} ({e})" if n else "Unknown / not signed in",
                 action=a.action, detail=a.detail) for a, n, e in rows]

@app.get("/api/admin/activity/actions")
def admin_activity_actions(u: User = Depends(require("admin")), s: Session = Depends(db)):
    return sorted(a for (a,) in s.query(AuditLog.action).distinct())

@app.get("/api/admin/export/users")
def admin_export_users(fmt: str = "csv", u: User = Depends(require("admin")), s: Session = Depends(db)):
    head = ["ID", "Name", "Email", "Role", "Phone", "Status", "Verified", "Enrollment no.", "City", "Firm", "Joined", "Last login"]
    rows = [[x.id, x.name, x.email, x.role, x.phone, "active" if x.is_active else "disabled",
             ("yes" if x.verified else "no") if x.role == "lawyer" else "", x.bar_no, x.city, x.firm,
             x.created_at.strftime("%Y-%m-%d"), x.last_login.strftime("%Y-%m-%d %H:%M") if x.last_login else ""]
            for x in s.query(User).order_by(User.id)]
    return tabular_response(head, rows, "users", "xlsx" if fmt == "xlsx" else "csv")

# ---------- admin: case monitoring, reports and settings. Counts only: the administrator never sees case content.
def month_starts(n, count):
    first = n.replace(day=1, hour=0, minute=0, second=0, microsecond=0); out = []
    y, m = first.year, first.month
    for i in range(count - 1, -1, -1):
        mm = m - i; yy = y
        while mm < 1: mm += 12; yy -= 1
        out.append(dt.datetime(yy, mm, 1))
    return out

@app.get("/api/admin/case-monitor")
def admin_case_monitor(u: User = Depends(require("admin")), s: Session = Depends(db)):
    n = dt.datetime.now(); week = n + dt.timedelta(days=7)
    groups = {"Pending": 0, "Ongoing": 0, "Disposed": 0}
    by_status = dict(s.query(Case.status, func.count(Case.id)).group_by(Case.status).all())
    for st, c in by_status.items(): groups[status_group(st)] += c
    by_cat = dict(s.query(Case.category, func.count(Case.id)).group_by(Case.category).all())
    outcomes = dict(s.query(Case.final_outcome, func.count(Case.id)).filter(Case.final_outcome.isnot(None)).group_by(Case.final_outcome).all())
    starts = month_starts(n, 6) + [(month_starts(n, 1)[0] + dt.timedelta(days=32)).replace(day=1)]
    opened = [s.query(func.count(Case.id)).filter(Case.opened_at >= a, Case.opened_at < b).scalar() or 0 for a, b in zip(starts, starts[1:])]
    stale_cut = n - dt.timedelta(days=30)
    lawyers = []
    for lw in s.query(User).filter(User.role == "lawyer", User.is_active == True).order_by(User.name):
        ids = [i for (i,) in s.query(Case.id).filter(Case.lawyer_id == lw.id, Case.status.notin_(DONE_STATES))]
        lawyers.append(dict(name=lw.name, city=lw.city, verified=lw.verified, open=len(ids),
            closed=s.query(func.count(Case.id)).filter(Case.lawyer_id == lw.id, Case.status.in_(DONE_STATES)).scalar() or 0,
            hearings_7=s.query(func.count(Hearing.id)).filter(Hearing.case_id.in_(ids), Hearing.status == "Scheduled", Hearing.hearing_at >= n, Hearing.hearing_at < week).scalar() if ids else 0,
            overdue_tasks=s.query(func.count(CaseDeadline.id)).filter(CaseDeadline.case_id.in_(ids), CaseDeadline.status.in_(OPEN_STATES), CaseDeadline.due_date < n.date()).scalar() if ids else 0,
            quiet=s.query(func.count(Case.id)).filter(Case.id.in_(ids), Case.updated_at < stale_cut).scalar() if ids else 0))
    return dict(groups=groups, by_status=by_status, by_category=by_cat, outcomes=outcomes, labels=[m.strftime("%b %Y") for m in starts[:-1]], opened=opened,
                total=sum(groups.values()), quiet=sum(l["quiet"] for l in lawyers), overdue_tasks=sum(l["overdue_tasks"] for l in lawyers), lawyers=lawyers)

def report_table(s):
    n = dt.datetime.now(); starts = month_starts(n, 6); ends = starts[1:] + [(starts[-1] + dt.timedelta(days=32)).replace(day=1)]
    head = ["Month", "New accounts", "New lawyers", "New clients", "Cases opened", "Cases closed", "Hearings", "Documents uploaded", "Consultations", "Messages sent", "Logins"]
    rows = []
    for a, b in zip(starts, ends):
        c = lambda q: q.scalar() or 0
        rows.append([a.strftime("%b %Y"),
            c(s.query(func.count(User.id)).filter(User.created_at >= a, User.created_at < b)),
            c(s.query(func.count(User.id)).filter(User.role == "lawyer", User.created_at >= a, User.created_at < b)),
            c(s.query(func.count(User.id)).filter(User.role == "client", User.created_at >= a, User.created_at < b)),
            c(s.query(func.count(Case.id)).filter(Case.opened_at >= a, Case.opened_at < b)),
            c(s.query(func.count(Case.id)).filter(Case.closing_date >= a.date(), Case.closing_date < b.date())),
            c(s.query(func.count(Hearing.id)).filter(Hearing.hearing_at >= a, Hearing.hearing_at < b)),
            c(s.query(func.count(Document.id)).filter(Document.uploaded_at >= a, Document.uploaded_at < b)),
            c(s.query(func.count(Consultation.id)).filter(Consultation.preferred_at >= a, Consultation.preferred_at < b)),
            c(s.query(func.count(Message.id)).filter(Message.created_at >= a, Message.created_at < b)),
            c(s.query(func.count(AuditLog.id)).filter(AuditLog.action == "login", AuditLog.created_at >= a, AuditLog.created_at < b))])
    return head, rows

@app.get("/api/admin/reports")
def admin_reports(u: User = Depends(require("admin")), s: Session = Depends(db)):
    head, rows = report_table(s); return dict(head=head, rows=rows)

@app.get("/api/admin/export/reports")
def admin_export_reports(fmt: str = "csv", u: User = Depends(require("admin")), s: Session = Depends(db)):
    head, rows = report_table(s); return tabular_response(head, rows, "monthly-report", "xlsx" if fmt == "xlsx" else "csv")

@app.get("/api/admin/system")
def admin_system(u: User = Depends(require("admin")), s: Session = Depends(db)):
    import platform
    cnt = lambda q: q.scalar() or 0
    return dict(database=engine.dialect.name, python=platform.python_version(), server_time=dt.datetime.now().strftime("%d %b %Y, %H:%M"),
                demo_data=os.getenv("SEED_DEMO", "0") == "1", email_on=bool(os.getenv("SMTP_HOST")), app_url=os.getenv("APP_URL", ""),
                secret_key_set=SECRET_SOURCE == "env", secret_source=SECRET_SOURCE,
                users=cnt(s.query(func.count(User.id))), files=cnt(s.query(func.count(Document.id))),
                storage_mb=round(float(cnt(s.query(func.sum(Document.size)))) / 1048576, 1))

@app.get("/api/admin/courts")                            # counts only, never case content
def admin_courts(q: str = "", state: str = "", status: str = "", page: int = 1, size: int = 25,
                 u: User = Depends(require("admin")), s: Session = Depends(db)):
    qs = s.query(Court, User.name).join(User, Court.lawyer_id == User.id)
    if q.strip():
        like = f"%{q.strip()}%"
        qs = qs.filter(Court.name.like(like) | Court.city.like(like) | Court.judge.like(like) | User.name.like(like))
    if state: qs = qs.filter(Court.state == state)
    if status == "active": qs = qs.filter(Court.is_active.is_(True))
    elif status == "inactive": qs = qs.filter(Court.is_active.is_(False))
    size, page = max(1, min(size, 100)), max(1, page)
    total = qs.count()
    rows = qs.order_by(Court.name).offset((page - 1) * size).limit(size).all()
    ids = [c.id for c, _ in rows]
    counts = dict(s.query(Case.court_id, func.count(Case.id)).filter(Case.court_id.in_(ids)).group_by(Case.court_id).all()) if ids else {}
    states = sorted(x for (x,) in s.query(Court.state).filter(Court.state != "").distinct())
    return dict(total=total, page=page, size=size, states=states,
                all=s.query(Court).count(), active=s.query(Court).filter(Court.is_active.is_(True)).count(),
                items=[dict(id=c.id, name=c.name, type=c.court_type, city=c.city, state=c.state, district=c.district,
                            judge=c.judge, room=c.room, active=c.is_active, lawyer=ln, cases=counts.get(c.id, 0))
                       for c, ln in rows])

@app.patch("/api/admin/courts/{cid}/active")
def admin_court_active(cid: int, d: ActiveIn, u: User = Depends(require("admin")), s: Session = Depends(db)):
    c = s.get(Court, cid)
    if not c: raise HTTPException(404, "Court not found")
    c.is_active = d.active
    log(s, u.id, "court_enable" if d.active else "court_disable", c.name)
    s.commit(); return {"ok": True}

@app.get("/api/admin/workload")                          # counts only, never case content
def admin_workload(u: User = Depends(require("admin")), s: Session = Depends(db)):
    today = dt.date.today(); day0 = dt.datetime.combine(today, dt.time())
    lawyers = s.query(User).filter(User.role == "lawyer", User.is_active.is_(True)).order_by(User.name).all()
    open_c = dict(s.query(Case.lawyer_id, func.count(Case.id)).filter(Case.status.notin_(DONE_STATES)).group_by(Case.lawyer_id).all())
    h7 = dict(s.query(Case.lawyer_id, func.count(Hearing.id)).select_from(Hearing).join(Case, Hearing.case_id == Case.id).filter(
        Hearing.status == "Scheduled", Hearing.hearing_at >= day0, Hearing.hearing_at < day0 + dt.timedelta(days=7)).group_by(Case.lawyer_id).all())
    base = s.query(Case.lawyer_id, func.count(CaseDeadline.id)).select_from(CaseDeadline).join(Case, CaseDeadline.case_id == Case.id).filter(
        CaseDeadline.assigned_to == "lawyer", CaseDeadline.status.in_(OPEN_STATES))
    open_t = dict(base.group_by(Case.lawyer_id).all())
    over_t = dict(base.filter(CaseDeadline.due_date < today).group_by(Case.lawyer_id).all())
    return [dict(id=l.id, name=l.name, city=l.city, open_cases=open_c.get(l.id, 0), hearings7=h7.get(l.id, 0),
                 open_tasks=open_t.get(l.id, 0), overdue=over_t.get(l.id, 0)) for l in lawyers]

# ======================= HEARINGS =======================
HMIN = 60                                               # a hearing blocks one hour of the lawyer's calendar

class HearingIn(BaseModel):
    case_id: int
    hearing_at: dt.datetime
    room: str = Field(default="", max_length=40)
    judge: str = Field(default="", max_length=100)
    purpose: str = Field(default="", max_length=200)
    notes: str = Field(default="", max_length=1000)
    visible: bool = False
    status: str = Field(default="Scheduled", pattern="^(Scheduled|Completed|Postponed|Cancelled)$")
    force: bool = False                                  # confirms warnings (travel time); a real overlap can never be forced
    reason: str = Field(default="", max_length=500)      # required when an existing hearing is moved to another time
    by: str = Field(default="", pattern="^(Lawyer|Client|Court|Other|)$")

class OutcomeIn(BaseModel):
    status: str = Field(pattern="^(Completed|Postponed|Cancelled)$")
    outcome: str = Field(default="", max_length=1000)
    next_at: dt.datetime | None = None
    reason: str = Field(default="", max_length=500)      # required for Postponed and Cancelled
    by: str = Field(default="", pattern="^(Lawyer|Client|Court|Other|)$")

def need_reason(reason, by, what):
    """A hearing is never cancelled, postponed or moved without saying who asked and why."""
    if not by: raise HTTPException(422, f"Please choose who asked for the hearing to be {what}")
    if len((reason or "").strip()) < 5: raise HTTPException(422, f"Please write the reason the hearing is {what} (at least 5 characters)")

def hearing_loc(s, case, room=""):
    ct = s.get(Court, case.court_id) if case.court_id else None
    loc = ", ".join(p for p in ([ct.name, ct.address, ct.city] if ct else [case.court_name]) if p)
    room = room or case.court_room or (ct.room if ct else "")
    if loc and room: loc += f" · Room {room}"
    return loc[:150]

def courtroom_warnings(s, u, case, start, room, exclude_id=None):
    """Warn when another lawyer's hearing already uses the same courtroom at an overlapping time.
    Only the room and time are revealed, never the other lawyer's case."""
    ct = s.get(Court, case.court_id) if case.court_id else None
    room = (room or case.court_room or (ct.room if ct else "") or "").strip()
    if not ct or not room: return []
    end = start + dt.timedelta(minutes=HMIN)
    q = (s.query(Hearing).join(Court, Hearing.court_id == Court.id)
         .filter(func.lower(Court.name) == ct.name.lower(),
                 func.lower(Court.city) == (ct.city or "").lower(),
                 func.lower(Hearing.room) == room.lower(),
                 Court.lawyer_id != u.id,
                 Hearing.status == "Scheduled",
                 Hearing.hearing_at < end,
                 Hearing.hearing_at > start - dt.timedelta(minutes=HMIN)))
    if exclude_id: q = q.filter(Hearing.id != exclude_id)
    return [f"courtroom {room} at {ct.name} already has a hearing booked at {h.hearing_at:%H:%M}" for h in q.limit(3)]

def hearing_checks(s, u, case, start, exclude_id=None, room=""):
    """Conflicts block saving. Warnings (travel between courts) need the lawyer's confirmation."""
    end = start + dt.timedelta(minutes=HMIN); conflicts, warnings = [], []
    q = s.query(Appointment).filter(Appointment.lawyer_id == u.id, Appointment.kind != "deadline",
                                    Appointment.starts_at < end, Appointment.ends_at > start)
    if exclude_id: q = q.filter(Appointment.hearing_id.is_(None) | (Appointment.hearing_id != exclude_id))
    for a in q: conflicts.append(f"'{a.title}' at {a.starts_at:%b %d, %H:%M}")
    day0 = dt.datetime.combine(start.date(), dt.time())
    others = s.query(Hearing, Case.title).join(Case, Hearing.case_id == Case.id).filter(
        Case.lawyer_id == u.id, Hearing.status == "Scheduled", Hearing.hearing_at >= day0, Hearing.hearing_at < day0 + dt.timedelta(days=1))
    if exclude_id: others = others.filter(Hearing.id != exclude_id)
    for h2, t2 in others:
        if h2.court_id == case.court_id: continue
        s2, e2 = h2.hearing_at, h2.hearing_at + dt.timedelta(minutes=HMIN)
        gap = (start - e2).total_seconds() / 60 if start >= e2 else (s2 - end).total_seconds() / 60
        if 0 <= gap < 60: warnings.append(f"only {int(gap)} min from '{t2}' at {s2:%H:%M} in a different court (travel time)")
    warnings += courtroom_warnings(s, u, case, start, room, exclude_id)
    return conflicts, warnings

def save_hearing(s, u, case, d, h=None, log_activity=True):
    """Create (h=None) or update a hearing and keep its calendar entry, the case timeline and notifications in step."""
    ct = s.get(Court, case.court_id) if case.court_id else None
    start = d["hearing_at"]; status = d.get("status", "Scheduled")
    if status == "Scheduled":
        if start < dt.datetime.now() - dt.timedelta(minutes=1) and (h is None or start != h.hearing_at):
            raise HTTPException(422, "Choose a future time, or set the status to Completed to log a past hearing")
        room = d.get("room") or (h.room if h else "") or case.court_room or (ct.room if ct else "")
        conflicts, warnings = hearing_checks(s, u, case, start, h.id if h else None, room)
        if conflicts: raise HTTPException(409, "Conflicts with " + "; ".join(conflicts))
        if warnings and not d.get("force"): raise HTTPException(409, "Warning: " + "; ".join(warnings) + ". Confirm to save anyway.")
    new = h is None
    if new: h = Hearing(case_id=case.id, created_by=u.id)
    moved = (not new) and h.hearing_at != start
    old_at = h.hearing_at if moved else None
    reason, by = (d.get("reason") or "").strip(), d.get("by") or ""
    h.court_id, h.hearing_at, h.status = case.court_id, start, status
    if moved:
        h.previous_at, h.reschedule_count = old_at, (h.reschedule_count or 0) + 1
        h.reason, h.changed_by = reason, by
    h.room = d.get("room") or h.room or case.court_room or (ct.room if ct else "")
    h.judge = d.get("judge") or h.judge or case.judge or (ct.judge if ct else "")
    h.purpose, h.notes = d.get("purpose", h.purpose or ""), d.get("notes", h.notes or "")
    h.visible = d.get("visible", h.visible)
    if new: s.add(h); s.flush()
    a = s.query(Appointment).filter_by(hearing_id=h.id).first()
    if h.status == "Scheduled":
        if not a:
            a = Appointment(lawyer_id=u.id, case_id=case.id, kind="hearing", hearing_id=h.id, title="", starts_at=start, ends_at=start)
            s.add(a)
        a.title, a.starts_at, a.ends_at = f"Hearing: {case.title}", start, start + dt.timedelta(minutes=HMIN)
        a.location, a.client_id = hearing_loc(s, case, h.room), (case.client_id if h.visible else None)
    elif a: s.delete(a)
    cu = s.get(Client, case.client_id).user_id
    if (new or moved) and h.status == "Scheduled":
        msg = f"{case.case_no}: {start:%b %d, %H:%M}" + (f" · {h.purpose}" if h.purpose else "")
        if moved: msg = f"{case.case_no}: moved from {old_at:%b %d, %H:%M} to {start:%b %d, %H:%M}" + (f" · Reason ({by}): {reason}" if reason else "")
        msg = msg[:290]
        notify(s, u.id, "reschedule" if moved else "hearing", ("Hearing rescheduled" if moved else "Hearing scheduled"), msg)
        if h.visible and cu: notify(s, cu, "reschedule" if moved else "hearing", ("Hearing rescheduled" if moved else "Hearing scheduled"), msg)
    if log_activity and (new or moved):
        s.add(Activity(case_id=case.id, kind="Hearing" if new else "Update", title=("Hearing scheduled: " if new else "Hearing rescheduled: ") + (h.purpose or "Hearing"),
                       details=(f"{start:%b %d, %Y %H:%M} (was {old_at:%b %d, %Y %H:%M}). Reason ({by}): {reason}" if moved else f"{start:%b %d, %Y %H:%M}")[:500],
                       event_at=start, visible=h.visible))
    case.updated_at = dt.datetime.now()
    return h

def own_hearing(hid, u, s):
    row = s.query(Hearing, Case).join(Case, Hearing.case_id == Case.id).filter(Hearing.id == hid, Case.lawyer_id == u.id).first()
    if not row: raise HTTPException(404, "Hearing not found")
    return row

def hearing_row(h, case, client_name, court, n):
    return dict(id=h.id, case_id=case.id, case_no=case.case_no, title=case.title, client=client_name, court_id=h.court_id or 0,
                court=court.name if court else (case.court_name or "Court Not Assigned"), court_type=court.court_type if court else "",
                room=h.room, judge=h.judge, at=h.hearing_at.isoformat(), status=h.status, purpose=h.purpose, notes=h.notes, outcome=h.outcome,
                next_date=h.next_hearing_date.isoformat() if h.next_hearing_date else None, visible=h.visible,
                reason=h.reason or "", changed_by=h.changed_by or "", previous_at=h.previous_at.isoformat() if h.previous_at else None,
                reschedules=h.reschedule_count or 0, missed=bool(h.status == "Scheduled" and h.hearing_at < n))

@app.get("/api/hearings")
def list_hearings(court_id: int = -1, case_id: int = 0, status: str = "", frm: str = "", to: str = "",
                  scope: str = "", q: str = "", u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    n = dt.datetime.now(); day0 = n.replace(hour=0, minute=0, second=0, microsecond=0)
    qs = s.query(Hearing, Case, Client.name).join(Case, Hearing.case_id == Case.id).join(Client, Case.client_id == Client.id).filter(Case.lawyer_id == u.id)
    if court_id == 0: qs = qs.filter(Hearing.court_id.is_(None))
    elif court_id > 0: qs = qs.filter(Hearing.court_id == court_id)
    if case_id: qs = qs.filter(Hearing.case_id == case_id)
    if status == "Rescheduled": qs = qs.filter(Hearing.status == "Scheduled", Hearing.reschedule_count > 0)     # still upcoming, but moved at least once
    elif status: qs = qs.filter(Hearing.status == status)
    frm, to = opt_date(frm, "'From' date"), opt_date(to, "'To' date")
    if frm: qs = qs.filter(Hearing.hearing_at >= dt.datetime.combine(frm, dt.time()))
    if to: qs = qs.filter(Hearing.hearing_at < dt.datetime.combine(to, dt.time()) + dt.timedelta(days=1))
    if q: qs = qs.filter(Case.title.like(f"%{q}%") | Case.case_no.like(f"%{q}%") | Client.name.like(f"%{q}%") | Hearing.purpose.like(f"%{q}%"))
    asc = True
    if scope == "today": qs = qs.filter(Hearing.hearing_at >= day0, Hearing.hearing_at < day0 + dt.timedelta(days=1))
    elif scope == "week": qs = qs.filter(Hearing.hearing_at >= day0, Hearing.hearing_at < day0 + dt.timedelta(days=7))
    elif scope == "month": qs = qs.filter(Hearing.hearing_at >= day0, Hearing.hearing_at < day0 + dt.timedelta(days=31))
    elif scope == "upcoming": qs = qs.filter(Hearing.status == "Scheduled", Hearing.hearing_at >= n)
    elif scope == "past": qs = qs.filter(Hearing.hearing_at < n); asc = False
    qs = qs.order_by(Hearing.hearing_at if asc else Hearing.hearing_at.desc()).limit(500)
    courts = {c.id: c for c in s.query(Court).filter_by(lawyer_id=u.id)}
    return [hearing_row(h, c, nm, courts.get(h.court_id), n) for h, c, nm in qs]

@app.post("/api/hearings/check")                         # shown to the lawyer before saving
def check_hearing(d: HearingIn, exclude_id: int = 0, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    case = own_case(d.case_id, u, s)
    conflicts, warnings = hearing_checks(s, u, case, d.hearing_at, exclude_id or None, d.room) if d.status == "Scheduled" else ([], [])
    return dict(conflicts=conflicts, warnings=warnings)

@app.post("/api/hearings", status_code=201)
def add_hearing(d: HearingIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    case = own_case(d.case_id, u, s)
    h = save_hearing(s, u, case, d.model_dump(exclude={"case_id"}))
    log(s, u.id, "hearing_add", f"{case.case_no} {d.hearing_at:%Y-%m-%d %H:%M}"); s.commit(); return {"id": h.id}

@app.get("/api/hearings/{hid}")
def hearing_detail(hid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    h, case = own_hearing(hid, u, s); n = dt.datetime.now()
    courts = {c.id: c for c in s.query(Court).filter_by(lawyer_id=u.id)}
    nm = s.get(Client, case.client_id).name
    hist = s.query(Hearing).filter(Hearing.case_id == case.id, Hearing.id != h.id).order_by(Hearing.hearing_at.desc()).all()
    return dict(hearing_row(h, case, nm, courts.get(h.court_id), n), history=[hearing_row(x, case, nm, courts.get(x.court_id), n) for x in hist])

@app.put("/api/hearings/{hid}")                          # edit or reschedule a scheduled hearing
def edit_hearing(hid: int, d: HearingIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    h, case = own_hearing(hid, u, s)
    if h.status != "Scheduled": raise HTTPException(409, "Only scheduled hearings can be changed. Add a new hearing instead.")
    if d.hearing_at != h.hearing_at: need_reason(d.reason, d.by, "rescheduled")
    fields = d.model_dump(exclude={"case_id"}); fields["status"] = "Scheduled"
    save_hearing(s, u, case, fields, h=h)
    log(s, u.id, "hearing_edit", f"{case.case_no} hearing {h.id}"); s.commit(); return {"ok": True}

@app.post("/api/hearings/{hid}/outcome")                 # record the result; the next hearing is created if a date is given
def hearing_outcome(hid: int, d: OutcomeIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    h, case = own_hearing(hid, u, s)
    if h.status != "Scheduled": raise HTTPException(409, "An outcome was already recorded for this hearing")
    if d.next_at and d.status == "Cancelled": raise HTTPException(422, "A cancelled hearing has no next date. Schedule a new hearing instead.")
    if d.status in ("Postponed", "Cancelled"): need_reason(d.reason, d.by, d.status.lower())
    h.status, h.outcome = d.status, d.outcome.strip()
    if d.status in ("Postponed", "Cancelled"): h.reason, h.changed_by = d.reason.strip(), d.by
    a = s.query(Appointment).filter_by(hearing_id=h.id).first()
    if a: s.delete(a)
    nxt = None
    if d.next_at:
        h.next_hearing_date = d.next_at.date()
        nxt = save_hearing(s, u, case, dict(hearing_at=d.next_at, room=h.room, judge=h.judge, purpose="Next hearing", visible=h.visible, force=True))
    s.add(Activity(case_id=case.id, kind="Update", title=f"Hearing {d.status.lower()}: {h.purpose or 'Hearing'}",
                   details=((f"Reason ({h.changed_by}): {h.reason}. " if h.reason else "") + (h.outcome or f"Hearing of {h.hearing_at:%b %d, %Y}"))[:500],
                   event_at=h.hearing_at, visible=h.visible))
    cu = s.get(Client, case.client_id).user_id
    if h.visible and cu: notify(s, cu, "case", f"Hearing {d.status.lower()}: {case.case_no}",
                                (f"Reason ({h.changed_by}): {h.reason}" if h.reason else (h.outcome[:120] or f"{h.hearing_at:%b %d, %Y}"))[:290])
    case.updated_at = dt.datetime.now()
    log(s, u.id, "hearing_outcome", f"{case.case_no} hearing {h.id}: {d.status}"); s.commit()
    return {"ok": True, "next_id": nxt.id if nxt else None}

@app.get("/api/portal/hearings")
def portal_hearings(u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    if not c: return []
    n = dt.datetime.now()
    rows = s.query(Hearing, Case).join(Case, Hearing.case_id == Case.id).filter(Case.client_id == c.id, Hearing.visible == True) \
            .order_by(Hearing.hearing_at.desc()).limit(50).all()
    courts = {x.id: x for x in s.query(Court)}
    return [dict(id=h.id, case_no=cs.case_no, title=cs.title, court=(courts[h.court_id].name if h.court_id in courts else cs.court_name),
                 address=", ".join(p for p in [courts[h.court_id].address, courts[h.court_id].city] if p) if h.court_id in courts else "",
                 room=h.room, judge=h.judge, at=h.hearing_at.isoformat(), status=h.status, purpose=h.purpose,
                 outcome=h.outcome if h.status != "Scheduled" else "", upcoming=h.status == "Scheduled" and h.hearing_at >= n,
                 reason=h.reason or "", changed_by=h.changed_by or "", previous_at=h.previous_at.isoformat() if h.previous_at else None)
            for h, cs in rows]

# ======================= MY COURTS & CASES =======================
def hearings_by_case(s, u):
    by = {}
    for h in s.query(Hearing).join(Case, Hearing.case_id == Case.id).filter(Case.lawyer_id == u.id):
        by.setdefault(h.case_id, []).append(h)
    return by

@app.get("/api/my-courts")                               # court-wise statistics for the logged-in lawyer
def my_courts(q: str = "", court_type: str = Query("", alias="type"), status: str = "", client_id: int = 0,
              hearing_date: dt.date | None = None, sort: str = "cases", u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    n = dt.datetime.now(); day0 = n.replace(hour=0, minute=0, second=0, microsecond=0); day1 = day0 + dt.timedelta(days=1)
    cs = s.query(Case, Client.name).join(Client, Case.client_id == Client.id).filter(Case.lawyer_id == u.id)
    if status: cs = cs.filter(Case.status == status)
    if client_id: cs = cs.filter(Case.client_id == client_id)
    courts = {c.id: c for c in s.query(Court).filter_by(lawyer_id=u.id)}
    by_case, ql, groups = hearings_by_case(s, u), q.strip().lower(), {}
    for c, cname in cs:
        ct = courts.get(c.court_id); label = ct.name if ct else "Court Not Assigned"
        if court_type and (not ct or ct.court_type != court_type): continue
        if ql and not any(ql in (x or "").lower() for x in (label, c.case_no, c.title, cname, c.official_no)): continue
        hs = by_case.get(c.id, [])
        if hearing_date and not any(h.hearing_at.date() == hearing_date for h in hs): continue
        g = groups.setdefault(ct.id if ct else 0, dict(court_id=ct.id if ct else 0, name=label, type=ct.court_type if ct else "",
            city=ct.city if ct else "", state=ct.state if ct else "", judge=ct.judge if ct else "", address=ct.address if ct else "",
            active=ct.is_active if ct else True, total=0, active_cases=0, pending=0, closed=0, disposed=0, other=0, today=0, upcoming=0, missed=0, next=None))
        g["total"] += 1                                  # one count per case, however many hearings it has
        g[{"Active": "active_cases", "Filed": "active_cases", "In Progress": "active_cases", "Adjourned": "active_cases", "New": "active_cases",
           "Pending": "pending", "Draft": "pending", "Closed": "closed", "Disposed": "disposed"}.get(c.status, "other")] += 1
        for h in hs:
            if h.status != "Scheduled": continue
            if day0 <= h.hearing_at < day1: g["today"] += 1
            if h.hearing_at >= n:
                g["upcoming"] += 1
                if g["next"] is None or h.hearing_at < g["next"]: g["next"] = h.hearing_at
            else: g["missed"] += 1
    items = list(groups.values())
    if sort == "name": items.sort(key=lambda g: g["name"].lower())
    elif sort == "next": items.sort(key=lambda g: (g["next"] is None, g["next"] or dt.datetime.max))
    else: items.sort(key=lambda g: (-g["total"], g["name"].lower()))
    for g in items: g["next"] = g["next"].isoformat() if g["next"] else None
    keys = ("total", "active_cases", "pending", "closed", "today", "upcoming", "missed")
    return dict(courts=items, totals={k: sum(g[k] for g in items) for k in keys})

@app.get("/api/my-courts/{court_id}/cases")              # cases of the lawyer in one court (0 = no court assigned)
def my_court_cases(court_id: int, q: str = "", status: str = "", client_id: int = 0, when: str = "", sort: str = "next",
                   u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    court = s.query(Court).filter_by(id=court_id, lawyer_id=u.id).first() if court_id else None
    if court_id and not court: raise HTTPException(404, "Court not found")
    n = dt.datetime.now(); day0 = n.replace(hour=0, minute=0, second=0, microsecond=0)
    span = dict(today=1, week=7, month=31).get(when)
    cs = s.query(Case, Client.name).join(Client, Case.client_id == Client.id).filter(Case.lawyer_id == u.id)
    cs = cs.filter(Case.court_id == court_id) if court_id else cs.filter(Case.court_id.is_(None))
    if status: cs = cs.filter(Case.status == status)
    if client_id: cs = cs.filter(Case.client_id == client_id)
    if q: cs = cs.filter(Case.title.like(f"%{q}%") | Case.case_no.like(f"%{q}%") | Case.official_no.like(f"%{q}%") | Client.name.like(f"%{q}%"))
    by_case, rows = hearings_by_case(s, u), []
    for c, cname in cs:
        sched = sorted((h for h in by_case.get(c.id, []) if h.status == "Scheduled" and h.hearing_at >= day0), key=lambda h: h.hearing_at)
        if span and not any(h.hearing_at < day0 + dt.timedelta(days=span) for h in sched): continue
        nxt = next((h for h in sched if h.hearing_at >= n), None) or (sched[0] if sched else None)
        rows.append(dict(id=c.id, case_no=c.case_no, official_no=c.official_no, title=c.title, client=cname, client_id=c.client_id, client_code=client_code(c.client_id), category=c.category,
            judge=(nxt.judge if nxt and nxt.judge else c.judge or (court.judge if court else "")), status=c.status,
            filing_date=c.filing_date.isoformat() if c.filing_date else None, next_at=nxt.hearing_at.isoformat() if nxt else None,
            room=(nxt.room if nxt and nxt.room else c.court_room or (court.room if court else "")), purpose=nxt.purpose if nxt else ""))
    if sort == "title": rows.sort(key=lambda r: r["title"].lower())
    else: rows.sort(key=lambda r: (r["next_at"] is None, r["next_at"] or ""))
    hq = s.query(Hearing, Case, Client.name).join(Case, Hearing.case_id == Case.id).join(Client, Case.client_id == Client.id).filter(Case.lawyer_id == u.id)
    hq = hq.filter(Hearing.court_id == court_id) if court_id else hq.filter(Hearing.court_id.is_(None))
    up = hq.filter(Hearing.status == "Scheduled", Hearing.hearing_at >= day0).order_by(Hearing.hearing_at).limit(20).all()
    prev = hq.filter(Hearing.hearing_at < day0).order_by(Hearing.hearing_at.desc()).limit(10).all()
    return dict(court=court_row(court) if court else dict(id=0, name="Court Not Assigned", court_type="", city="", state="", judge="", address=""),
                cases=rows, upcoming=[hearing_row(h, c, nm, court, n) for h, c, nm in up], previous=[hearing_row(h, c, nm, court, n) for h, c, nm in prev])

# ======================= DEADLINES =======================

class DeadlineIn(BaseModel):
    case_id: int
    title: str = Field(min_length=3, max_length=150)
    description: str = Field(default="", max_length=500)
    due_date: dt.date
    assigned_to: str = Field(default="lawyer", pattern="^(lawyer|client)$")

def dl_row(d, case, client, today):
    over = d.status in OPEN_STATES and d.due_date < today
    return dict(id=d.id, case_id=case.id, case_no=case.case_no, case=case.title, client=client, title=d.title, description=d.description,
                due=d.due_date.isoformat(), assigned_to=d.assigned_to,
                status="Overdue" if over else d.status, done=d.status == "Completed",
                days=(d.due_date - today).days, completed=d.completed_at.isoformat() if d.completed_at else None)

def own_deadline(did, u, s):
    row = s.query(CaseDeadline, Case).join(Case, CaseDeadline.case_id == Case.id).filter(CaseDeadline.id == did, Case.lawyer_id == u.id).first()
    if not row: raise HTTPException(404, "Deadline not found")
    return row

@app.get("/api/deadlines")
def list_deadlines(case_id: int = 0, status: str = "", scope: str = "", q: str = "",
                   u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    today = dt.date.today()
    qs = s.query(CaseDeadline, Case, Client.name).join(Case, CaseDeadline.case_id == Case.id).join(Client, Case.client_id == Client.id).filter(Case.lawyer_id == u.id)
    if case_id: qs = qs.filter(CaseDeadline.case_id == case_id)
    if q: qs = qs.filter(CaseDeadline.title.like(f"%{q}%") | Case.case_no.like(f"%{q}%") | Case.title.like(f"%{q}%") | Client.name.like(f"%{q}%"))
    if status == "Completed": qs = qs.filter(CaseDeadline.status == "Completed")
    elif status == "Overdue": qs = qs.filter(CaseDeadline.status.in_(OPEN_STATES), CaseDeadline.due_date < today)
    elif status == "Pending": qs = qs.filter(CaseDeadline.status == "Pending", CaseDeadline.due_date >= today)
    elif status == "In Progress": qs = qs.filter(CaseDeadline.status == "In Progress", CaseDeadline.due_date >= today)
    if scope == "today": qs = qs.filter(CaseDeadline.status.in_(OPEN_STATES), CaseDeadline.due_date == today)
    elif scope == "week": qs = qs.filter(CaseDeadline.status.in_(OPEN_STATES), CaseDeadline.due_date >= today, CaseDeadline.due_date <= today + dt.timedelta(days=7))
    rows = [dl_row(d, c, nm, today) for d, c, nm in qs.limit(500)]
    rows.sort(key=lambda r: (r["done"], r["due"]))
    return rows

@app.post("/api/deadlines", status_code=201)
def add_deadline(d: DeadlineIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    case = own_case(d.case_id, u, s)
    row = CaseDeadline(created_by=u.id, **d.model_dump()); s.add(row); s.flush()
    if d.assigned_to == "client":                      # tell the client that a task is waiting for them
        cl = s.get(Client, case.client_id)
        if cl and cl.user_id:
            notify(s, cl.user_id, "task", f"New task: {d.title}", f"{case.case_no} · due {d.due_date:%b %d, %Y}")
    s.add(Activity(case_id=case.id, kind="Task", title=f"Deadline: {d.title}", details=f"Due {d.due_date:%b %d, %Y}", event_at=dt.datetime.combine(d.due_date, dt.time()), visible=False, done=False))
    log(s, u.id, "deadline_add", f"{case.case_no}: {d.title}"[:190]); s.commit(); return {"id": row.id}

@app.put("/api/deadlines/{did}")
def edit_deadline(did: int, d: DeadlineIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    row, case = own_deadline(did, u, s)
    row.title, row.description, row.due_date, row.assigned_to = d.title, d.description, d.due_date, d.assigned_to
    log(s, u.id, "deadline_edit", f"{case.case_no}: {d.title}"[:190]); s.commit(); return {"ok": True}

class DoneIn(BaseModel):
    done: bool

@app.patch("/api/deadlines/{did}/done")
def deadline_done(did: int, d: DoneIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    row, case = own_deadline(did, u, s)
    row.status, row.completed_at = ("Completed", dt.datetime.now()) if d.done else ("Pending", None)
    log(s, u.id, "deadline_done" if d.done else "deadline_reopen", f"{case.case_no}: {row.title}"[:190]); s.commit(); return {"ok": True}

class TaskStatusIn(BaseModel):
    status: str = Field(pattern="^(Pending|In Progress|Completed)$")

@app.patch("/api/deadlines/{did}/status")
def deadline_status(did: int, d: TaskStatusIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    row, case = own_deadline(did, u, s)
    row.status = d.status
    row.completed_at = dt.datetime.now() if d.status == "Completed" else None
    log(s, u.id, "deadline_status", f"{case.case_no}: {row.title} -> {d.status}"[:190]); s.commit(); return {"ok": True}

@app.get("/api/portal/tasks")                           # tasks the lawyer assigned to this client
def portal_tasks(u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    if not c: return []
    today = dt.date.today()
    rows = (s.query(CaseDeadline, Case).join(Case, CaseDeadline.case_id == Case.id)
            .filter(Case.client_id == c.id, CaseDeadline.assigned_to == "client")
            .order_by(CaseDeadline.due_date).limit(200).all())
    out = []
    for d, case in rows:
        over = d.status in OPEN_STATES and d.due_date < today
        out.append(dict(id=d.id, case_no=case.case_no, title=d.title, description=d.description,
                        due=d.due_date.strftime("%b %d, %Y"),
                        status="Overdue" if over else d.status, raw=d.status))
    return out

@app.patch("/api/portal/tasks/{did}/status")
def portal_task_status(did: int, d: TaskStatusIn, u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    row = None
    if c:
        row = (s.query(CaseDeadline, Case).join(Case, CaseDeadline.case_id == Case.id)
               .filter(CaseDeadline.id == did, Case.client_id == c.id, CaseDeadline.assigned_to == "client").first())
    if not row: raise HTTPException(404, "Task not found")
    t, case = row
    t.status = d.status
    t.completed_at = dt.datetime.now() if d.status == "Completed" else None
    log(s, u.id, "client_task_status", f"{case.case_no}: {t.title} -> {d.status}"[:190])
    if d.status == "Completed":
        notify(s, case.lawyer_id, "task", f"Client completed: {t.title}", f"{case.case_no} · {c.name}", link=f"/static/client.html?id={c.id}#tasks")
    s.commit(); return {"ok": True}

@app.delete("/api/deadlines/{did}")
def delete_deadline(did: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    row, case = own_deadline(did, u, s)
    log(s, u.id, "deadline_delete", f"{case.case_no}: {row.title}"[:190]); s.delete(row); s.commit(); return {"ok": True}

# ======================= DOCUMENT CHECKLIST =======================
DOC_CAT_PATTERN = "^(Identity Proof|Agreements|Evidence|Court Orders|Legal Notices|Petition|Supporting Documents|Other)$"
CHECKLIST_DEFAULTS = {
    "Civil": [("Identity proof", "Identity Proof"), ("Address proof", "Identity Proof"), ("Plaint or written statement", "Legal Notices"), ("Supporting evidence", "Evidence")],
    "Criminal": [("Identity proof", "Identity Proof"), ("FIR copy", "Legal Notices"), ("Bail or court orders", "Court Orders"), ("Evidence", "Evidence")],
    "Family": [("Identity proof", "Identity Proof"), ("Marriage certificate", "Agreements"), ("Address proof", "Identity Proof"), ("Income proof", "Evidence")],
    "Property": [("Identity proof", "Identity Proof"), ("Sale deed or title documents", "Agreements"), ("Property tax receipts", "Evidence"), ("Encumbrance certificate", "Evidence")],
    "Consumer": [("Identity proof", "Identity Proof"), ("Invoice or bill", "Evidence"), ("Warranty or correspondence", "Evidence"), ("Legal notice sent", "Legal Notices")],
    "Cybercrime": [("Identity proof", "Identity Proof"), ("Screenshots and evidence", "Evidence"), ("Complaint copy", "Legal Notices"), ("Bank statements", "Evidence")],
    "Corporate": [("Company registration documents", "Agreements"), ("Board resolutions", "Agreements"), ("Draft agreements", "Agreements"), ("Identity proof of signatory", "Identity Proof")],
    "Employment": [("Appointment letter", "Agreements"), ("Termination letter", "Legal Notices"), ("Salary slips", "Evidence"), ("Identity proof", "Identity Proof")]}

class ChecklistIn(BaseModel):
    name: str = Field(min_length=2, max_length=120)
    category: str = Field(default="Other", pattern=DOC_CAT_PATTERN)
    required: bool = True
    note: str = Field(default="", max_length=300)

def checklist_rows(s, case):
    items = s.query(ChecklistItem).filter_by(case_id=case.id).order_by(ChecklistItem.id).all()
    latest = {}
    if items:
        for d in s.query(Document).filter(Document.checklist_id.in_([i.id for i in items])).order_by(Document.id.desc()): latest.setdefault(d.checklist_id, d)
    who = {x.id: x.name for x in s.query(User).filter(User.id.in_({d.reviewed_by for d in latest.values() if d.reviewed_by}))} if latest else {}
    return [dict(id=i.id, case_id=case.id, case_no=case.case_no, name=i.name, category=i.category, required=i.required, note=i.note,
                 status=latest[i.id].status if i.id in latest else "Required",
                 doc=dict(id=latest[i.id].id, name=latest[i.id].name, remarks=latest[i.id].remarks, shared=latest[i.id].shared,
                          uploaded=latest[i.id].uploaded_at.strftime("%b %d, %Y"),
                          reviewed_by=who.get(latest[i.id].reviewed_by, "") if latest[i.id].reviewed_by else "",
                          reviewed_at=latest[i.id].reviewed_at.strftime("%b %d, %Y") if latest[i.id].reviewed_at else "") if i.id in latest else None) for i in items]

def own_checklist(iid, u, s):
    row = s.query(ChecklistItem, Case).join(Case, ChecklistItem.case_id == Case.id).filter(ChecklistItem.id == iid, Case.lawyer_id == u.id).first()
    if not row: raise HTTPException(404, "Checklist item not found")
    return row

@app.get("/api/cases/{cid}/checklist")
def get_checklist(cid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    rows = checklist_rows(s, own_case(cid, u, s))
    return dict(items=rows, missing=sum(1 for r in rows if r["required"] and r["status"] in ("Required", "Rejected")))

@app.post("/api/cases/{cid}/checklist", status_code=201)
def add_checklist(cid: int, d: ChecklistIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    case = own_case(cid, u, s)
    item = ChecklistItem(case_id=case.id, **d.model_dump()); s.add(item); s.commit(); return {"id": item.id}

@app.post("/api/cases/{cid}/checklist/defaults")
def default_checklist(cid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    case = own_case(cid, u, s)
    have = {i.name.lower() for i in s.query(ChecklistItem).filter_by(case_id=case.id)}
    added = 0
    for name, cat in CHECKLIST_DEFAULTS.get(case.category, CHECKLIST_DEFAULTS["Civil"]):
        if name.lower() not in have: s.add(ChecklistItem(case_id=case.id, name=name, category=cat)); added += 1
    s.commit(); return {"added": added}

@app.delete("/api/checklist/{iid}")
def delete_checklist(iid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    item, case = own_checklist(iid, u, s)
    s.query(Document).filter_by(checklist_id=item.id).update({"checklist_id": None})      # the files stay in Documents
    s.delete(item); s.commit(); return {"ok": True}

@app.post("/api/checklist/{iid}/upload", status_code=201)
async def checklist_upload(iid: int, file: UploadFile = File(...), u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    item, case = own_checklist(iid, u, s)
    name, stored, size = await save_upload(file, item.category)
    d = Document(lawyer_id=u.id, case_id=case.id, name=name, category=item.category, stored_name=stored, size=size, checklist_id=item.id, uploaded_by="lawyer")
    s.add(d); s.commit(); return {"id": d.id}

@app.post("/api/cases/{cid}/checklist/remind")             # tell the client which required documents are still missing
def remind_missing(cid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    case = own_case(cid, u, s)
    missing = [r["name"] for r in checklist_rows(s, case) if r["required"] and r["status"] in ("Required", "Rejected", "Correction")]
    if not missing: raise HTTPException(409, "No required documents are missing")
    cu = s.get(Client, case.client_id).user_id
    if not cu: raise HTTPException(409, "This client has no portal account to notify yet")
    notify(s, cu, "document", f"Documents needed for {case.case_no}", ", ".join(missing)[:290]); s.commit()
    return {"count": len(missing)}

REVIEWED_STATES = ("Reviewed", "Approved", "Rejected", "Correction")      # outcomes only the lawyer can record

def apply_review(s, u, doc, status, remarks=""):
    """The one place a document's review status changes. Records who reviewed it and when."""
    remarks = (remarks or "").strip()
    if status in ("Rejected", "Correction") and len(remarks) < 3:
        raise HTTPException(422, "Add a remark explaining why the document was rejected" if status == "Rejected" else "Add a remark explaining what must be corrected")
    doc.status, doc.remarks = status, (remarks if status in ("Rejected", "Correction") else "")
    if status in REVIEWED_STATES: doc.reviewed_by, doc.reviewed_at = u.id, dt.datetime.now()
    elif status in ("Uploaded", "Under Review"): doc.reviewed_by = doc.reviewed_at = None
    log(s, u.id, "doc_" + status.lower().replace(" ", "_"), f"{doc.name} (id {doc.id})"[:190])
    cl = s.query(Client).join(Case, Case.client_id == Client.id).filter(Case.id == doc.case_id).first()
    if cl and cl.user_id and status in REVIEWED_STATES and (doc.shared or doc.checklist_id):
        notify(s, cl.user_id, "document", f"Document {'needs correction' if status == 'Correction' else status.lower()}: {doc.name}", doc.remarks or f"Your lawyer {status.lower()} this document.")

class ReviewIn(BaseModel):
    status: str = Field(pattern="^(Under Review|Reviewed|Approved|Rejected|Correction|Submitted)$")   # Correction = "Requires Correction"
    remarks: str = Field(default="", max_length=300)

@app.post("/api/documents/{doc_id}/review")
def review_doc(doc_id: int, d: ReviewIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    doc = own_doc(doc_id, u, s)
    apply_review(s, u, doc, d.status, d.remarks)
    s.commit(); return {"ok": True}

@app.get("/api/portal/checklist")
def portal_checklist(u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    if not c: return []
    out = []
    for case in s.query(Case).filter_by(client_id=c.id):
        out += [dict(r, doc=dict(status=r["doc"]["name"] and r["status"], remarks=r["doc"]["remarks"], uploaded=r["doc"]["uploaded"], reviewed_by=r["doc"]["reviewed_by"], reviewed_at=r["doc"]["reviewed_at"]) if r["doc"] else None)
                for r in checklist_rows(s, case)]
    return out

@app.post("/api/portal/checklist/{iid}/upload", status_code=201)
async def portal_checklist_upload(iid: int, file: UploadFile = File(...), u: User = Depends(require("client")), s: Session = Depends(db)):
    c = my_client(u, s)
    row = s.query(ChecklistItem, Case).join(Case, ChecklistItem.case_id == Case.id).filter(ChecklistItem.id == iid, Case.client_id == c.id).first() if c else None
    if not row: raise HTTPException(404, "Checklist item not found")
    item, case = row
    name, stored, size = await save_upload(file, item.category)
    s.add(Document(lawyer_id=case.lawyer_id, case_id=case.id, name=name, category=item.category, stored_name=stored, size=size, shared=True, checklist_id=item.id, uploaded_by="client"))
    notify(s, case.lawyer_id, "document", "Client uploaded a required document", f"{item.name} for {case.case_no}", link=f"/static/client.html?id={case.client_id}#documents")
    s.commit(); return {"ok": True}

# ======================= CASE EXPENSES =======================
EXP_CATS = ["Court fees", "Stamp duty", "Filing / registry", "Travel", "Printing & copying", "Courier", "Expert / witness fees", "Other"]

class ExpenseIn(BaseModel):
    @field_validator("expense_date", mode="before")
    @classmethod
    def _clean_date(cls, v):
        """Accept YYYY-MM-DD (or an ISO date-time, using its date part). Anything else gets one clear message."""
        if isinstance(v, dt.datetime): return v.date()
        if isinstance(v, dt.date): return v
        if isinstance(v, str) and len(v.strip()) >= 10:
            try: return dt.date.fromisoformat(v.strip()[:10])
            except ValueError: pass
        raise ValueError("Please enter a valid expense date (YYYY-MM-DD)")

    case_id: int
    category: str = Field(pattern="^(Court fees|Stamp duty|Filing / registry|Travel|Printing & copying|Courier|Expert / witness fees|Other)$")
    description: str = Field(min_length=2, max_length=200)
    amount: float = Field(gt=0, le=100000000)
    expense_date: dt.date
    status: str = Field(default="Pending", pattern="^(Paid|Pending)$")
    notes: str = Field(default="", max_length=300)

def own_expense(eid, u, s):
    row = s.query(CaseExpense, Case).join(Case, CaseExpense.case_id == Case.id).filter(CaseExpense.id == eid, Case.lawyer_id == u.id).first()
    if not row: raise HTTPException(404, "Expense not found")
    return row

def opt_date(v, label):
    """An empty filter box arrives as '' (not a date). Treat that as 'no filter' and give a clear message for a malformed date."""
    v = (v or "").strip()
    if not v: return None
    try: return dt.date.fromisoformat(v[:10])
    except ValueError: raise HTTPException(422, f"{label} must be a valid date (YYYY-MM-DD)")

def expense_query(s, u, case_id, category, status, frm, to, q):
    frm, to = opt_date(frm, "'From' date"), opt_date(to, "'To' date")
    qs = s.query(CaseExpense, Case).join(Case, CaseExpense.case_id == Case.id).filter(Case.lawyer_id == u.id)
    if case_id: qs = qs.filter(CaseExpense.case_id == case_id)
    if category: qs = qs.filter(CaseExpense.category == category)
    if status: qs = qs.filter(CaseExpense.status == status)
    if frm: qs = qs.filter(CaseExpense.expense_date >= frm)
    if to: qs = qs.filter(CaseExpense.expense_date <= to)
    if q: qs = qs.filter(CaseExpense.description.like(f"%{q}%") | Case.case_no.like(f"%{q}%") | Case.title.like(f"%{q}%"))
    return qs.order_by(CaseExpense.expense_date.desc(), CaseExpense.id.desc())

@app.get("/api/expenses")
def list_expenses(case_id: int = 0, category: str = "", status: str = "", frm: str = "", to: str = "", q: str = "",
                  u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    rows = expense_query(s, u, case_id, category, status, frm, to, q).limit(1000).all()
    month0 = dt.date.today().replace(day=1)
    by_cat, by_case = {}, {}
    for e, c in rows:
        by_cat[e.category] = by_cat.get(e.category, 0) + float(e.amount)
        k = (c.id, c.case_no, c.title); by_case[k] = by_case.get(k, 0) + float(e.amount)
    top = sorted(by_case.items(), key=lambda kv: -kv[1])[:5]
    return dict(items=[dict(id=e.id, case_id=c.id, case_no=c.case_no, case=c.title, category=e.category, description=e.description, amount=float(e.amount),
                            date=e.expense_date.isoformat(), status=e.status, notes=e.notes) for e, c in rows],
                summary=dict(total=sum(float(e.amount) for e, _ in rows), paid=sum(float(e.amount) for e, _ in rows if e.status == "Paid"),
                             pending=sum(float(e.amount) for e, _ in rows if e.status == "Pending"),
                             month=sum(float(e.amount) for e, _ in rows if e.expense_date >= month0), by_category=by_cat,
                             by_case=[dict(case_no=k[1], case=k[2], total=v) for k, v in top]))

@app.post("/api/expenses", status_code=201)
def add_expense(d: ExpenseIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    case = own_case(d.case_id, u, s)
    e = CaseExpense(created_by=u.id, **d.model_dump()); s.add(e); s.flush()
    log(s, u.id, "expense_add", f"{case.case_no}: {d.category} {d.amount:.2f}"); s.commit(); return {"id": e.id}

@app.put("/api/expenses/{eid}")
def edit_expense(eid: int, d: ExpenseIn, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    e, case = own_expense(eid, u, s)
    if d.case_id != e.case_id: own_case(d.case_id, u, s)
    old = float(e.amount)
    for k, v in d.model_dump().items(): setattr(e, k, v)
    log(s, u.id, "expense_edit", f"{case.case_no}: {old:.2f} -> {d.amount:.2f}"); s.commit(); return {"ok": True}

@app.delete("/api/expenses/{eid}")
def delete_expense(eid: int, u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    e, case = own_expense(eid, u, s)
    log(s, u.id, "expense_delete", f"{case.case_no}: {e.category} {float(e.amount):.2f}"); s.delete(e); s.commit(); return {"ok": True}

@app.get("/api/expenses/export")
def export_expenses(case_id: int = 0, category: str = "", status: str = "", frm: str = "", to: str = "", q: str = "",
                    fmt: str = "csv", u: User = Depends(require("lawyer")), s: Session = Depends(db)):
    head = ["Date", "Case no.", "Case", "Category", "Description", "Amount", "Payment status", "Notes"]
    rows = [[e.expense_date, c.case_no, c.title, e.category, e.description, float(e.amount), e.status, e.notes]
            for e, c in expense_query(s, u, case_id, category, status, frm, to, q)]
    return tabular_response(head, rows, "expenses", "xlsx" if fmt == "xlsx" else "csv")

# ======================= SAMPLE DATA =======================
@app.on_event("startup")
def seed():
    with SessionLocal() as s:
        if s.query(User).first(): return
        l = User(name="Sarah Jordan, Esq.", email="s.jordan@lawfirm.com", password_hash=hash_pw("password123"), role="lawyer",
                 phone="9876543210", sec_q=SEC_QUESTIONS[0], sec_a_hash=hash_pw(norm_ans("springfield")),
                 bar_no="KAR/1234/2012", firm="Jordan & Associates", city="Bengaluru", years_exp=12,
                 practice_areas="Corporate, Civil, Employment", verified=True)
        s.add(l); s.flush()
        courts = [Court(lawyer_id=l.id, name="City Civil Court", court_type="District Court", address="Court Complex, Main Road", city="Bengaluru"),
                  Court(lawyer_id=l.id, name="High Court", court_type="High Court", address="Court Square", city="Bengaluru")]
        s.add_all(courts); s.flush()
        cl = [Client(lawyer_id=l.id, name=n, phone="555-01%02d" % i) for i, n in enumerate(["TechCorp", "InnovateTech", "GlobalCorp"])]
        s.add_all(cl); s.flush()
        data = [("Corporate Merger - TechCorp", "Multi-crore acquisition due diligence and contract negotiation.", "Corporate"),
                ("Patent Litigation - InnovateTech", "Intellectual property dispute regarding software patents.", "Civil"),
                ("Employment Dispute - GlobalCorp", "Wrongful termination and discrimination case preparation.", "Employment")]
        cs = [Case(case_no=f"CS-{dt.datetime.now().year}-{i+1:04d}", title=t, description=d, category=c, status="Active",
                   lawyer_id=l.id, client_id=cl[i].id, court_id=courts[i % 2].id, court_name=courts[i % 2].name)
              for i, (t, d, c) in enumerate(data)]
        s.add_all(cs); s.flush()
        d0 = dt.datetime.now().replace(hour=10, minute=0, second=0, microsecond=0)
        for i, (t, k, p) in enumerate([("Motion filing", "deadline", "High"), ("Court hearing", "hearing", "High"), ("Client meeting", "meeting", "Medium")]):
            s.add(Appointment(title=t, kind=k, starts_at=d0 + dt.timedelta(days=i + 1),
                              ends_at=d0 + dt.timedelta(days=i + 1, hours=1), lawyer_id=l.id, case_id=cs[i].id,
                              location=court_loc(s, cs[i]) if k == "hearing" else ""))
        s.add(Payment(case_id=cs[0].id, amount=125000, amount_paid=125000, status="paid", paid_at=dt.datetime.now(), kind="Case fee",
                      description="Initial retainer", receipt_no=f"RCT-{dt.datetime.now().year}-00001"))
        s.commit()

# ======================= DEMO DATA =======================
# ======================= FASTER PAGE LOADING =======================
# - HTML pages are checked every time; CSS, JS, images and fonts are cached for 7 days.
# - app.css and shell.js get ?v=<file modified time>, so an edited file is picked up automatically (no number to change by hand).
# - app.css is linked inside <head> (not added later by JavaScript) and the Google Fonts request is removed, so pages stop flashing unstyled.
# - GZip makes the text files (CSS, JS, HTML, JSON) about 70-80% smaller.
FONT_LINK = re.compile(rb'<link[^>]*fonts\.googleapis\.com[^>]*>\s*')
SHELL_SRC = re.compile(rb'/static/shell\.js(\?v=\w+)?')

def asset_v(name):
    try: return str(int(os.path.getmtime(os.path.join("static", name)))).encode()
    except OSError: return b"1"

@app.middleware("http")
async def static_cache(request, call_next):
    resp = await call_next(request)
    p = request.url.path
    if not p.startswith("/static/") or p.startswith("/static/uploads/"): return resp
    if not p.endswith(".html"):
        resp.headers["Cache-Control"] = "public, max-age=604800"
        return resp
    resp.headers["Cache-Control"] = "no-cache"
    if resp.status_code != 200 or not hasattr(resp, "body_iterator"): return resp
    body = b"".join([c async for c in resp.body_iterator])
    body = FONT_LINK.sub(b"", body)
    if b"/static/shell.js" in body:
        if b"/static/app.css" not in body:
            body = body.replace(b"</head>", b'<link href="/static/app.css?v=' + asset_v("app.css") + b'" rel="stylesheet">\n</head>', 1)
        body = SHELL_SRC.sub(b"/static/shell.js?v=" + asset_v("shell.js"), body)
    headers = {k: v for k, v in resp.headers.items() if k.lower() not in ("content-length", "content-encoding")}
    return Response(body, status_code=200, headers=headers)

from fastapi.middleware.gzip import GZipMiddleware
app.add_middleware(GZipMiddleware, minimum_size=1000)      # added after the middleware above, so it runs last and compresses the final page

@app.on_event("startup")
def seed_demo_data():
    """Set SEED_DEMO=1 in .env to load the demo lawyer, client, cases, hearings, payments and so on into the database.
    It is safe on every start: if the demo lawyer already exists, nothing is added twice."""
    if os.getenv("SEED_DEMO", "0") != "1": return
    try:
        import sample_data
        sample_data.main()
    except Exception as e:
        print("Demo data could not be loaded:", e)

# ======================= ADMIN ACCOUNT =======================
@app.on_event("startup")
def ensure_admin():
    """Create the administrator account on startup if it does not exist.
    Set ADMIN_EMAIL and ADMIN_PASSWORD in .env. If ADMIN_PASSWORD is missing, a demo account is created (change it!)."""
    email = os.getenv("ADMIN_EMAIL", "admin@jurisnova.com").strip().lower()
    pw = os.getenv("ADMIN_PASSWORD")
    demo = not pw
    if demo: pw = "Admin@12345"
    with SessionLocal() as s:
        u = s.query(User).filter_by(email=email).first()
        if u:
            if u.role != "admin":
                print(f"NOTE: {email} already exists as a {u.role}, so no admin was created. Use another ADMIN_EMAIL.")
            return
        s.add(User(name="Administrator", email=email, password_hash=hash_pw(pw), role="admin"))
        s.commit()
    print(f"Admin account created: {email}" + (f" / {pw}   <- DEMO PASSWORD, set ADMIN_PASSWORD in .env" if demo else ""))

@app.on_event("startup")
def backfill_hearings():
    """Older versions kept hearings only as calendar entries. Give each one a hearing record (once)."""
    with SessionLocal() as s:
        todo = s.query(Appointment).filter(Appointment.kind == "hearing", Appointment.hearing_id.is_(None), Appointment.case_id.isnot(None)).all()
        for a in todo:
            case = s.get(Case, a.case_id)
            if not case: continue
            h = Hearing(case_id=case.id, court_id=case.court_id, hearing_at=a.starts_at, room=case.court_room, judge=case.judge,
                        purpose=a.title.replace("Hearing: ", "")[:200], visible=bool(a.client_id), created_by=a.lawyer_id,
                        status="Scheduled" if a.starts_at >= dt.datetime.now() else "Completed")
            s.add(h); s.flush(); a.hearing_id = h.id
        s.commit()

# ======================= SITE =======================
@app.get("/")
def home(): return RedirectResponse("/static/index.html")

app.mount("/static", StaticFiles(directory="static"), name="static")