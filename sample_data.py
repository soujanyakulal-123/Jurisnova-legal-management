"""
JurisNova sample data
---------------------
Adds a demo lawyer, a demo client (portal login), courts, clients, cases, hearings, tasks, payments, expenses,
meetings and case history to your database, so every page has something to show.

Run it from the folder that contains main.py (it uses the same .env / database):

    python sample_data.py

It is safe to run twice: if the demo lawyer already exists it does nothing.
Use a TEST database. To remove the sample data, drop and recreate the database.

Logins created
    Lawyer : demo.lawyer@jurisnova.test   /  Demo@1234
    Client : demo.client@jurisnova.test   /  Demo@1234   (Anita Sharma, sees her cases, tasks and payments)
"""
import json
import datetime as dt

from main import (ChecklistItem, Message, Document, UPLOADS, CaseProgress, STAGES, DONE_STATES, SessionLocal, User, Client, Court, Case, Hearing, Appointment, CaseDeadline, Payment,
                  CaseExpense, Activity, CaseVersion, ChecklistItem, CHECKLIST_DEFAULTS, hash_pw, norm_ans, SEC_QUESTIONS, hearing_loc)

LAWYER_EMAIL, CLIENT_EMAIL, PASSWORD = "demo.lawyer@jurisnova.test", "demo.client@jurisnova.test", "Demo@1234"
TODAY = dt.date.today()
D = lambda days: TODAY + dt.timedelta(days=days)                       # a date, relative to today
T = lambda days, h, m=0: dt.datetime.combine(D(days), dt.time(h, m))   # a date and time, relative to today


COURTS = {
        "sc": dict(name="Supreme Court of India", court_type="Supreme Court", address="Tilak Marg", city="New Delhi", state="Delhi",
                 district="New Delhi", room="Court No. 5", judge="Hon. Justice A. K. Verma", phone="011-2300-1001",
                 email="registry.sc@example.com", working_days="Mon-Fri", opens="10:30", closes="16:00",
                 notes="Filing counter closes at 15:30. Advocate-on-Record required for filing. Cases are listed one day before the hearing."),
        "hc": dict(name="High Court of Karnataka", court_type="High Court", address="Dr. Ambedkar Veedhi", city="Bengaluru", state="Karnataka",
                 district="Bengaluru Urban", room="Court Hall 12", judge="Hon. Justice S. Rao", phone="080-2200-1002",
                 email="registry.hc@example.com", working_days="Mon-Fri", opens="10:30", closes="17:00",
                 notes="Writ and appeal benches. Filing through the e-filing portal or the registry counter on the ground floor."),
        "cc": dict(name="City Civil Court", court_type="District Court", address="CCH Building, Nrupathunga Road", city="Bengaluru",
                 state="Karnataka", district="Bengaluru Urban", room="CCH-23", judge="Smt. L. Prabha", phone="080-2200-1003",
                 email="citycivil@example.com", working_days="Mon-Fri", opens="10:00", closes="17:00",
                 notes="Civil suits and property matters. Lunch recess 13:00-14:00. Certified copies from the copying section, 2nd floor."),
        "ses": dict(name="Sessions Court, Bengaluru", court_type="Sessions Court", address="CCH Complex, Nrupathunga Road", city="Bengaluru",
                  state="Karnataka", district="Bengaluru Urban", room="Court 7", judge="Sri. R. Hegde", phone="080-2200-1004",
                  email="sessions.blr@example.com", working_days="Mon-Fri", opens="10:00", closes="17:00",
                  notes="Sessions trials and criminal appeals. Accused in custody are produced before 11:00."),
        "fam": dict(name="Family Court, Bengaluru", court_type="Family Court", address="Kasturba Road", city="Bengaluru",
                  state="Karnataka", district="Bengaluru Urban", room="Family Court 3", judge="Smt. N. Devi", phone="080-2200-1005",
                  email="familycourt.blr@example.com", working_days="Mon-Sat", opens="10:00", closes="17:00",
                  notes="Counselling centre on the first floor. Mediation sessions are held before the matter is heard."),
        "con": dict(name="District Consumer Disputes Redressal Commission", court_type="Consumer Court", address="Cubbon Park Road",
                  city="Bengaluru", state="Karnataka", district="Bengaluru Urban", room="Hall 2", judge="Sri. M. Kulkarni", phone="080-2200-1006",
                  email="consumer.blr@example.com", working_days="Mon-Fri", opens="10:30", closes="17:00",
                  notes="Complaints up to Rs. 50 lakh. Complaints can also be filed online."),
        "mact": dict(name="Motor Accident Claims Tribunal", court_type="Tribunal", address="Mayo Hall", city="Bengaluru",
                   state="Karnataka", district="Bengaluru Urban", room="Tribunal Hall 1", judge="Sri. P. Joshi", phone="080-2200-1007",
                   email="mact.blr@example.com", working_days="Mon-Fri", opens="10:30", closes="16:30",
                   notes="Motor accident compensation claims. Insurance company representatives attend every hearing."),
}


# extra case details, by case title: (case type, opposite party details, private notes)
EXTRA = {
    "Property Dispute - Sy. No. 45, Yelahanka": ("Suit", "Represented by Adv. S. Rao, Rao & Co., Bengaluru. Registered office: 12, Brigade Road. Phone 080-2200-2101.", "Client holds the original sale deed. Site inspection done. Settlement is unlikely."),
    "Cheque Bounce - Section 138 NI Act": ("Complaint", "Individual. Address: 44, 5th Cross, Jayanagar, Bengaluru. Phone 98440-20202.", "Legal notice sent and the 15-day period has lapsed. Bank return memo is on file."),
    "Divorce by Mutual Consent": ("Petition", "Represented by Adv. K. Iyer. Address: 9, Indiranagar, Bengaluru. Phone 98450-30303.", "Both parties agreed on the terms. First motion done; the second motion is due after the cooling period."),
    "Defective Flat - Consumer Complaint": ("Complaint", "Skyline Builders Pvt. Ltd., Whitefield, Bengaluru. Authorised officer: Mr. T. Reddy. Phone 080-2200-2104.", "Engineer's report supports the client. Builder has not replied to the notice."),
    "Wrongful Termination - Service Matter": ("Writ Petition", "Represented by the Government Pleader, High Court. Department: Transport. Phone 080-2200-2105.", "Matter on hold for the department's counter affidavit."),
    "Writ Petition - Land Acquisition": ("Writ Petition", "State of Karnataka through the Land Acquisition Officer, Bengaluru. Phone 080-2200-2106.", "Compensation amount disputed. Survey records requested from the revenue office."),
    "Criminal Appeal - Special Leave Petition": ("Petition", "State of Karnataka through the Advocate General's office. Phone 080-2200-2107.", "Registry defects cleared. Synopsis and list of dates being prepared."),
    "Partition Suit - Ancestral Property": ("Suit", "Represented by Adv. M. Pillai, Pillai Chambers, Bengaluru. Phone 080-2200-2108.", "Decree executed. Property registered in the client's name."),
    "Recovery Suit - Unpaid Invoices": ("Suit", "M/s Sunrise Traders, Peenya Industrial Area, Bengaluru. Proprietor: Mr. D. Shetty. Phone 98860-40404.", "Delivery challans were missing. Client advised not to appeal."),
    "Motor Accident Compensation Claim": ("Petition", "The New India Assurance Co. Ltd., Divisional Office, Bengaluru. Phone 080-2200-2110.", "Medical bills and disability certificate were submitted. Award received."),
    "Trademark Infringement Notice": ("Other", "Fresh Bites LLP, Koramangala, Bengaluru. Partner: Ms. N. Kapoor. Phone 98450-50505.", "Waiting for the reply to the cease and desist notice (15 days)."),
}


# six more finished cases, so the case-duration report has something to compare (title, text, court and client are looked up by name)
CLOSED_MORE = [
    dict(title="Bail Application - Section 437 CrPC", desc="Regular bail for the accused in a cheating case.", category="Criminal", ctype="Application", client="suresh.babu@example.com",
         court="Sessions Court, Bengaluru", filed=240, closed=150, outcome="won", off="Crl.Misc. 118/2026", opp="State of Karnataka",
         opp_details="Represented by the Public Prosecutor. Phone 080-2200-2201.", notes="Surety arranged by the family.",
         result="Bail granted on furnishing a surety. The client was released the same week."),
    dict(title="Consumer Refund Claim - Electronics", desc="Refund claim for a faulty laptop sold with a false warranty.", category="Consumer", ctype="Complaint", client="irfan.m@example.com",
         court="District Consumer Disputes Redressal Commission", filed=520, closed=200, outcome="won", off="CC 14/2025", opp="Digital World Retail Pvt. Ltd.",
         opp_details="Showroom manager: Mr. A. Pinto. Phone 080-2200-2202.", notes="Invoice and warranty card were the key evidence.",
         result="The Commission ordered a full refund with Rs. 10,000 as compensation for the delay."),
    dict(title="Service Appeal - Promotion Denied", desc="Writ appeal against refusal of promotion despite seniority.", category="Employment", ctype="Appeal", client="lakshmi.devi@example.com",
         court="High Court of Karnataka", filed=1500, closed=400, outcome="lost", off="W.A. 702/2022", opp="State Transport Corporation",
         opp_details="Represented by the Government Pleader. Phone 080-2200-2203.", notes="Client advised that a further appeal had weak grounds.",
         result="Appeal dismissed. The Division Bench upheld the department's decision."),
    dict(title="Divorce Petition - Contested", desc="Contested divorce with a claim for maintenance and custody.", category="Family", ctype="Petition", client="kavitha.reddy@example.com",
         court="Family Court, Bengaluru", filed=700, closed=300, outcome="won", off="F.C. 88/2024", opp="Sri. Anil Reddy",
         opp_details="Represented by Adv. P. Nair. Phone 080-2200-2204.", notes="Mediation failed twice.",
         result="Divorce decree granted. Maintenance fixed at Rs. 15,000 per month and custody given to the client."),
    dict(title="Cheque Dishonour - Compromise", desc="Complaint for a dishonoured cheque of Rs. 2,80,000, settled out of court.", category="Criminal", ctype="Complaint", client="ravi.kumar.b@example.com",
         court="Sessions Court, Bengaluru", filed=330, closed=120, outcome="", off="C.C. 1760/2025", opp="Sri. Mahesh Rao",
         opp_details="Individual. Phone 98440-60606.", notes="Settled after the second hearing.",
         result="Matter compromised between the parties. The accused paid the full cheque amount."),
    dict(title="Land Title Dispute - Hebbal", desc="Suit for declaration of title and permanent injunction.", category="Property", ctype="Suit", client="rajesh.gowda@example.com",
         court="City Civil Court", filed=1400, closed=500, outcome="won", off="O.S. 330/2022", opp="Sri. Narayan Swamy",
         opp_details="Represented by Adv. G. Hegde. Phone 080-2200-2206.", notes="Revenue records were decisive.",
         result="Declaration of title granted and the injunction made permanent."),
]


def add_closed_cases(s, lawyer, clients, courts, first_no):
    """Adds the finished cases above if they are not there yet. Returns how many were added."""
    n, made = first_no, 0
    for r in CLOSED_MORE:
        if s.query(Case).filter_by(lawyer_id=lawyer.id, title=r["title"]).first(): continue
        while s.query(Case.id).filter_by(case_no=f"DM-{TODAY.year}-{n:04d}").first(): n += 1
        filed, closed = D(-r["filed"]), D(-r["closed"]); ct, cl = courts[r["court"]], clients[r["client"]]
        c = Case(case_no=f"DM-{TODAY.year}-{n:04d}", title=r["title"], description=r["desc"], category=r["category"], case_type=r["ctype"], status="Closed",
                 outcome=r["outcome"] or None, lawyer_id=lawyer.id, client_id=cl.id, court_id=ct.id, court_name=ct.name, judge=ct.judge, court_room=ct.room,
                 official_no=r["off"], opposite_party=r["opp"], opposite_details=r["opp_details"], notes=r["notes"], filing_date=filed, closing_date=closed,
                 outcome_details=r["result"], opened_at=dt.datetime.combine(filed, dt.time(10, 0)), updated_at=dt.datetime.now())
        s.add(c); s.flush()
        label = f"Closed ({r['outcome']})" if r["outcome"] else "Closed"
        s.add(Activity(case_id=c.id, kind="Status", title=f"Status changed to {label} - took {span_text(filed, closed)}", details="Case closed.",
                       event_at=dt.datetime.combine(closed, dt.time(12, 0)), done=True, visible=True, created_at=dt.datetime.combine(closed, dt.time(12, 0))))
        s.add(CaseVersion(case_id=c.id, version_no=1, changed_by=lawyer.id, changed_at=dt.datetime.combine(filed, dt.time(10, 0)),
                          changes=json.dumps([{"field": "Case", "old": "", "new": "Created"}])))
        n += 1; made += 1
    return made


def add_checklists(s, cases):
    """Gives a few open cases their standard document checklist (nothing uploaded yet, so every item shows as Required)."""
    made = 0
    for c in cases:
        if s.query(ChecklistItem.id).filter_by(case_id=c.id).first(): continue
        for name, cat in CHECKLIST_DEFAULTS.get(c.category, CHECKLIST_DEFAULTS["Civil"]):
            s.add(ChecklistItem(case_id=c.id, name=name, category=cat, required=True)); made += 1
        s.add(ChecklistItem(case_id=c.id, name="Any earlier court orders", category="Court Orders", required=False,
                            note="Only if there are any")); made += 1
    return made


ARCHIVED_DEMO = "Recovery Suit - Unpaid Invoices"        # a finished case that is shown as archived


# address and private notes for the demo clients, by e-mail
CLIENT_EXTRA = {
    "ravi.kumar.a@example.com": ("14, 3rd Cross, Yelahanka New Town, Bengaluru 560064", "Prefers phone calls in the evening. Original sale deed is in the office safe."),
    "ravi.kumar.b@example.com": ("7, 5th Main, Jayanagar, Bengaluru 560011", "Different person from the other Ravi Kumar (CL-0001). Check the Client ID before filing."),
    "demo.client@jurisnova.test": ("22, Indiranagar 2nd Stage, Bengaluru 560038", "Uses the client portal. Divorce matter: handle with care."),
    "irfan.m@example.com": ("5, Shivaji Nagar, Bengaluru 560051", "Has all purchase documents for the flat."),
    "lakshmi.devi@example.com": ("31, Rajajinagar, Bengaluru 560010", "Retired employee. Needs documents explained in Kannada."),
    "suresh.babu@example.com": ("9, Malleshwaram, Bengaluru 560003", "Family is arranging the surety."),
    "priya.menon@example.com": ("18, Koramangala 4th Block, Bengaluru 560034", ""),
    "rajesh.gowda@example.com": ("2, Hebbal Kempapura, Bengaluru 560024", "Owns the disputed land jointly with his brother."),
    "kavitha.reddy@example.com": ("40, HSR Layout Sector 2, Bengaluru 560102", "Trademark notice is a separate, new matter."),
}


def span_text(start, end):
    """Same wording the app uses for 'time taken'."""
    months = (end.year - start.year) * 12 + end.month - start.month
    def add(d, n):
        y, mo = divmod(d.month - 1 + n, 12); y += d.year; mo += 1
        import calendar
        return dt.date(y, mo, min(d.day, calendar.monthrange(y, mo)[1]))
    if add(start, months) > end: months -= 1
    days = (end - add(start, months)).days
    y, m = divmod(months, 12)
    parts = [f"{n} {w}{'' if n == 1 else 's'}" for n, w in ((y, "year"), (m, "month"), (days, "day")) if n]
    return ", ".join(parts) or "Same day"


def add_progress(s, lawyer):
    """Progress timeline + final-outcome fields for demo cases. Only fills cases that have no progress yet, so it is safe to run again."""
    added = 0
    for c in s.query(Case).filter_by(lawyer_id=lawyer.id):
        if c.status in DONE_STATES and not c.final_outcome:                       # finished cases get the new outcome fields too
            c.final_outcome = {"won": "Won", "lost": "Lost"}.get(c.outcome or "", "Settled" if not c.outcome else "Other")
            c.judgment_date = c.closing_date; c.judgment_details = c.outcome_details or ""
            c.appeal_status = "Not Applicable" if c.outcome == "won" else "Not Filed"
            c.closure_notes = "Closed after final judgment."
        if s.query(CaseProgress.id).filter_by(case_id=c.id).first(): continue
        start = c.filing_date or c.opened_at.date()
        end = c.closing_date if c.status in DONE_STATES and c.closing_date else TODAY
        done_all = c.status in DONE_STATES
        depth = len(STAGES) if done_all else (c.id % 6) + 1                        # how many stages this open case has reached
        reached = STAGES[:depth] if not done_all else STAGES
        span = max((end - start).days, len(reached))
        notes = ["Plaint/petition filed and registered.", "Court issued notice to the opposite party.", "Written statement received from the defendant.",
                 "Documents and affidavits filed as evidence.", "Witnesses examined and cross-examined.", "Both sides completed their arguments.",
                 "Court reserved its judgment.", "Judgment pronounced in open court.", "Case closed after judgment."]
        for i, st in enumerate(reached):
            on = start + dt.timedelta(days=round(span * (i + 1) / (len(reached) + (0 if done_all else 1))))
            last = i == len(reached) - 1 and not done_all
            nxt = STAGES[i + 1] if i + 1 < len(STAGES) else ""
            s.add(CaseProgress(case_id=c.id, stage=st, stage_status="In Progress" if last else "Completed", update_date=min(on, TODAY),
                               description=notes[i], next_action=(f"Prepare for: {nxt}" if (last and nxt) else ""),
                               next_action_date=(TODAY + dt.timedelta(days=14)) if (last and nxt) else None, created_by=lawyer.id))
            added += 1
    return added


PDF = b"%PDF-1.4\n1 0 obj<</Type/Catalog/Pages 2 0 R>>endobj\n2 0 obj<</Type/Pages/Kids[3 0 R]/Count 1>>endobj\n3 0 obj<</Type/Page/Parent 2 0 R/MediaBox[0 0 300 120]/Contents 4 0 R/Resources<</Font<</F1 5 0 R>>>>>>endobj\n4 0 obj<</Length 52>>stream\nBT /F1 14 Tf 20 60 Td (JurisNova demo document) Tj ET\nendstream endobj\n5 0 obj<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>endobj\ntrailer<</Root 1 0 R/Size 6>>\n%%EOF"


def add_client_records(s, lawyer):
    """A few messages and documents for the demo client so the client panel and the planner's review list are not empty. Runs once."""
    import uuid
    cl = s.query(Client).filter_by(lawyer_id=lawyer.id, email=CLIENT_EMAIL).first()
    if not cl or not cl.user_id: return
    if not s.query(Message.id).filter_by(client_id=cl.id).first():
        talk = [(lawyer.id, "Good morning Anita. Please upload your marriage certificate and address proof when you can.", 5),
                (cl.user_id, "Good morning, ma'am. I will upload them today.", 5),
                (cl.user_id, "Uploaded the marriage certificate. Is Tuesday fine for the counselling session?", 3),
                (lawyer.id, "Thank you, I have received it. Tuesday at 2:30 PM is fine. See you at the Family Court.", 2)]
        for sender, body, days in talk:
            s.add(Message(client_id=cl.id, sender_id=sender, body=body, created_at=dt.datetime.now() - dt.timedelta(days=days),
                          read_at=dt.datetime.now() if sender == cl.user_id else None))
    cases = {c.title: c for c in s.query(Case).filter_by(lawyer_id=lawyer.id)}
    ITEM = {"Marriage_certificate.pdf": "Marriage certificate", "Identity_proof_Aadhaar.pdf": "Identity proof"}
    plan = [("Divorce by Mutual Consent", "Marriage_certificate.pdf", "Evidence", "Uploaded", True, 3),
            ("Divorce by Mutual Consent", "Identity_proof_Aadhaar.pdf", "Identity Proof", "Reviewed", True, 5),
            ("Defective Flat - Consumer Complaint", "Builder_agreement.pdf", "Agreements", "Uploaded", False, 2)]
    for title, name, cat, status, shared, days in plan:
        c = cases.get(title)
        if not c: continue
        item = s.query(ChecklistItem).filter_by(case_id=c.id, name=ITEM.get(name, "")).first() if name in ITEM else None   # tie it to the matching required document
        have = s.query(Document).filter_by(case_id=c.id, name=name).first()
        if have:
            if have.uploaded_by is None: have.uploaded_by = "client"
            if item and not have.checklist_id: have.checklist_id = item.id
            continue
        stored = uuid.uuid4().hex + ".pdf"; (UPLOADS / stored).write_bytes(PDF)
        s.add(Document(lawyer_id=lawyer.id, case_id=c.id, name=name, category=cat, status=status, stored_name=stored, size=len(PDF), shared=shared,
                       checklist_id=item.id if item else None, uploaded_by="client", uploaded_at=dt.datetime.now() - dt.timedelta(days=days)))


def main():
    with SessionLocal() as s:
        existing = s.query(User).filter_by(email=LAWYER_EMAIL).first()
        if existing:
            # already loaded: only fill in court details that are still empty (older versions of this script left some blank)
            changed = 0
            for spec_ in COURTS.values():
                row = s.query(Court).filter_by(lawyer_id=existing.id, name=spec_["name"]).first()
                if not row: continue
                for k, v in spec_.items():
                    if not getattr(row, k, None) or (k in ("email", "notes", "phone") and getattr(row, k) == ""):
                        setattr(row, k, v); changed += 1
            for title, (ctype, opp, notes) in EXTRA.items():
                row = s.query(Case).filter_by(lawyer_id=existing.id, title=title).first()
                if not row: continue
                for k, v in (("case_type", ctype), ("opposite_details", opp), ("notes", notes)):
                    if not getattr(row, k): setattr(row, k, v); changed += 1
            clients = {c.email: c for c in s.query(Client).filter_by(lawyer_id=existing.id)}
            courts = {c.name: c for c in s.query(Court).filter_by(lawyer_id=existing.id)}
            added = add_closed_cases(s, existing, clients, courts, s.query(Case).filter_by(lawyer_id=existing.id).count() + 1)
            open_cases = [c for c in s.query(Case).filter_by(lawyer_id=existing.id) if c.title in (
                "Property Dispute - Sy. No. 45, Yelahanka", "Divorce by Mutual Consent", "Defective Flat - Consumer Complaint")]
            for cl_ in s.query(Client).filter_by(lawyer_id=existing.id):
                if cl_.email in CLIENT_EXTRA:
                    if not cl_.address: cl_.address = CLIENT_EXTRA[cl_.email][0]; changed += 1
                    if not cl_.notes: cl_.notes = CLIENT_EXTRA[cl_.email][1]
                    if not cl_.created_at: cl_.created_at = dt.datetime.now() - dt.timedelta(days=200)
            lists = add_checklists(s, open_cases)
            if not s.query(Case.id).filter_by(lawyer_id=existing.id, is_archived=True).first():
                row = s.query(Case).filter_by(lawyer_id=existing.id, title=ARCHIVED_DEMO).first()
                if row and row.status in ("Closed", "Disposed"): row.is_archived = True
            added_p = add_progress(s, existing)
            add_client_records(s, existing)
            s.commit()
            print(f"Sample data is already loaded. Filled in {changed} empty detail(s), added {added} finished case(s) and {lists} checklist item(s).")
            return

        # ---------------------------------------------------------------- users
        lawyer = User(name="Adv. Meera Nair", email=LAWYER_EMAIL, password_hash=hash_pw(PASSWORD), role="lawyer",
                      phone="9845012345", bar_no="KAR/2231/2014", firm="Nair & Associates", city="Bengaluru", years_exp=12,
                      practice_areas="Civil, Criminal, Family, Consumer, Property", qualifications="B.A. LL.B., LL.M. (Criminal Law)",
                      consultation_fee=1500, office_address="3rd Floor, Lawyers' Chambers, Nrupathunga Road, Bengaluru 560002",
                      sec_q=SEC_QUESTIONS[0], sec_a_hash=hash_pw(norm_ans("demo")), verified=True)
        portal = User(name="Anita Sharma", email=CLIENT_EMAIL, password_hash=hash_pw(PASSWORD), role="client", phone="9886033333",
                      sec_q=SEC_QUESTIONS[0], sec_a_hash=hash_pw(norm_ans("demo")))
        s.add_all([lawyer, portal]); s.flush()

        # ---------------------------------------------------------------- courts (one of each important type)
        def court(key, **kw):
            c = Court(lawyer_id=lawyer.id, **kw); s.add(c); return c
        C = {k: court(k, **v) for k, v in COURTS.items()}
        s.flush()

        # ---------------------------------------------------------------- clients (two different people share a name on purpose)
        people = [("Ravi Kumar", "98450 11111", "ravi.kumar.a@example.com"), ("Ravi Kumar", "99001 22222", "ravi.kumar.b@example.com"),
                  ("Anita Sharma", "98860 33333", CLIENT_EMAIL), ("Mohammed Irfan", "97420 44444", "irfan.m@example.com"),
                  ("Lakshmi Devi", "96320 55555", "lakshmi.devi@example.com"), ("Suresh Babu", "98440 66666", "suresh.babu@example.com"),
                  ("Priya Menon", "98800 77777", "priya.menon@example.com"), ("Rajesh Gowda", "99720 88888", "rajesh.gowda@example.com"),
                  ("Kavitha Reddy", "98450 99999", "kavitha.reddy@example.com")]
        cl = [Client(lawyer_id=lawyer.id, name=n, phone=p, email=e, user_id=portal.id if e == CLIENT_EMAIL else None,
                     address=CLIENT_EXTRA[e][0], notes=CLIENT_EXTRA[e][1], created_at=dt.datetime.now() - dt.timedelta(days=60 + 90 * i))
              for i, (n, p, e) in enumerate(people)]
        s.add_all(cl); s.flush()

        # ---------------------------------------------------------------- cases
        # (title, description, category, status, client, court, filed X days ago, closed X days ago, outcome, what happened, court no., opposite party)
        spec = [
            ("Property Dispute - Sy. No. 45, Yelahanka", "Suit for declaration of title and permanent injunction over agricultural land.", "Property", "Active", 0, "cc", 840, None, None, "", "O.S. 1234/2024", "M/s Greenfield Developers"),
            ("Cheque Bounce - Section 138 NI Act", "Complaint after the cheque for Rs. 4,50,000 was returned unpaid.", "Criminal", "Active", 1, "ses", 400, None, None, "", "C.C. 2208/2025", "Sri. Vikram Nayak"),
            ("Divorce by Mutual Consent", "Petition under Section 13B of the Hindu Marriage Act.", "Family", "Pending", 2, "fam", 120, None, None, "", "M.C. 310/2026", "Sri. Rohit Sharma"),
            ("Defective Flat - Consumer Complaint", "Complaint against the builder for delay and poor construction quality.", "Consumer", "Active", 3, "con", 200, None, None, "", "CC 87/2026", "Skyline Builders Pvt. Ltd."),
            ("Wrongful Termination - Service Matter", "Challenge to dismissal without a domestic enquiry.", "Employment", "On Hold", 4, "hc", 700, None, None, "", "W.P. 18890/2024", "State Transport Corporation"),
            ("Writ Petition - Land Acquisition", "Challenge to the acquisition notification and compensation award.", "Property", "Active", 7, "hc", 500, None, None, "", "W.P. 5521/2025", "State of Karnataka"),
            ("Criminal Appeal - Special Leave Petition", "SLP against the High Court order refusing to quash the FIR.", "Criminal", "Active", 5, "sc", 300, None, None, "", "SLP(Crl) 3021/2025", "State of Karnataka"),
            ("Partition Suit - Ancestral Property", "Suit for partition and separate possession of ancestral house and land.", "Property", "Closed", 6, "cc", 1780, 95, "won",
             "Final decree passed for partition. The client received a 50% share of the property and mesne profits.", "O.S. 410/2021", "Sri. Gopal Menon"),
            ("Recovery Suit - Unpaid Invoices", "Suit to recover Rs. 6,20,000 for goods supplied.", "Civil", "Closed", 8, "cc", 900, 60, "lost",
             "Suit dismissed for lack of documentary proof of delivery. After advice, no appeal was filed.", "O.S. 1180/2023", "M/s Sunrise Traders"),
            ("Motor Accident Compensation Claim", "Claim for injuries suffered in a road accident on NH-44.", "Civil", "Disposed", 2, "mact", 1200, 30, "won",
             "Tribunal awarded Rs. 8,50,000 with 7.5% interest. Compensation received and the case was disposed of.", "MVC 905/2022", "The New India Assurance Co."),
            ("Trademark Infringement Notice", "Cease and desist notice for a deceptively similar brand name.", "Corporate", "Pending", 8, None, 20, None, None, "", "", "Fresh Bites LLP"),
        ]
        cases = []
        for i, (title, desc, cat, status, ci, ck, filed_ago, closed_ago, outcome, result, off_no, opp) in enumerate(spec, 1):
            filed = D(-filed_ago); closed = D(-closed_ago) if closed_ago is not None else None
            ct = C[ck] if ck else None
            c = Case(case_no=f"DM-{TODAY.year}-{i:04d}", title=title, description=desc, category=cat, status=status, outcome=outcome,
                     lawyer_id=lawyer.id, client_id=cl[ci].id, court_id=ct.id if ct else None, court_name=ct.name if ct else "",
                     judge=ct.judge if ct else "", court_room=ct.room if ct else "", official_no=off_no, opposite_party=opp,
                     filing_date=filed, closing_date=closed, outcome_details=result,
                     case_type=EXTRA[title][0], opposite_details=EXTRA[title][1], notes=EXTRA[title][2],
                     opened_at=dt.datetime.combine(filed, dt.time(10, 0)), updated_at=dt.datetime.now())
            cases.append(c)
        s.add_all(cases); s.flush()
        c1, c2, c3, c4, c5, c6, c7, c8, c9, c10, c11 = cases

        # ---------------------------------------------------------------- hearings (+ the calendar entry the app creates for each)
        def hearing(case, when, purpose, status="Scheduled", outcome="", notes="", next_date=None, visible=False):
            ct = s.get(Court, case.court_id)
            h = Hearing(case_id=case.id, court_id=case.court_id, hearing_at=when, room=ct.room, judge=ct.judge, purpose=purpose, notes=notes,
                        outcome=outcome, next_hearing_date=next_date, status=status, visible=visible, created_by=lawyer.id)
            s.add(h); s.flush()
            if status == "Scheduled":
                s.add(Appointment(lawyer_id=lawyer.id, case_id=case.id, kind="hearing", hearing_id=h.id,
                                  title=f"Hearing: {case.title}", starts_at=when, ends_at=when + dt.timedelta(minutes=60),
                                  location=hearing_loc(s, case, h.room), client_id=case.client_id if visible else None))
        hearing(c1, T(-45, 10, 30), "Framing of issues", "Completed", "Issues framed. Plaintiff's evidence fixed for the next date.")
        hearing(c1, T(3, 10, 30), "Plaintiff's evidence", visible=True)
        hearing(c2, T(1, 11, 0), "Cross-examination of complainant")
        hearing(c2, T(-30, 11, 0), "Appearance and plea", "Completed", "Accused pleaded not guilty. Trial to proceed.")
        hearing(c3, T(8, 14, 30), "Counselling session", visible=True)
        hearing(c4, T(5, 11, 30), "Arguments on admission", visible=True)
        hearing(c5, T(-3, 10, 0), "Final hearing", "Postponed", "Postponed on the court's own motion.", next_date=D(21))
        hearing(c6, T(0, 15, 0), "Admission hearing")
        hearing(c6, T(-10, 10, 30), "Interim relief", "Cancelled", notes="Cancelled because the judge was on leave.")
        hearing(c7, T(14, 10, 30), "Final hearing")
        for days, purpose, out in [(-1700, "Framing of issues", "Issues framed."), (-1000, "Evidence", "Evidence of both sides recorded."),
                                   (-300, "Arguments", "Arguments completed. Reserved for judgment."), (-95, "Judgment", "Final decree passed in favour of the client.")]:
            hearing(c8, T(days, 11, 0), purpose, "Completed", out)
        hearing(c9, T(-62, 12, 0), "Judgment", "Completed", "Suit dismissed.")

        # ---------------------------------------------------------------- meetings
        for days, h, m, who, case in [(2, 16, 0, cl[2], c3), (4, 15, 0, cl[0], c1), (6, 12, 0, cl[8], c11)]:
            s.add(Appointment(lawyer_id=lawyer.id, case_id=case.id, client_id=who.id, kind="meeting",
                              title=f"Consultation: {who.name}", starts_at=T(days, h, m), ends_at=T(days, h, m) + dt.timedelta(minutes=30),
                              location="Office, Nrupathunga Road"))

        # ---------------------------------------------------------------- tasks and deadlines (some are for the client)
        def task(case, title, due, status="Pending", who="lawyer", desc=""):
            done = dt.datetime.now() - dt.timedelta(days=1) if status == "Completed" else None
            s.add(CaseDeadline(case_id=case.id, title=title, description=desc, due_date=due, assigned_to=who,
                               status=status, completed_at=done, created_by=lawyer.id))
        task(c1, "File reply to the written statement", D(-4), desc="Overdue: the court gave 10 days.")
        task(c2, "Collect the bank's cheque return memo", D(2), "In Progress")
        task(c3, "Prepare the joint affidavit for mutual consent", D(6))
        task(c4, "Upload the builder agreement and payment receipts", D(3), who="client", desc="Needed for the arguments on admission.")
        task(c6, "Draft the annexures to the writ petition", D(5), "In Progress")
        task(c8, "Collect the certified copy of the decree", D(-100), "Completed")
        task(c1, "Sign the vakalatnama", D(-2), who="client", desc="Overdue: please visit the office.")
        task(c7, "Prepare the SLP synopsis and list of dates", D(9))
        task(c3, "Provide the marriage certificate and photographs", D(4), who="client")

        # ---------------------------------------------------------------- payments: paid, part paid, pending and overdue
        def pay(case, kind, amount, paid, due, desc, paid_days_ago=None):
            status = "paid" if paid >= amount else "partial" if paid > 0 else "pending"
            p = Payment(case_id=case.id, amount=amount, amount_paid=paid, status=status, kind=kind, description=desc, due_date=due, method=("Bank transfer" if amount > 5000 else "UPI") if paid > 0 else "",
                        paid_at=dt.datetime.now() - dt.timedelta(days=paid_days_ago or 0) if paid > 0 else None)
            s.add(p); s.flush()
            if paid > 0: p.receipt_no = f"RCT-{p.paid_at.year}-{p.id:05d}"
        pay(c1, "Case fee", 75000, 75000, D(-130), "Retainer for the title suit", 120)
        pay(c1, "Case fee", 25000, 10000, D(10), "Fee for the evidence stage", 6)
        pay(c2, "Case fee", 50000, 0, D(7), "Fee for the cheque bounce trial")
        pay(c3, "Consultation fee", 1500, 1500, D(-115), "First consultation", 115)
        pay(c3, "Case fee", 35000, 0, D(-5), "Fee for the divorce petition")
        pay(c4, "Case fee", 40000, 15000, D(20), "Consumer complaint fee", 25)
        pay(c6, "Case fee", 120000, 0, D(15), "Writ petition fee")
        pay(c8, "Case fee", 200000, 200000, D(-1750), "Partition suit fee", 100)

        # ---------------------------------------------------------------- expenses
        for case, cat, desc, amt, days, status in [
                (c1, "Court fees", "Court fee on the plaint", 2500, -100, "Paid"), (c1, "Printing & copying", "Copies of the sale deeds", 1200, -20, "Paid"),
                (c1, "Travel", "Local travel for the site inspection", 1800, -3, "Paid"), (c2, "Filing / registry", "Registry charges for the complaint", 3000, -390, "Paid"),
                (c2, "Courier", "Legal notice by speed post", 450, -8, "Paid"), (c4, "Expert / witness fees", "Civil engineer's inspection report", 10000, -15, "Pending"),
                (c6, "Stamp duty", "Stamp paper for the affidavit", 5000, -12, "Paid"), (c6, "Court fees", "Court fee on the writ petition", 7500, -2, "Pending"),
                (c7, "Travel", "Flight and stay for the Delhi hearing", 14000, -5, "Paid"), (c8, "Court fees", "Court fee on the plaint", 12000, -1700, "Paid")]:
            s.add(CaseExpense(case_id=case.id, category=cat, description=desc, amount=amt, expense_date=D(days), status=status, created_by=lawyer.id))

        # ---------------------------------------------------------------- timeline and case history
        def note(case, kind, title, details, days, visible=True):
            when = T(days, 12)
            s.add(Activity(case_id=case.id, kind=kind, title=title, details=details, event_at=when, done=True, visible=visible, created_at=when))
        note(c1, "Update", "Notice served on the opposite party", "Summons served on the developer's office.", -80)
        note(c1, "Update", "Written statement received", "Defendant filed the written statement.", -30)
        note(c2, "Update", "Complaint registered", "Cognizance taken by the court.", -350)
        note(c4, "Update", "Notice to the builder", "Legal notice sent. No reply received.", -150)
        note(c7, "Update", "SLP filed", "Registry objections cleared.", -120)
        note(c8, "Status", f"Status changed to Closed (won) - took {span_text(D(-1780), D(-95))}", "Case closed after the final decree.", -95)
        note(c9, "Status", f"Status changed to Closed (lost) - took {span_text(D(-900), D(-60))}", "Suit dismissed.", -60)
        note(c10, "Status", f"Status changed to Disposed (won) - took {span_text(D(-1200), D(-30))}", "Compensation awarded.", -30)
        note(c3, "Update", "Petition filed", "Joint petition filed in the Family Court.", -100)
        note(c1, "Update", "Internal note: settlement is unlikely", "Client refuses mediation.", -10, visible=False)
        s.add_all([CaseVersion(case_id=c.id, version_no=1, changed_by=lawyer.id, changed_at=dt.datetime.combine(c.filing_date, dt.time(10, 0)),
                               changes=json.dumps([{"field": "Case", "old": "", "new": "Created"}])) for c in cases])
        s.add(CaseVersion(case_id=c1.id, version_no=2, changed_by=lawyer.id, changed_at=dt.datetime.now() - dt.timedelta(days=60),
                          changes=json.dumps([{"field": "Judge", "old": "", "new": "Smt. L. Prabha"}, {"field": "Court room", "old": "", "new": "CCH-23"}])))
        add_closed_cases(s, lawyer, {c.email: c for c in cl}, {c.name: c for c in C.values()}, len(cases) + 1)
        add_checklists(s, [c1, c3, c4])
        c9.is_archived = True                             # shows how an archived case looks
        add_progress(s, lawyer)
        add_client_records(s, lawyer)
        s.commit()

        print("Sample data loaded.\n")
        print(f"  Lawyer login : {LAWYER_EMAIL}   password: {PASSWORD}")
        print(f"  Client login : {CLIENT_EMAIL}   password: {PASSWORD}   (Anita Sharma)")
        print(f"\n  {len(C)} courts, {len(cl)} clients (two named Ravi Kumar), {len(cases)} cases, with hearings, tasks, payments and expenses.")


if __name__ == "__main__":
    main()