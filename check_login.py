"""
Checks the demo logins and can repair them.

Run from the folder that contains main.py (it uses the same .env, so the same database as your server):

    python check_login.py          shows what is wrong, changes nothing
    python check_login.py --fix    creates or repairs the two demo accounts so that they log in with Demo@1234
"""
import sys
import bcrypt
from sqlalchemy import func
from main import SessionLocal, User, DB_URL, hash_pw, norm_ans, SEC_QUESTIONS

PASSWORD = "Demo@1234"
DEMO = [("demo.lawyer@jurisnova.test", "lawyer", "Adv. Meera Nair"), ("demo.client@jurisnova.test", "client", "Anita Sharma")]
fix = "--fix" in sys.argv
where = DB_URL.split("@")[-1] if "@" in DB_URL else DB_URL
print(f"Database used by this script: {where}\n")

with SessionLocal() as s:
    print("Accounts in this database:", s.query(func.count(User.id)).scalar())
    print("Admin accounts:", ", ".join(u.email for u in s.query(User).filter_by(role="admin")) or "none")
    print()
    for email, role, name in DEMO:
        u = s.query(User).filter_by(email=email).first()
        if not u:
            print(f"[MISSING]  {email}: not in this database. Run 'python sample_data.py' (or use --fix to create just this login).")
            if fix:
                u = User(name=name, email=email, role=role, password_hash=hash_pw(PASSWORD), phone="9886033333", is_active=True,
                         verified=True, sec_q=SEC_QUESTIONS[0], sec_a_hash=hash_pw(norm_ans("demo")))
                if role == "lawyer": u.bar_no, u.city = "KAR/2231/2014", "Bengaluru"
                s.add(u); print("           created.")
            continue
        ok = bcrypt.checkpw(PASSWORD.encode(), u.password_hash.encode())
        print(f"[{'OK' if ok and u.is_active else 'PROBLEM'}]  {email}: role={u.role}, active={u.is_active}, password {'matches' if ok else 'DOES NOT match'} {PASSWORD}")
        if fix and (not ok or not u.is_active):
            u.password_hash, u.is_active = hash_pw(PASSWORD), True
            if role == "lawyer": u.verified = True
            print("           repaired.")
    s.commit()
print("\nDone. Log in with the email above and password", PASSWORD, "(restart the server if you replaced main.py).")