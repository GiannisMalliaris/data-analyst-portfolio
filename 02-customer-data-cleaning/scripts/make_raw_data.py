"""Generate 3 messy customer files that overlap (synthetic people, no real data).

Scenario: a Greek fitness-equipment retailer has customers in 3 systems:
  1. crm_export.csv         — old CRM, semicolon-separated, Windows-1253 (Greek) encoding, names in Greek
  2. eshop_customers.xlsx   — e-shop admin export, title rows above the header, Latin names
  3. newsletter_signups.csv — Mailchimp-style list, email + first name + messy consent flags
The same person often appears in 2–3 files with different spellings, phone formats and email casing.
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

random.seed(7)
RAW = Path(__file__).resolve().parent.parent / "raw"
RAW.mkdir(parents=True, exist_ok=True)

FIRST = [("Γιώργος", "Giorgos", "m"), ("Νίκος", "Nikos", "m"), ("Κώστας", "Kostas", "m"), ("Δημήτρης", "Dimitris", "m"),
         ("Γιάννης", "Giannis", "m"), ("Παναγιώτης", "Panagiotis", "m"), ("Χρήστος", "Christos", "m"),
         ("Βασίλης", "Vasilis", "m"), ("Αλέξανδρος", "Alexandros", "m"), ("Σπύρος", "Spyros", "m"),
         ("Μαρία", "Maria", "f"), ("Ελένη", "Eleni", "f"), ("Κατερίνα", "Katerina", "f"), ("Δήμητρα", "Dimitra", "f"),
         ("Σοφία", "Sofia", "f"), ("Αναστασία", "Anastasia", "f"), ("Γεωργία", "Georgia", "f"),
         ("Χριστίνα", "Christina", "f"), ("Αθηνά", "Athina", "f"), ("Ιωάννα", "Ioanna", "f")]
# (greek masc, latin masc, greek fem, latin fem)
LAST = [("Παπαδόπουλος", "Papadopoulos", "Παπαδοπούλου", "Papadopoulou"),
        ("Γεωργίου", "Georgiou", "Γεωργίου", "Georgiou"),
        ("Οικονόμου", "Oikonomou", "Οικονόμου", "Oikonomou"),
        ("Νικολάου", "Nikolaou", "Νικολάου", "Nikolaou"),
        ("Παπαδάκης", "Papadakis", "Παπαδάκη", "Papadaki"),
        ("Βασιλείου", "Vasileiou", "Βασιλείου", "Vasileiou"),
        ("Αθανασίου", "Athanasiou", "Αθανασίου", "Athanasiou"),
        ("Κωνσταντίνου", "Konstantinou", "Κωνσταντίνου", "Konstantinou"),
        ("Μαυρίδης", "Mavridis", "Μαυρίδου", "Mavridou"),
        ("Καραγιάννης", "Karagiannis", "Καραγιάννη", "Karagianni"),
        ("Αντωνίου", "Antoniou", "Αντωνίου", "Antoniou"),
        ("Δημητρίου", "Dimitriou", "Δημητρίου", "Dimitriou"),
        ("Ιωάννου", "Ioannou", "Ιωάννου", "Ioannou"),
        ("Χατζής", "Chatzis", "Χατζή", "Chatzi"),
        ("Σταματόπουλος", "Stamatopoulos", "Σταματοπούλου", "Stamatopoulou"),
        ("Λαμπρόπουλος", "Lampropoulos", "Λαμπροπούλου", "Lampropoulou"),
        ("Αλεξίου", "Alexiou", "Αλεξίου", "Alexiou"),
        ("Μιχαηλίδης", "Michailidis", "Μιχαηλίδου", "Michailidou"),
        ("Πετρόπουλος", "Petropoulos", "Πετροπούλου", "Petropoulou"),
        ("Ζαχαρίου", "Zachariou", "Ζαχαρίου", "Zachariou")]
CITIES = [("Αθήνα", "Athens"), ("Θεσσαλονίκη", "Thessaloniki"), ("Πάτρα", "Patra"), ("Ηράκλειο", "Heraklion"),
          ("Λάρισα", "Larisa"), ("Βόλος", "Volos"), ("Χαλκίδα", "Chalkida"), ("Ιωάννινα", "Ioannina"),
          ("Καλαμάτα", "Kalamata"), ("Ρόδος", "Rodos")]
DOMAINS = ["gmail.com", "gmail.com", "gmail.com", "yahoo.gr", "hotmail.com", "outlook.com", "otenet.gr"]

people = []
used_emails = set()
for pid in range(1, 1401):
    fg, fl, sex = random.choice(FIRST)
    lm = random.choice(LAST)
    lg, ll = (lm[0], lm[1]) if sex == "m" else (lm[2], lm[3])
    while True:
        email = f"{fl.lower()}.{ll.lower()}{random.choice(['', str(random.randint(1, 99)), str(random.randint(70, 99))])}@{random.choice(DOMAINS)}"
        if email not in used_emails:
            used_emails.add(email)
            break
    mobile = "69" + str(random.randint(0, 9)) + f"{random.randint(0, 9999999):07d}"
    people.append({"pid": pid, "fg": fg, "fl": fl, "lg": lg, "ll": ll, "email": email, "mobile": mobile,
                   "city": random.choice(CITIES), "first_seen": date(2019, 1, 1) + timedelta(days=random.randint(0, 2400))})


def phone_variant(m):
    return random.choice([m, f"+30{m}", f"+30 {m[:3]} {m[3:6]} {m[6:]}", f"0030{m}", f"{m[:3]}-{m[3:]}",
                          f"({m[:3]}) {m[3:]}", f"{m[:4]} {m[4:]}"])


def email_variant(e):
    r = random.random()
    if r < 0.7:
        return e
    if r < 0.85:
        return e.upper() if random.random() < 0.3 else e.capitalize()
    return f" {e} "


# --- 1. CRM (Greek, cp1253, semicolon) ---
crm_people = random.sample(people, 900)
crm_rows = []
for p in crm_people:
    name = f"{p['lg']} {p['fg']}" if random.random() < 0.5 else f"{p['fg']} {p['lg']}"  # surname-first is common in Greek CRMs
    if random.random() < 0.15:
        name = name.upper()
    crm_rows.append({
        "Κωδικός": f"CRM-{p['pid'] + 5000}",
        "Ονοματεπώνυμο": name,
        "Email": email_variant(p["email"]) if random.random() > 0.08 else "",
        "Τηλέφωνο": phone_variant(p["mobile"]) if random.random() > 0.05 else "",
        "Πόλη": p["city"][0] if random.random() > 0.1 else p["city"][0].upper(),
        "Ημ. Εγγραφής": p["first_seen"].strftime("%d/%m/%Y"),
        "Σύνολο Αγορών €": f"{random.uniform(20, 2500):.2f}".replace(".", ","),
    })
# duplicates inside the CRM (same person entered twice by staff)
for r in random.sample(crm_rows, 35):
    d = dict(r)
    d["Κωδικός"] = f"CRM-{random.randint(9000, 9999)}"
    d["Ημ. Εγγραφής"] = ""
    crm_rows.append(d)
random.shuffle(crm_rows)
with (RAW / "crm_export.csv").open("w", newline="", encoding="cp1253") as f:
    w = csv.DictWriter(f, fieldnames=list(crm_rows[0]), delimiter=";")
    w.writeheader()
    w.writerows(crm_rows)

# --- 2. E-shop (xlsx with junk title rows) ---
eshop_people = random.sample(people, 850)
wb = Workbook()
ws = wb.active
ws.title = "Customers"
ws["A1"] = "E-SHOP ADMIN — CUSTOMER EXPORT"
ws["A1"].font = Font(bold=True, size=14)
ws["A2"] = f"Exported: 03/11/2026 09:14 by admin"
hdr = ["customer_id", "first_name", "last_name", "email", "mobile", "city", "registered_at", "orders", "newsletter"]
ws.append([])
ws.append(hdr)
for p in eshop_people:
    fn, ln = p["fl"], p["ll"]
    r = random.random()
    if r < 0.1:
        fn, ln = fn.lower(), ln.lower()
    elif r < 0.15:
        fn, ln = fn.upper(), ln.upper()
    ws.append([
        f"ES{p['pid'] + 20000}", fn + (" " if random.random() < 0.05 else ""), ln,
        email_variant(p["email"]) if random.random() > 0.03 else "N/A",
        phone_variant(p["mobile"]) if random.random() > 0.1 else "",
        p["city"][1] if random.random() > 0.15 else random.choice([p["city"][1].lower(), p["city"][1].upper(), p["city"][0]]),
        (p["first_seen"] + timedelta(days=random.randint(0, 300))).strftime(random.choice(["%Y-%m-%d %H:%M", "%d/%m/%Y"])),
        random.randint(1, 14),
        random.choice(["yes", "no", "Yes", "1", "0", ""]),
    ])
# a few junk/test rows
for t in [["TEST1", "test", "test", "test@test.com", "6900000000", "Athens", "2024-01-01 00:00", 0, "no"],
          ["ES99999", "asdf", "asdf", "asdf@asdf", "123", "", "", 0, ""]]:
    ws.append(t)
ws.append([])
ws.append(["Total customers:", len(eshop_people) + 2])
wb.save(RAW / "eshop_customers.xlsx")

# --- 3. Newsletter ---
nl_people = random.sample(people, 700)
nl_rows = []
for p in nl_people:
    e = email_variant(p["email"])
    if random.random() < 0.03:
        e = e.replace("@", "@@") if random.random() < 0.5 else e.replace(".com", ".con").replace(".gr", ".grr")
    nl_rows.append({"Email Address": e, "First Name": random.choice([p["fl"], p["fg"], p["fl"].lower(), ""]),
                    "Opt-in": random.choice(["yes", "Y", "1", "TRUE", "subscribed", "no", "unsubscribed", "0"]),
                    "Signup Date": (p["first_seen"] + timedelta(days=random.randint(0, 600))).strftime(random.choice(["%m/%d/%Y", "%Y-%m-%d"]))})
for r in random.sample(nl_rows, 40):  # double signups
    nl_rows.append(dict(r, **{"Email Address": r["Email Address"].upper()}))
random.shuffle(nl_rows)
with (RAW / "newsletter_signups.csv").open("w", newline="", encoding="utf-8") as f:
    w = csv.DictWriter(f, fieldnames=list(nl_rows[0]))
    w.writeheader()
    w.writerows(nl_rows)

# ground truth for testing the matcher (not part of the deliverable)
truth = {"crm": len(crm_rows), "eshop": len(eshop_people) + 2, "newsletter": len(nl_rows),
         "unique_people": len({p["pid"] for p in crm_people + eshop_people + nl_people})}
(RAW.parent / "output" / "ground_truth_for_validation.txt").write_text(str(truth), encoding="utf-8")
print(truth)
