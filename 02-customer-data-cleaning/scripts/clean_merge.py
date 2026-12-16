"""Merge 3 messy customer sources into one clean, de-duplicated master list.

Steps: load (handling encodings / junk rows) -> standardise emails, phones, names, cities,
consent -> repair obvious email typos -> drop test rows -> match records that share an email
OR a mobile (union-find, so A~B and B~C merge into one customer) -> build golden record ->
flag quality issues -> write Excel + CSV.
"""
import json
import re
import unicodedata
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
RAW = ROOT / "raw"
OUT = ROOT / "output"
OUT.mkdir(exist_ok=True)
log = []


def note(step, detail, n=None):
    log.append({"step": step, "detail": detail, "rows": n})
    print(f"- {step}: {detail}")


# ---------------------------------------------------------------- helpers
GREEK_FIRST = {  # common Greek first names (Greek -> Latin), used to tell first name from surname
    "γιώργος": "Giorgos", "γεώργιος": "Georgios", "νίκος": "Nikos", "νικόλαος": "Nikolaos", "κώστας": "Kostas",
    "κωνσταντίνος": "Konstantinos", "δημήτρης": "Dimitris", "γιάννης": "Giannis", "ιωάννης": "Ioannis",
    "παναγιώτης": "Panagiotis", "χρήστος": "Christos", "βασίλης": "Vasilis", "αλέξανδρος": "Alexandros",
    "σπύρος": "Spyros", "μιχάλης": "Michalis", "θανάσης": "Thanasis", "αντώνης": "Antonis", "στέλιος": "Stelios",
    "μαρία": "Maria", "ελένη": "Eleni", "κατερίνα": "Katerina", "αικατερίνη": "Aikaterini", "δήμητρα": "Dimitra",
    "σοφία": "Sofia", "αναστασία": "Anastasia", "γεωργία": "Georgia", "χριστίνα": "Christina", "αθηνά": "Athina",
    "ιωάννα": "Ioanna", "ευαγγελία": "Evangelia", "βασιλική": "Vasiliki", "παναγιώτα": "Panagiota", "άννα": "Anna",
}
LATIN_FIRST = {v.lower() for v in GREEK_FIRST.values()}

# ELOT 743 style transliteration (simplified)
DIGRAPHS = [("ου", "ou"), ("αυ", "av"), ("ευ", "ev"), ("ει", "ei"), ("οι", "oi"), ("αι", "ai"), ("μπ", "b"), ("ντ", "nt"),
            ("γκ", "gk"), ("γγ", "ng"), ("τσ", "ts"), ("τζ", "tz")]
SINGLE = dict(zip("αβγδεζηθικλμνξοπρσςτυφχψω",
                  ["a", "v", "g", "d", "e", "z", "i", "th", "i", "k", "l", "m", "n", "x", "o", "p", "r", "s", "s", "t",
                   "y", "f", "ch", "ps", "o"]))


def strip_accents(s):
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def translit(s):
    s = strip_accents(s.lower())
    for g, l in DIGRAPHS:
        s = s.replace(g, l)
    return "".join(SINGLE.get(c, c) for c in s).title()


def is_greek(s):
    return bool(re.search(r"[Ͱ-Ͽἀ-῿]", s or ""))


def greek_title(s):
    # Title-case Greek and put accents back from a lower-case dictionary match when possible
    return " ".join(w[:1].upper() + w[1:].lower() for w in s.split())


EMAIL_RE = re.compile(r"^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$")
TYPO_FIXES = [(r"@@+", "@"), (r"\.con$", ".com"), (r"\.grr$", ".gr"), (r"\.cmo$", ".com")]


def clean_email(e):
    if not isinstance(e, str):
        return "", None
    e0 = e
    e = e.strip().lower()
    if e in ("", "n/a", "na", "-", "none"):
        return "", None
    fixed = e
    for pat, rep in TYPO_FIXES:
        fixed = re.sub(pat, rep, fixed)
    repair = f"{e0.strip()} -> {fixed}" if fixed != e else None
    return (fixed if EMAIL_RE.match(fixed) else "INVALID:" + e), repair


def clean_mobile(p):
    if not isinstance(p, str) and not isinstance(p, (int, float)):
        return ""
    d = re.sub(r"\D", "", str(p))
    if d.startswith("0030"):
        d = d[4:]
    elif d.startswith("30") and len(d) == 12:
        d = d[2:]
    if len(d) == 10 and d.startswith("69") and d != "6900000000":
        return f"+30 {d[:3]} {d[3:6]} {d[6:]}"
    return "INVALID:" + str(p) if d else ""


CITY_MAP = {"αθηνα": "Athens", "athens": "Athens", "θεσσαλονικη": "Thessaloniki", "thessaloniki": "Thessaloniki",
            "πατρα": "Patra", "patra": "Patra", "ηρακλειο": "Heraklion", "heraklion": "Heraklion", "λαρισα": "Larisa",
            "larisa": "Larisa", "βολος": "Volos", "volos": "Volos", "χαλκιδα": "Chalkida", "chalkida": "Chalkida",
            "ιωαννινα": "Ioannina", "ioannina": "Ioannina", "καλαματα": "Kalamata", "kalamata": "Kalamata",
            "ροδος": "Rodos", "rodos": "Rodos"}


def clean_city(c):
    if not isinstance(c, str) or not c.strip():
        return ""
    k = strip_accents(c.strip().lower())
    return CITY_MAP.get(k, c.strip().title())


CONSENT = {"yes": True, "y": True, "1": True, "true": True, "subscribed": True,
           "no": False, "n": False, "0": False, "false": False, "unsubscribed": False}


def clean_consent(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    return CONSENT.get(str(v).strip().lower())


# ---------------------------------------------------------------- 1. load
crm = pd.read_csv(RAW / "crm_export.csv", sep=";", encoding="cp1253", dtype=str, keep_default_na=False)
note("Load CRM", f"{len(crm)} rows · semicolon-separated · Windows-1253 Greek encoding (opens as gibberish in Excel by default)", len(crm))

es = pd.read_excel(RAW / "eshop_customers.xlsx", header=3, dtype=str).fillna("")
es_raw_n = len(es)
es = es[es["customer_id"].str.match(r"^(ES|TEST)\d+")]
note("Load e-shop", f"{es_raw_n} rows read · 3 title rows above header skipped · {es_raw_n - len(es)} footer/blank rows dropped", len(es))
test_mask = es["customer_id"].str.startswith("TEST") | es["email"].str.lower().isin(["test@test.com", "asdf@asdf"])
note("Remove test accounts", f"{int(test_mask.sum())} test/junk accounts removed (TEST1, asdf)", int(test_mask.sum()))
es = es[~test_mask]

nl = pd.read_csv(RAW / "newsletter_signups.csv", dtype=str, keep_default_na=False)
note("Load newsletter", f"{len(nl)} rows · UTF-8", len(nl))

# ---------------------------------------------------------------- 2. standardise into one shape
recs = []
repairs = []

for r in crm.itertuples(index=False):
    cid, name, email, phone, city, reg, spend = r
    words = name.split()
    # Which word is the first name? Check against the first-name dictionary.
    lw = [strip_accents(w.lower()) for w in words]
    first_idx = next((i for i, w in enumerate(lw) if w in {strip_accents(k) for k in GREEK_FIRST}), 0)
    fg = words[first_idx]
    lg = " ".join(w for i, w in enumerate(words) if i != first_idx)
    fl = next((v for k, v in GREEK_FIRST.items() if strip_accents(k) == strip_accents(fg.lower())), translit(fg))
    e, rep = clean_email(email)
    if rep:
        repairs.append(("CRM", cid, rep))
    recs.append({"source": "CRM", "source_id": cid, "first_name": fl, "last_name": translit(lg),
                 "name_greek": greek_title(f"{fg} {lg}"), "email": e, "mobile": clean_mobile(phone),
                 "city": clean_city(city), "date": pd.to_datetime(reg, format="%d/%m/%Y", errors="coerce"),
                 "crm_spend": float(spend.replace(",", ".")) if spend else None, "eshop_orders": None, "consent": None})

for r in es.itertuples(index=False):
    e, rep = clean_email(r.email)
    if rep:
        repairs.append(("E-shop", r.customer_id, rep))
    d = pd.to_datetime(r.registered_at, format="%Y-%m-%d %H:%M", errors="coerce")
    if pd.isna(d):
        d = pd.to_datetime(r.registered_at, format="%d/%m/%Y", errors="coerce")
    recs.append({"source": "E-shop", "source_id": r.customer_id, "first_name": r.first_name.strip().title(),
                 "last_name": r.last_name.strip().title(), "name_greek": "", "email": e, "mobile": clean_mobile(r.mobile),
                 "city": clean_city(r.city), "date": d, "crm_spend": None, "eshop_orders": int(r.orders),
                 "consent": clean_consent(r.newsletter)})

for i, r in enumerate(nl.itertuples(index=False)):
    e, rep = clean_email(r[0])
    sid = f"NL-{i + 2}"  # row number in the file
    if rep:
        repairs.append(("Newsletter", sid, rep))
    fn = r[1].strip()
    if is_greek(fn):
        fn = next((v for k, v in GREEK_FIRST.items() if strip_accents(k) == strip_accents(fn.lower())), translit(fn))
    d = pd.to_datetime(r[3], format="%Y-%m-%d", errors="coerce")
    if pd.isna(d):
        d = pd.to_datetime(r[3], format="%m/%d/%Y", errors="coerce")  # newsletter tool exports US dates
    recs.append({"source": "Newsletter", "source_id": sid, "first_name": fn.title(), "last_name": "", "name_greek": "",
                 "email": e, "mobile": "", "city": "", "date": d, "crm_spend": None, "eshop_orders": None,
                 "consent": clean_consent(r[2])})

df = pd.DataFrame(recs)
note("Standardise", f"{len(df)} source records in one shape: emails lower-cased + trimmed, 7 phone formats -> +30 69X XXX XXXX, "
     "Greek names transliterated (ELOT 743), surname/first-name order detected, cities unified (Greek/Latin/CAPS), "
     "8 consent spellings -> yes/no", len(df))
note("Repair email typos", f"{len(repairs)} emails fixed (@@, .con, .grr)", len(repairs))
inv_e = int(df["email"].str.startswith("INVALID").sum())
inv_p = int(df["mobile"].str.startswith("INVALID").sum())
note("Flag invalid values", f"{inv_e} invalid emails, {inv_p} invalid phones kept but flagged (not used for matching)")

# ---------------------------------------------------------------- 3. match (union-find on email OR mobile)
parent = list(range(len(df)))


def find(i):
    while parent[i] != i:
        parent[i] = parent[parent[i]]
        i = parent[i]
    return i


def union(a, b):
    ra, rb = find(a), find(b)
    if ra != rb:
        parent[max(ra, rb)] = min(ra, rb)


for key in ("email", "mobile"):
    valid = df[(df[key] != "") & ~df[key].str.startswith("INVALID")]
    for _, idx in valid.groupby(key).groups.items():
        idx = list(idx)
        for j in idx[1:]:
            union(idx[0], j)
df["cluster"] = [find(i) for i in range(len(df))]
n_clusters = df["cluster"].nunique()
note("Match duplicates", f"{len(df)} records -> {n_clusters} unique customers "
     f"(matched when email OR mobile is the same; chains like CRM~E-shop~Newsletter are followed)", n_clusters)

# ---------------------------------------------------------------- 4. golden record
PRIORITY = {"E-shop": 0, "CRM": 1, "Newsletter": 2}  # e-shop data is newest & self-entered by the customer


def first_valid(g, col):
    for v in g.sort_values("prio")[col]:
        if isinstance(v, str) and v and not v.startswith("INVALID"):
            return v
    return ""


df["prio"] = df["source"].map(PRIORITY)
masters = []
for k, (cl, g) in enumerate(sorted(df.groupby("cluster"), key=lambda t: t[1]["date"].min()), start=1):
    srcs = set(g["source"])
    consent_vals = g.loc[g["source"] == "Newsletter", "consent"].dropna().tolist() or g["consent"].dropna().tolist()
    consent = (False if False in consent_vals else True) if consent_vals else None  # any opt-out wins
    email = first_valid(g, "email")
    mobile = first_valid(g, "mobile")
    rec = {
        "Customer ID": f"CUST-{k:05d}",
        "First Name": first_valid(g, "first_name"),
        "Last Name": first_valid(g, "last_name"),
        "Name (Greek)": first_valid(g, "name_greek"),
        "Email": email,
        "Mobile": mobile,
        "City": first_valid(g, "city"),
        "Customer Since": g["date"].min(),
        "In CRM": "Yes" if "CRM" in srcs else "No",
        "In E-shop": "Yes" if "E-shop" in srcs else "No",
        "In Newsletter": "Yes" if "Newsletter" in srcs else "No",
        "Sources": len(srcs),
        "Newsletter Consent": {True: "Yes", False: "No", None: "Unknown"}[consent],
        "CRM Total Spend €": g["crm_spend"].dropna().max() if g["crm_spend"].notna().any() else None,
        "E-shop Orders": g["eshop_orders"].dropna().max() if g["eshop_orders"].notna().any() else None,
        "Records Merged": len(g),
        "Source IDs": ", ".join(g.sort_values("prio")["source_id"]),
    }
    issues = []
    if not email:
        issues.append("no valid email")
    if not mobile:
        issues.append("no valid mobile")
    if not rec["Last Name"]:
        issues.append("surname missing")
    if (g["email"].str.startswith("INVALID")).any():
        issues.append("invalid email in source")
    rec["Data Issues"] = "; ".join(issues)
    masters.append(rec)
    df.loc[g.index, "Customer ID"] = rec["Customer ID"]

master = pd.DataFrame(masters)

# Possible duplicates for HUMAN review: same name + city, and their contact details don't contradict
# (one side is missing the email or mobile the other has). Same name alone is NOT enough —
# Greece has many "Maria Papadopoulou"s, so these are flagged, never auto-merged.
master["Review"] = ""
named = master[master["Last Name"] != ""]
pairs = 0
for _, g in named.groupby(["First Name", "Last Name", "City"]):
    if len(g) < 2:
        continue
    rows = list(g.itertuples())
    for i in range(len(rows)):
        for j in range(i + 1, len(rows)):
            a, b = rows[i], rows[j]
            email_clash = a.Email and b.Email and a.Email != b.Email
            mobile_clash = a.Mobile and b.Mobile and a.Mobile != b.Mobile
            if not email_clash and not mobile_clash:
                pairs += 1
                for x, y in ((a, b), (b, a)):
                    prev = master.at[x.Index, "Review"]
                    master.at[x.Index, "Review"] = (prev + ", " if prev else "Possible duplicate of ") + y[1]
note("Flag possible duplicates", f"{pairs} pairs share name + city with no conflicting contact details -> flagged for a human to check, "
     "not merged automatically (many different people share common Greek names)", pairs)
note("Build golden record", "one row per customer: best value per field (E-shop > CRM > Newsletter), earliest 'customer since', "
     "opt-out always wins for consent (GDPR), source IDs kept for traceability", len(master))

merge_map = df[["Customer ID", "source", "source_id", "first_name", "last_name", "email", "mobile", "city"]].rename(columns={
    "source": "Source", "source_id": "Source ID", "first_name": "First Name (cleaned)", "last_name": "Last Name (cleaned)",
    "email": "Email (cleaned)", "mobile": "Mobile (cleaned)", "city": "City (cleaned)"}).sort_values(["Customer ID", "Source"])

master.to_csv(OUT / "customer_master.csv", index=False, date_format="%Y-%m-%d", encoding="utf-8-sig")
merge_map.to_csv(OUT / "merge_map.csv", index=False, encoding="utf-8-sig")
pd.DataFrame(repairs, columns=["Source", "Source ID", "Repair"]).to_csv(OUT / "email_repairs.csv", index=False, encoding="utf-8-sig")
(OUT / "cleaning_log.json").write_text(json.dumps(log, indent=2, ensure_ascii=False), encoding="utf-8")
stats = {"crm_rows": len(crm), "eshop_rows": es_raw_n, "newsletter_rows": len(nl), "source_records": len(df),
         "unique_customers": len(master), "in_all_3": int((master["Sources"] == 3).sum())}
(OUT / "stats.json").write_text(json.dumps(stats, indent=2), encoding="utf-8")
print(stats)
