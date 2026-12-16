# Customer Data Clean-up: 3 messy systems ➜ 1 master list

**2,527 customer records from a CRM, an e-shop and a newsletter tool, merged into 1,344 unique customers, with GDPR-safe consent and a full audit trail.**

*By Giannis Malliaris · giannismalliaris1@gmail.com*

> **Open the Excel and it starts on a "Start Here" page** with the key findings and how to use each tab.

![Start Here](screenshots/start_here.png)

![Summary](screenshots/summary.png)

## The business problem
A Greek fitness-equipment retailer keeps customers in 3 places that have never been connected:

| Source | Format | What's wrong with it |
|---|---|---|
| Old CRM | `.csv`, `;` separated, **Windows-1253 Greek encoding** | Names in Greek, half written *surname-first*, some in CAPS. 7 phone formats. Duplicate entries made by staff. Greek decimal commas. |
| E-shop admin | `.xlsx` | Title rows above the header, a footer "Total" row, test accounts, mixed-case names, `N/A` emails |
| Newsletter tool | `.csv` | Emails in mixed case with typos (`@@`, `.con`), **8 different spellings of consent** (`yes`, `Y`, `1`, `TRUE`, `subscribed`, `no`, `0`, `unsubscribed`), US date format |

The owner asked: *"How many customers do we actually have, and who can we legally email?"*

## Result
| | |
|---|---|
| Records in | 2,527 |
| Unique customers | **1,344** |
| Duplicate records merged | 1,181 (46.8%) |
| Customers found in all 3 systems | 266 |
| Reachable (valid email or mobile) | 1,337 (99.5%) |
| **OK to email (opted in)** | **648 (48%)** |
| Possible duplicates sent to a human | 28 (Review Queue) |

**Key insight:** less than half the list can legally receive marketing emails. 289 customers have **unknown** consent.
Re-permission campaign idea: ask them once by SMS or at checkout. That could add up to 289 contacts to the mailable list.

## How the matching works
1. Everything is standardised first (emails lower-case + trimmed, phones → `+30 69X XXX XXXX`, Greek → Latin names by ELOT 743).
2. Two records are the same customer if they share **an email OR a mobile**. Chains are followed with *union-find*:
   CRM has phone P, the e-shop has phone P and email E, the newsletter has email E, so all 3 are one customer.
3. A **golden record** takes the best value per field (E-shop > CRM > Newsletter, because customers type e-shop data themselves) and the earliest start date.
4. **Consent rule (GDPR):** an opt-out anywhere wins. Missing consent = "Unknown" = do not email.
5. **What I deliberately did NOT do:** merge on name alone. Greece has thousands of *Maria Papadopoulou*s.
   332 customer records share a first name + surname + city with at least one other record, and almost all of them have *different* emails and phones, so they are different people.
   Only the 28 with *no conflicting contact data* go to a **Review Queue** for a human decision.

**Validation:** the data is synthetic, so I know the true answer: 1,310 real people. The pipeline found 1,344, with **0 wrong merges** (no customer contains two different people).
The 34 extra are records that share no email or phone with the person's other records, so no rule can safely link them.
The review queue surfaces the ones where a name is available. Being 2.5% conservative is the right trade-off:
a wrong merge (two people's data mixed, one person's consent applied to another) is far worse than a missed one.

![Review queue](screenshots/review_queue.png)

## Deliverable: `Customer_Master_Clean.xlsx`
| Sheet | Purpose |
|---|---|
| Summary | Before/after KPIs, all live formulas on the Master sheet |
| Master | 1,344 clean customers, one row each, Excel Table |
| Review Queue | 28 possible duplicates with a decision column for the client |
| Merge Map | Every original record → its Customer ID (full traceability) |
| Email Repairs | 29 emails auto-fixed, showing before → after |
| Cleaning Log | Every step, in order |
| Before (samples) | What the raw files looked like |

![Master](screenshots/master.png)

## Before
![Before](screenshots/before.png)

## Tools & skills
Python (pandas), handling encodings (cp1253 / UTF-8), regex, union-find record linkage, transliteration, data-quality rules, GDPR consent logic, Excel Tables, COUNTIF/SUMPRODUCT summaries

## Files
```
Customer_Master_Clean.xlsx   the deliverable
raw/                         the 3 messy input files
output/                      clean CSVs + log
scripts/make_raw_data.py     generates the synthetic input
scripts/clean_merge.py       the cleaning + matching pipeline
scripts/build_workbook.py    builds the Excel deliverable
```

> Data note: all people in this project are **synthetic**: random combinations of common Greek names and made-up emails and phone numbers.
