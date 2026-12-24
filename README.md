# Retail Loyalty Data Privacy & Sharing Assessment (Excel)

> **Privacy note:** Prism is a simulated UK retailer used in a bootcamp project, and I am allowed to share the training dataset. I have still left the raw member records and the pseudonymisation key out of this repo, keeping only the final suppressed summary, screenshots, slides, and method. The whole point of this project was not sharing member-level data unnecessarily, so I wanted the repo to follow the same rule.

## What this project is about

During Week 3 of the Data Analytics Skills Bootcamp at **iO Sphere** (November 2026), our team of four (**Prism Guardians**) was given a real-world-style brief:

*A simulated UK online retailer (**Prism**) wants to share its **Prism+** loyalty dataset with an external marketing partner for a joint campaign. Can we share it, and if so, in what form?*

I took the role of **Data Lead**. I handled the Excel data cleaning, re-identification checks, aggregate suppression, and pseudonymised prototype (building, checking, taking the screenshots, and writing up the build log), then presented the data evidence section to our simulated Data Protection Officer (DPO).

* **Tools:** Microsoft Excel (`XLOOKUP`, `COUNTIFS`, `COUNTIF`, `YEAR`, `TEXT`, `DEC2HEX`, `IF`, PivotTables)
* **Frameworks:** UK GDPR, PECR, and ICO guidance on consent, anonymisation, and data sharing
* **Team:** 4 people (Team Owner, Law Lead, **Data Lead**, Voice & Timekeeper)

---

## Our answer to the DPO

**Do not share the customer-level file.**

We recommended sharing **only a suppressed regional summary** (member count, average transactions, and average revenue grouped by UK region and loyalty tier), and only after checking that hidden figures cannot be worked out from the remaining numbers, agreeing a clear retention deadline (deletion within 30 days after the campaign ends), and sending the file securely rather than by email attachment.

Direct marketing emails or texts to members are a separate issue: the existing sign-up box was pre-ticked and did not name the partner, so it cannot be used as valid permission.

---

## 1. Checking and cleaning the data

We started with `prism_plus_members.csv`: **3,757 rows** and **12 columns**.

First, I ran basic quality checks:

* **Duplicate user IDs:** 0
* **`opt_in_status`:** 3,757 `TRUE`, 0 `FALSE` (100% opted in—which made us check *how* that consent was actually collected)
* **`status`:** 100% `TRUE`

Then I mapped each city to a UK region using `city_region_lookup.csv` via `XLOOKUP` (checking there were no `#N/A` errors or unmapped values), labelled `City - Other` as `Unknown`, and logged every exclusion:

| Reason excluded | Rows removed | Why |
| :--- | :---: | :--- |
| Outside the UK | 26 | Ashburn, Dublin, and Frankfurt sit outside the UK campaign scope |
| No purchases | 3 | Missing transaction count and blank purchase dates |
| Tier mismatch | 2 | Loyalty tier did not match purchase rules (`1` Bronze, `2` Silver, `3` Gold, `4+` Platinum) |
| **Total excluded** | **31** |  |

That left **3,726 clean UK member records** (all from registration years `2022` and `2023`), pasted as values before building the final outputs.

---

## 2. How easy is it to spot someone? (Re-identification test)

Taking names out of a file does not make it anonymous. Even with no names, someone who knows a member's city, loyalty tier, and sign-up month could still pick them out of a crowd.

To measure that risk before cleaning, I used `COUNTIFS` across the **3,757 starting records** to count how many people sat alone in their group (singletons) or in a small group of under 10:

| Fields combined | People alone in their group | People in a group under 10 |
| :--- | :---: | :---: |
| **Lab 1:** `city` + `tier` + `registration month` | **537** | **1,626** |
| **Lab 2:** `region` + `tier` + `registration year` | **12** | **178** |
| **Change** | **Down 97.8%** | **Down 89.1%** |

Switching from city and month to region and year made a big difference, but **12 people were still completely alone** (for example, the only Platinum member in Wales, or the only Gold member in the East of England). That proved we could not call the cleaned member-level file anonymous.

![Privacy lab formulas and group counts](screenshots/01_privacy_lab_formula_count.png)

---

## 3. What I built in Excel

We built two versions so the DPO could see the trade-off clearly:

### Output A – Candidate to share (Suppressed aggregate)

* A PivotTable grouping the **3,726 clean records** by `region` and `tier` (`Bronze`, `Silver`, `Gold`, `Platinum`).
* Only 3 metrics included: **member count**, **average transactions**, and **average revenue**.
* **Grand Totals and Subtotals turned OFF** so nobody can work out a hidden cell by subtracting visible rows from a total.
* Any group with **fewer than 10 members** was suppressed, along with both averages for that group so small-group spending cannot be guessed.
* In total, **20 out of 50 region–tier groups** were suppressed.

| Before suppression | After suppression |
| :---: | :---: |
| ![Aggregate table before suppression](screenshots/07_before_suppression.png) | ![Aggregate table after suppression](screenshots/08_after_suppression.png) |

### Output B — Internal prototype only (Pseudonymised member file)

* Replaced `user_crm_id` with random 10-character hex tokens (`P-XXXXXXXXXX`), immediately pasted as values, and checked with `COUNTIF` to confirm every token was unique.
* Separated the `user_crm_id` to `token` key into a password-encrypted file kept strictly inside Prism (**not uploaded here**).
* Dropped raw IDs, exact purchase counts, exact revenue, exact dates, and gender—keeping only generalised fields (`token`, `region`, `prism_plus_tier`, `tier_order`, `registration_year`, `orders_band`, and `spend_band`).
* **Why we still said no to sharing Output B:** As long as the linking key exists anywhere, this file still counts as **personal data** under UK GDPR.

---

## 4. Key Excel formulas used

| Step | Formula | What it does |
| :--- | :--- | :--- |
| Registration month | `=TEXT(D2,"yyyy-mm")` | Standardises sign-up dates for Lab 1 |
| Registration year | `=YEAR(D2)` | Generalises sign-up dates for Lab 2 and banding |
| Map city to UK region | `=XLOOKUP(B2,Lookup!A:A,Lookup!B:B,"UNMAPPED")` | Flags any city missing from the lookup list |
| Lab 1 group size | `=COUNTIFS($B$2:$B$3758,B2,$L$2:$L$3758,L2,$M$2:$M$3758,M2)` | Counts people sharing city, tier, and month |
| Lab 2 group size | `=COUNTIFS($O$2:$O$3758,O2,$L$2:$L$3758,L2,$P$2:$P$3758,P2)` | Counts people sharing region, tier, and year |
| Count singletons / small groups | `=COUNTIF(Q2:Q3758,1)` / `=COUNTIF(Q2:Q3758,"<10")` | Measures how many rows are exposed |
| Suppress small counts | `=IF(C2<10,"<10",C2)` | Hides counts under 10 in the display table |
| Suppress matching averages | `=IF(C2<10,"suppressed",D2)` | Calculated from numeric staging counts before display formatting |
| Create random token | `="P-"&DEC2HEX(RANDBETWEEN(0,549755813887),10)` | Generates a 10-character hex code (frozen via Paste Values) |
| Check tokens are unique | `=COUNTIF($T$2:$T$3727,T2)` | Confirms every token appears only once |

*(Note: `549755813887` is Excel's maximum value for `DEC2HEX`, giving a 10-character range without `#NUM!` errors. In a live production system, tokens would be generated cryptographically rather than with `RANDBETWEEN`.)*

---

## 5. Key privacy & legal takeaways

* **The sign-up box was not valid consent:** Every row showed `opt_in_status = TRUE`, but the box was pre-ticked and never named the external partner. Under UK GDPR, consent must be freely given, specific, informed, and an unambiguous positive action.
* **This is a secondary use:** Members signed up for Prism+ benefits, not to have purchase details shared with an unnamed partner.
* **Direct marketing needs separate permission (PECR):** Sharing details for third-party email or SMS marketing requires fresh, specific opt-in naming the partner.
* **Safe delivery and limits still matter:** Even for a suppressed aggregate, we recommended a written Data Sharing Agreement (one campaign only, no onward sharing, delete within 30 days), restricted access, encryption, and no ordinary email attachments.

---

## 6. Files in this repo

* `deliverables/dpo-presentation-slides.pdf` — Our 5-slide final presentation to the DPO (answer first, conditions, evidence, top risks, and sources).
* `outputs/region_tier_aggregate_suppressed.csv` — Final Output A table (counts under 10 and matching averages suppressed; no totals).
* `screenshots/` — Step-by-step Excel checks (formula count, no duplicates, unknown city, outside UK, total UK members, tier mismatch, and before/after suppression).

**Left out on purpose:** Raw `prism_plus_members.csv`, member-level working tabs, the `user_crm_id` token key (`prism_plus_tokens.xlsx`), and proprietary bootcamp lesson packs.

---

## Context & caveats

* All figures come from simulated training data. Using `< 10` as a suppression threshold is a practical project control, not a universal legal guarantee; real data would need formal reconstruction checks and DPO sign-off before release.
* I am building this repo as part of my data analytics learning portfolio, so feedback or spotted mistakes are always welcome.
