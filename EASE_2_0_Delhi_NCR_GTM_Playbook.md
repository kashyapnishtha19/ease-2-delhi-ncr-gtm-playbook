# Project 1: EASE 2.0 Delhi-NCR GTM & Clinic Expansion Playbook

> **Target Role:** Founder’s Office Intern (Execution & Experiments) — Marbles Health (Gurgaon)  
> **Scope:** Ready-to-execute Go-To-Market operating kit for **Gurgaon & South Delhi**  
> **Companion CRM Workbook:** `EASE_2_0_Delhi_NCR_CRM.xlsx` *(Import directly into Google Sheets — all `COUNTIF`, `COUNTIFS`, and funnel formulas are live)*

---

## Executive Summary

Instead of a theoretical strategy deck, this operating kit contains the exact execution assets a Founder’s Office intern ships in Week 1–2 (plus bonus field collateral, product PRD, and competitive memo):
1. **Live 30-Clinic Delhi-NCR CRM** (`EASE_2_0_Delhi_NCR_CRM.xlsx` — `Clinic_Database`, `Funnel_Summary`, `30_Day_Sprint_Plan`, and `Experiment_Tracker`)
2. **Interactive GTM Command Center** (`index.html` — searchable CRM, 60s call timer, pricing/adherence unit economics simulator, and personalized WhatsApp generator)
3. **Doctor Acquisition Outreach Kit + Printable Field Collateral** (3-Touch <70-word WhatsApp sequence, 60-second tele-calling script, objection matrix, 1-page Doctor Clinical Brief, and OB-GYN Referral Card)
4. **Three Structured 30-Day Growth Micro-Experiments + Session 5–12 Mini-PRD** (Hypothesis → Execution → Primary Metric → Scale/Kill Rule + Day-10 EEG Progress Visual spec)
5. **AI-Native Speed Breakdown** (compressing ~14–17 hours of manual GTM work into ~2 hours)

---

## Part 1: Live 30-Clinic Delhi-NCR CRM (Google Sheets)

> **Google Sheets Embed / Link:** Upload `EASE_2_0_Delhi_NCR_CRM.xlsx` to Google Drive → Open with Google Sheets → Share (`Anyone with the link can view`) → Embed inside Notion + add an **Open Full Sheet** button.

### Tiering Logic (First-Principles Prioritization)

| Priority Tier | Count | Territory Split | Targeting Rule & Rationale |
| :--- | :---: | :--- | :--- |
| **Tier 1** | **10** | 5 Gurgaon, 5 South Delhi | High-volume multi-specialty hospitals, psychiatry chains, and neuro-rehab clinics — fastest path to high monthly session volume. |
| **Tier 2** | **12** | 6 Gurgaon, 6 South Delhi | Established independent psychiatrists and de-addiction clinics with strong Practo/Google presence who are open to non-invasive, drug-free adjuncts. |
| **Tier 3** | **8** | 4 Gurgaon, 4 South Delhi | Niche high-intent wedges: OB-GYN / women’s clinics (pregnancy & postpartum anxiety) and geriatric care clinics (SSRI-intolerant seniors). |
| **Total** | **30** | **15 Gurgaon, 15 South Delhi** | **100% real clinics staged as `Not Contacted` for Day-1 execution.** |

### Automated Summary Metrics (`Funnel_Summary` Tab)

| Formula Purpose | Exact Google Sheets / Excel Formula | Live Output |
| :--- | :--- | :---: |
| Count clinics per Tier | `=COUNTIF(Clinic_Database!E2:E31, "Tier 1")` | **10** (Tier 2: 12, Tier 3: 8) |
| Count by City AND Tier | `=COUNTIFS(Clinic_Database!C2:C31, "Gurgaon", Clinic_Database!E2:E31, "Tier 1")` | **5** (South Delhi Tier 1: 5) |
| Count by Specialty | `=COUNTIF(Clinic_Database!D2:D31, "Psychiatry")` | **17** (OB-GYNE: 4, Geriatric: 4, Neurology: 3, De-addiction: 2) |
| Projected 30-Day Funnel | `=30*0.25` replies → `30%` demo-to-pilot → `=Clinics * 15 patients * 20 sessions` | **7.5 replies → 2.25 clinics → 675 sessions/mo** *(600 conservative @ 2 clinics)* |

---

## Part 2: Doctor Acquisition Outreach Kit

### 1. The 3-Touch WhatsApp Sequence (For Independent Psychiatrists)

*Every message is kept strictly under 70 words so doctors can read it between OPD slots.*

> **Touch 1 (Day 1 — Clinical Proof Hook, Zero Hard Sell | 61 words)**  
> Hi Dr. [Last Name], I’m reaching out from Marbles Health (Gurgaon). We’ve built EASE 2.0, India’s first clinically licensed portable tDCS + EEG system—now across 100+ psychiatrists and 26,000+ sessions. Saw your work in [OCD / Depression / Geriatric care] in [Area]. Would you be open to seeing a 1-page case study on how Dr. Vishal Chhabra used it for severe OCD?

> **Touch 2 (Day 3 — The Drug-Free / At-Home Wedge | 54 words)**  
> Quick follow-up, Dr. [Last Name]—sharing the short clinical snapshot on drug-free anxiety relief in early pregnancy and geriatric patients (where SSRIs/benzos are tough to tolerate). EASE 2.0 also lets you supervise 20-minute at-home sessions with pre/post frontal EEG tracking. Happy to drop by your clinic for a 10-min live demo this Thursday/Friday?

> **Touch 3 (Day 6 — Low-Friction Breakup | 43 words)**  
> Hi Dr. [Last Name], don't want to crowd your inbox. If neuromodulation isn't a priority this quarter, totally understand—just reply "later" and I’ll check back in 3 months. Otherwise, happy to send a demo unit over whenever your team has 10 minutes.

*(Note for Interview Prep: The JD PDF mentions 75+ hospitals/clinics and 15,000+ sessions, while updated Marbles Health clinical/growth numbers reference 100+ psychiatrists and 26,000+ sessions. Confirm the latest approved baseline metric with the founders on Day 1 before launching Touch 1.)*

---

### 2. The 60-Second Tele-Calling Script (Front Desk → Doctor)

* **Gatekeeper (Receptionist — 15 sec):**  
  *"Hi, calling from Marbles Health in Gurgaon. We partner with psychiatrists across Delhi-NCR on a licensed non-invasive brain health device. Could you let me know the best 5-minute window to share a clinical brief with Dr. [Name], or should I send it on the clinic WhatsApp?"*

* **Doctor Hook (30 sec):**  
  *"Dr. [Name], I know you have patients waiting—I’ll take 30 seconds. We’re Marbles Health; our portable tDCS + EEG device EASE 2.0 has completed 26,000+ sessions across 100+ doctors, showing 63.8% symptom reduction in depression and strong results in drug-sensitive cases like pregnancy and elderly patients. We’re expanding clinician-supervised at-home care in [Gurgaon/South Delhi]."*

* **The Ask (15 sec):**  
  *"Can I send our 1-page clinical summary on WhatsApp and stop by for a quick 10-minute demo between your OPD slots next Tuesday?"*

---

### 3. Objection-Handling Matrix

| Doctor Objection | Real Root Concern | Crisp Response |
| :--- | :--- | :--- |
| **"My patients are already on SSRIs."** | Sees EASE as a replacement, not an adjunct | Position **Drug–Device Synergy**: EASE 2.0 works alongside meds for treatment-resistant cases—and gives a safe option for drug-averse, pregnant, or geriatric patients. |
| **"20 sessions is too much friction for patients."** | Worried about clinic visits & drop-off | Highlight **Clinician-Supervised At-Home Care**: patients do 20-min sessions at home while the doctor tracks adherence and pre/post EEG reports on the dashboard. |
| **"Is this actually clinically backed?"** | Skeptical of consumer wellness gadgets | Lead with hard proof: **clinically licensed**, **26,000+ sessions**, **AIIMS Delhi RCT** (post-stroke recovery), and peer-reviewed case studies. |
| **"Send me a brochure / I'm busy."** | Polite brush-off | Don't dump a 20-page PDF. Send a **1-page case study** tailored to their specialty and lock a specific **2-day follow-up window**. |

---

## Part 3: Three 30-Day Micro-Experiments

| Dimension | Experiment 1: The "Niche Wedge" WhatsApp A/B Test *(Doctor Acquisition)* | Experiment 2: The "Session 5–12" At-Home Adherence Loop *(Patient Retention)* | Experiment 3: OB-GYN & Geriatric Co-Referral Pilot *(New Channel)* |
| :--- | :--- | :--- | :--- |
| **Hypothesis** | Leading WhatsApp outreach with a specific clinical wedge (e.g., drug-free anxiety in pregnancy or severe OCD) will generate **2x higher reply rates** than a generic "portable neuromodulation device" pitch. | Patients on a 20-session at-home protocol drop off around Sessions 5–8 before feeling full symptom relief. Adding automated Day 3, Day 7, and Day 12 WhatsApp check-ins + a mid-point EEG progress visual will lift 20-session completion by **15–20%**. | Psychiatrists are crowded with pharma reps, whereas OB-GYNs (postpartum depression—75% remission in Marbles data) and geriatricians have zero non-drug mental health partners—making them faster to convert as referral partners. |
| **Execution** | Split **40** Gurgaon/South Delhi psychiatrists into Group A (20 generic pitch) vs. Group B (20 niche case-study pitch). Track replies over **7 days**. | Run on a cohort of **30** new at-home patients (15 control, 15 with structured WhatsApp nudges + Day-10 clinician progress snapshot). | Outreach to **15** OB-GYN/women’s clinics in Gurgaon with a 1-page *"Drug-Free Postpartum & Pregnancy Anxiety"* referral card linking directly to a Marbles-partnered psychiatrist. |
| **Primary Metric** | Positive reply rate (%) and Demo-Booked rate (%). | % of patients completing **≥15 of 20 sessions**. | Number of clinics agreeing to display/share referral cards + patient leads in **30 days**. |
| **Scale / Kill Rule** | **Scale** if Group B beats Group A by **≥1.5x** (lock niche segmentation into city playbook). **Kill/Pivot** if both <10% (switch first-touch channel to in-person clinic drop-ins with a 1-page printed clinical brief). | **Scale** across all metro at-home patients if completion rises **≥12%**. **Diagnose** otherwise: interview drop-offs to test if friction is hardware setup vs. scheduling. | **Scale** into a dedicated OB-GYN referral playbook for Tier-1 metros if **≥3 clinics generate ≥10 qualified inquiries** in 30 days. |

---

## Part 4: The "AI-Native Speed" Breakdown

| Task | Traditional Manual Time | My AI-Native Workflow | Actual Time Taken |
| :--- | :---: | :--- | :---: |
| Mapping & tiering 30 Delhi-NCR clinics | 6–8 hours | Google Maps / Practo extraction + AI-assisted specialty tagging & tiering | **~45 mins** |
| Personalizing clinical outreach angles | 4 hours | Mapped EASE 2.0 clinical outcomes to each doctor's specialty using structured prompts | **~25 mins** |
| Drafting scripts, objections & 3 experiments | 4–5 hours | Rapid first-principles iteration + manual editing for human tone | **~40 mins** |
| **Total** | **~2 Workdays (14–17 hrs)** | **Structured AI + Operator Review** | **~2 Hours** |
