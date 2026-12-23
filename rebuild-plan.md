# Awesome's Two Broken Resource Packs — Feasibility Check + Rebuild Plan
Prepared 2026-12-22 (Toronto). Chris asked whether Assistant can rebuild the missing datasets. Nothing live was changed; nobody was messaged.

## Short answer
Yes — rebuildable. The originals are not recoverable from any source checked, but every lesson title tells us what data it teaches with, several datasets already exist elsewhere on Skillzversity's own server in other course packs, and the rest can be generated as realistic synthetic data matched to each lesson. The rebuilt packs would be faithful equivalents, not Awesome's original files — students following the videos step-by-step would see different numbers on screen than the instructor (see honest limits).

## 1. Recovery check — originals NOT recoverable
Dead links (both confirmed 404 tonight):
- Excel: https://tecskills.co.uk/wp-content/uploads/2025/06/Datasets-End-to-End-Data-Analysis-Projects-with-Microsoft-Excel.zip
  Linked from lessons "Introduction" (10794) and "Project Resources" (10795), plus legacy Tutor copies (8128/8129).
- Power BI: https://tecskills.co/wp-content/uploads/2026/01/Power-BI-DAX-Internship-Resources.zip
  Linked from lesson "1.1 Introduction to Power BI DAX" (11213), plus legacy copy (9213).

Checked:
- Wayback Machine: no snapshot of the Excel ZIP (availability API empty, CDX empty). Power BI ZIP: CDX empty; availability API was temporarily offline at check time — worth one re-check, but CDX empty means no capture is indexed.
- Skillzversity server uploads: no copy of either ZIP, no file matching dataset/End-to-End/Power-BI-DAX/Internship-Resources names.
- Media library: 9 ZIP attachments total, none is either missing pack. No lesson attachment points at a local copy; the only references are the two dead external links above.
- Other course packs on the server DO contain reusable overlapping datasets (same instructor's materials, already hosted): AK Technologies Customers/Orders/Products trio (in Excel, Power BI BI, and Tableau packs), Rocry Shopping Company workbook + brief, Tunia Technologies workbook + brief, RushTech Financials brief + SQL dump, Credit Card Spending Habits in India brief, Skibs Enterprise brief. These map directly onto named lessons in both broken courses (see §2/§3) and cut the rebuild work materially — subject to opening each brief and confirming it matches the lesson before reuse.

## 2. Lesson mapping — Excel course (30 lessons, IDs 10794–10823)
Only the Introduction/Project Resources lessons carry text (the dead link). Lessons 1–28 are video-only with empty text, so data needs below are inferred from lesson titles — the video is the only place exact columns/values would be named. Lessons 26–28 (portfolio, CV, LinkedIn) need no dataset.
1. Bosh Sales Agency – Data Cleanup → messy sales table (agent, client, date, amount, status) with duplicates/blanks/mixed formats to clean.
2. Customer Contact Details – Data Cleaning → names, emails, phones, addresses with inconsistencies.
3. Friend Request Data Cleaning → social requests table (sender, receiver, date, status).
4. Dataset Reconciliation → two versions of one table with mismatches to reconcile.
5. Late Submission Analysis → student/assignment/due vs submitted dates.
6. Population – Nigerian States → state, population, region (real public figures usable).
7. Sales – Rocry Shopping Company → REUSE candidate: Rocry workbook already on server.
8. Bank Reconciliation → bank statement vs cash book with unmatched items.
9. Employee Data Adjustment – Madox Cooperation → employee table needing salary/record adjustments.
10. Mini Super Store → retail orders (product, category, qty, price, date).
11. Student Performance – School XYZ → students, subjects, scores.
12. Sales Transaction Analysis → transactions with dates, products, amounts.
13. Supplier Transaction Template → mostly template design; small sample supplier data.
14. Sales Executive Reporting → sales by rep/region/period for executive summary.
15. Kracks Consultant & Infrastructure → project/client/cost data (schema least certain — video check needed).
16. Quick Job Applicant Cleaning → applicant records with messy fields.
17. McSmith Recruiting – Candidate Selection → candidates with scores/criteria to rank.
18. UK Excel Assessment → assessment-style dataset (schema uncertain — video check needed).
19. Kace Communications – Mast Code Extraction → text/code column to extract mast codes from.
20. Credit Card Spending Habits in India → REUSE candidate: brief on server; transaction data to generate to brief (card, city, category, amount, date).
21. RushTech Financials → REUSE candidate: brief + SQL dump on server; convert to Excel tables.
22. LayKon Designs & Research Institute → project/survey data (schema uncertain — video check needed).
23. Flourish Fish Farms – Sales Automation & Dashboard → farm sales over time for dashboard.
24. Tunia Technologies Dashboard → REUSE candidate: Tunia workbook + brief on server.
25. GreenBrew Ltd Financial Analysis → income/expense time series.
Rebuild shape: one folder per project, 01–25, each with the raw dataset (.xlsx) + a one-page brief (.docx/PDF) stating the task, plus a README index. Cleaning lessons deliberately ship messy data; analysis lessons ship clean data.

## 3. Lesson mapping — Power BI DAX & Projects Internship (53 lessons, IDs 11213–11265)
DAX teaching block (1.1–7.28, 28 lessons): date functions, aggregates, IF/IFERROR/AND-OR, data cleaning + Power Query, CALCULATE (count/sum/profit/date-difference/quarters), time intelligence (MTD/QTD/YTD), data modelling. One core star-schema dataset serves the whole block: fact Orders/Sales (OrderID, OrderDate, CustomerID, ProductID, Quantity, UnitPrice, Discount, Cost/Profit) + dim Customers, dim Products, dim Calendar covering at least 2–3 years (time intelligence needs prior periods). REUSE candidate: AK Technologies trio already on server fits this shape; extend dates/profit if the briefs require.
Projects block (each needs its own dataset + brief):
- P1 Krest Recruitment (I–III) → candidates, roles, placements, dates, fees.
- P2 London Metal Exchange (I–II) → metal prices over time (generate realistic series; label synthetic).
- P3 AK Technology (I–II) → REUSE AK Technologies trio.
- P4 Presh Technology (I–II) → tech sales/orders dataset.
- P5 Sales Transaction (1–2) → transactions table.
- P6 Norlands e-Commerce (1–2) → online orders, customers, products, returns.
- P7 Sales Executive Reporting (1–2) → sales by rep/region (can share schema with Excel #14).
- P8 Shopping Analysis of Istanbul (1–3) → mall/shopping transactions (customer, category, amount, date).
- P9 RushTech Financials (1–2) → REUSE brief + SQL dump, converted.
- P10 African Population by Sub-Region (1–3) → country, sub-region, population by year (real public figures usable).
- P20 Skibs Enterprise → REUSE brief on server; dataset to brief. (Lesson already carries a YouTube link.)
- P21 Freelance Gig (4 projects) → Road Accident, Sales, Shark Tank Australia, World Data + Datasets; lesson text already tells students files are being re-uploaded. Needs 4 small datasets + briefs.
Rebuild shape: 00-DAX-Core-Dataset folder + one folder per project with data (.xlsx/.csv) + brief; README index; a DAX measures cheat-sheet PDF is a cheap, high-value extra.

## 4. Effort estimate
- Proof slice (recommended first): Power BI core DAX dataset + 2 project folders (AK Technology reuse + one generated), zipped, hosted, link repointed on a staging copy of lesson 1.1, verified as a student. ~half a day of agent work including verification screenshots.
- Full Power BI pack: ~1–2 days agent work (core model, 12 project datasets/briefs, P21's four mini-datasets).
- Full Excel pack: ~2–3 days agent work (25 project folders; 4 reuse candidates shorten it; 3 schema-uncertain lessons need video spot-checks first).
- No spend required. Synthetic data generation is scripted and repeatable; briefs written to match lesson titles/tasks.

## 5. How it goes live (only on Chris's approval)
1. Build ZIPs locally, upload to Skillzversity media library (same pattern as the 8 healthy packs).
2. Repoint the three live lesson links (10794, 10795, 11213) and legacy copies (8128, 8129, 9213) to the hosted ZIPs. Snapshot lesson content first; rollback = restore old link text.
3. Verify as a student: open each lesson, download, unzip, open every file, confirm each dataset matches its lesson title/task; screenshot proof for Chris.
4. Add a short note in each resources lesson: datasets refreshed/rebuilt, values may differ from video walkthroughs — method identical. (Exact wording for Chris's approval before posting.)

## 6. Honest limits
- Rebuilt equivalents, not Awesome's originals. Where a video shows exact totals/filters on the original data, student numbers will differ; the steps and skills taught still work. Lessons 15/18/22 (Excel) have the least certain schemas — spot-check those videos before building their data, or accept looser matching.
- "Checking answers" lesson (6.25) implies expected values from the original data — flag for Chris: either rebuild its answer key to the new data or note the difference in the lesson.
- Reuse candidates must be opened and matched to their lesson briefs before inclusion; file names matching is strong but not proof.
- If Awesome later supplies originals, swapping them in is a five-minute link/file replacement — rebuild does not block that path.

## Recommendation
Approve the proof slice first: Power BI core DAX dataset (unblocks 28 teaching lessons, the largest single win) + AK Technology project folder, verified end-to-end as a student, shown to Chris before building the remaining ~35 project folders across both packs. In parallel, one firmer deadline message to Awesome remains worthwhile — originals from him would still be the best outcome, and the rebuild is the insurance if he stays silent.
