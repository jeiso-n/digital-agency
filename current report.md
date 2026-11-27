# Digital Agency — Current Report

**Last updated:** 2026-11-27  
**Status:** Sales preparation active; local tracker populated with first 18 prospects

## Business objective

Build a zero-starting-capital digital services operation that can generate paid client work quickly and develop recurring revenue. The owner's stated monthly survival requirement is UGX 500,000–1,000,000. Income is urgently needed. Owner involvement should be limited mainly to essential approvals, client meetings when required and handling payments.

## Operating strategy

Start with a service-first digital agency. Prioritize small, clearly scoped website improvements and one-page websites for private schools and construction businesses in Kampala. Seek deposits before custom work. Do not spend money to acquire customers.

## Initial service packages

- Website repair sprint: from UGX 100,000
- One-page business website: from UGX 250,000
- Standard business website (up to five pages): from UGX 500,000
- Social media content starter (up to eight static posts): from UGX 150,000
- Website care: from UGX 100,000/month

These are test prices, not validated market rates. Quote only after confirming need, scope, complexity and delivery cost. Scope, exclusions, revision limit and timeline must be written down before acceptance. Target 50% deposit before work begins; balance before final handover. Clients pay third-party costs directly or in advance.

## Verified environment

- Local folder: `D:\Projects\digital-agency`
- GitHub repository: `https://github.com/jeiso-n/digital-agency`
- Repository visibility: public; default branch `main`
- Remote Desktop Commander device: `DESKTOP-BBLPV4L`
- Windows PowerShell, Git and Microsoft Excel are available.
- User reports Netlify access, business email and payment method are set up. Exact payment rails are not yet documented.
- Direct Google Drive access is disabled by the workspace administrator; local Excel is the operating tracker.

## Local Excel business tracker

- Workbook: `operations\Agency_Business_Tracker.xlsx`
- Sheets: Dashboard, Prospects, Clients, Sales, Expenses, Monthly Reports.
- Dashboard and calculated columns were checked in Microsoft Excel.
- **18 researched prospects have now been added to the Prospects sheet:** 10 schools and 8 construction businesses.
- Prospects include public websites, publicly listed business contact channels, location, a qualification angle, priority, status and source links in Notes.
- The qualification angle is explicitly a question to investigate, not a claim that the business's website is broken. No prospect has been contacted.
- Workbook is deliberately excluded from Git because it will contain customer and financial records.

## Sales and delivery assets created

- `services\service-packages.md` — initial package scopes, test prices, exclusions and commercial terms.
- `templates\proposal-template.md` — reusable fixed-scope proposal.
- `sales\outreach-drafts.md` — school and construction outreach drafts plus phone opening and follow-up. Drafts only; nothing has been sent.
- `operations\first-client-delivery-checklist.md` — pre-quote, start-work and handover checklist.
- `operations\create_tracker.ps1` — workbook generator.
- `operations\populate_prospects.ps1`, `operations\import_prospects.ps1`, and `operations\prospects.tsv` — temporary prospect import utilities/data; remove after import.

## Initial prospect focus

Priority candidates to qualify first:
- Namirembe Parents' School — public school contact details and parent/admissions enquiry use case.
- Kampala City Grammar School — public school contact details and local admissions/parent information use case.
- Amden Limited — Kampala construction company with public website and contact channel.
- Rigor Phased Builders Ltd — Kampala construction company with published phone/email and project quote flow.
- Other researched prospects remain in the tracker for follow-up after the first batch.

Public contact details were gathered from the organizations' published websites/search-indexed pages. Verify the current recipient and contact channel before use. Do not send bulk messages.

## Safety and operating rules

- Do not request or store bank passwords, PINs, OTPs, card details or recovery codes.
- Never commit API keys, passwords, client credentials, private customer data, or the live workbook.
- No paid subscriptions, ads, domains, hosting or speculative spending without explicit owner approval and available customer funds.
- Obtain owner approval before external outreach is sent, a contract is accepted, a purchase is made, or money is moved.
- Do not claim a client, payment, deployment, defect or result exists until verified.
- Use public business contact details and stop if a business declines further contact.
- Record actual payments in Sales; quotations are not revenue.

## Immediate next actions

1. Manually qualify the first 4–5 prospects and identify one specific, observable improvement opportunity per business.
2. Prepare a short, personalized review and fixed-scope quote for the best-fit prospect.
3. Obtain owner approval for the exact recipient and message before sending any outreach.
4. Track replies and follow-ups in Excel. Aim to secure a small paid repair/refresh first, then expand.
5. Confirm the owner's preferred receiving method only when an invoice is ready; never request payment credentials.

## Current blockers / unknowns

- Commercial agency name and public brand identity are not finalized.
- Exact payment methods are not documented.
- No prospects have been contacted and no paying clients have been verified.
- No revenue has been recorded.
- Initial offer prices remain unvalidated test prices.

## Latest verified checkpoint — 2026-11-27

- Local Excel tracker created and opened.
- Verified 18 prospects imported into the open Excel workbook (10 schools, 8 construction businesses).
- Initial service packages, proposal template, outreach drafts and delivery checklist created.
- No external messages sent and no spending incurred.
- Local Git commit `26e14b3` created for tracker generator and report; GitHub push failed at the time because the computer could not resolve `github.com`. Retry push when connectivity is available.
