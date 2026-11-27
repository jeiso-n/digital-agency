# Digital Agency — Current Report

**Last updated:** 2026-11-27  
**Status:** Operating workspace established; local Excel tracker created; sales preparation next

## Business objective

Build a zero-starting-capital digital services operation that can generate paid client work quickly and develop recurring revenue. The owner's stated monthly survival requirement is UGX 500,000–1,000,000. Income is urgently needed. Owner involvement should be limited mainly to initial setup, essential approvals, client meetings when required and handling payments.

## Agreed initial offer

- Website repair / small improvements: proposed from UGX 100,000
- One-page business website: proposed from UGX 250,000
- Standard business website: proposed from UGX 500,000
- Social media content package: proposed from UGX 150,000
- Website maintenance: proposed from UGX 100,000/month

These are test prices, not validated market rates. Confirm scope, complexity and delivery costs before quoting. Use a deposit (target 50%) for custom work and collect the balance before final handover.

## Verified environment

- Local folder: `D:\Projects\digital-agency`
- GitHub repository: `https://github.com/jeiso-n/digital-agency`
- Repository visibility: public
- Default branch: `main`
- Remote Desktop Commander device: `DESKTOP-BBLPV4L`, online during setup
- Windows PowerShell, Git and Microsoft Excel are available.
- User reports that Netlify deployment access, business email and payment method are set up. Their exact URLs, payment rails and access details have not yet been independently verified.
- A Google Sheets link was supplied, but direct Google Drive access is disabled by the workspace administrator. The workflow has therefore moved to a local Excel workbook.

## Workspace folders

`sales/`, `sales/prospects/`, `sales/proposals/`, `clients/`, `services/`, `operations/`, `finance/`, `reports/`, `templates/`, `assets/`.

## Business tracker — local Excel

- Workbook created: `operations\Agency_Business_Tracker.xlsx`
- Generator script: `operations\create_tracker.ps1`
- Sheets verified: Dashboard, Prospects, Clients, Sales, Expenses, Monthly Reports.
- Dashboard formulas and calculated columns were checked in Microsoft Excel; empty tracker currently correctly reports zero prospects.
- The workbook is intentionally excluded from Git because it will eventually contain customer and financial records. Keep the live workbook on the user's computer and do not commit it.
- The generator script is safe to track; it contains no customer records or credentials.
- The supplied Google Sheet is not being used as the source of truth unless direct access becomes available later. The local Excel workbook is the current operating tracker.

## Safety and operating rules

- Do not request or store bank passwords, PINs, OTPs, card details or recovery codes.
- Never commit API keys, passwords, client credentials, private customer data or bank statements.
- No paid subscriptions, ads, domain purchases, hosting purchases or other speculative spending without explicit owner approval and a funded customer requirement.
- Obtain owner approval before external outreach is sent, a contract is accepted, a purchase is made, or money is moved.
- Do not claim a client, payment, deployment or result exists until verified.
- Use public business contact details; do not collect unnecessary personal information.
- Record actual payments in the Sales sheet; quotations are not revenue.

## Immediate next actions

1. Finalize exact deliverables, exclusions, revision limits and turnaround times for each service.
2. Prepare a reusable quotation/proposal, customer intake brief and delivery checklist.
3. Research and qualify the first 50 relevant Ugandan prospects, prioritizing private schools and construction companies.
4. Draft personalized outreach for owner review; do not send anything without approval.
5. Confirm which payment methods the owner can receive (for example, mobile money or bank transfer); never request credentials.
6. Build a minimal agency landing page only after confirming the public-facing agency name and contact details.

## Current blockers / unknowns

- Commercial agency name and public brand identity are not finalized.
- Exact payment methods and business receiving details are not documented.
- No prospects or paying clients have been verified yet.
- No revenue has been recorded yet.
- Initial offer prices remain unvalidated test prices.

## Checkpoint policy

Update this report after meaningful operational changes. Commit verified milestones to Git. Never include secrets or sensitive financial/customer data in this repository.

## Latest verified checkpoint — 2026-11-27

- Initial workspace documentation created: `README.md`, `current report.md`, `.gitignore`.
- Standard operating folders created and tracked with `.gitkeep` placeholders.
- Initial commits created and pushed: `72b3184` and `375de33`.
- Created and verified the local Excel business tracker with six operating sheets.
- Verified dashboard and calculated-column formulas in Microsoft Excel.
- Live workbook is intentionally Git-ignored; generator script and this report are suitable for the next Git checkpoint.
