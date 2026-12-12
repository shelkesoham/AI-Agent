<<<<<<< HEAD
# Nova Institute AI Agent

This is a one-click Google Apps Script agent for the Nova Institute assignment. It reads `Campaign Data` and `CRM Leads` from a Google Sheet, applies the lead rules deterministically, sends campaign-level metrics to Gemini, and writes the results into the spreadsheet.

The agent never connects to Google Ads or Meta and never applies campaign changes. Every proposed change is written to `Change Log` and remains pending human review. Personal lead names, phone numbers, and email addresses are not sent to Gemini. If a reviewer correction is available, a small, redacted sample of the relevant course/message and correction is included in a later prompt as feedback context.

## Install

1. Open the provided Google Sheet (or convert a copy of the workbook to Google Sheets) and confirm the source tabs are named exactly `Campaign Data` and `CRM Leads`.
2. Open that Sheet, then choose **Extensions → Apps Script**.
3. Replace the starter contents in `Code.gs` with the contents of this folder's `Code.gs`, and save.
4. In Apps Script, open **Project Settings → Script Properties → Add script property**:
   - Property: `GEMINI_API_KEY`
   - Value: your Gemini API key
   - Optionally add `GEMINI_MODEL` if you want to override the default `gemini-3.8-flash`.
   - The script retries temporary overload/rate-limit/server errors and then tries `gemini-3.1-flash-lite`. Optionally set `GEMINI_FALLBACK_MODEL` to another model enabled for your API key.
5. Reload the spreadsheet. Choose **Nova AI Agent → Run agent now** and approve the requested Google Sheets/external request permissions.

Keep the API key in Script Properties. Do not paste it into the source file, a sheet cell, or a shared document. Gemini API free-tier access and quotas depend on Google's current account, model, and regional availability. If both models are busy or unavailable, the script reports both errors; wait briefly and run it again.

## What the run does

- Adds or refreshes `Label` and `Interest` on `CRM Leads`.
- Writes one validated action per campaign to `Bid Suggestions`.
- Adds each distinct proposal to `Change Log` with its policy classification and `Pending human approval` status. Proposals within 5% are marked eligible for auto-approval, but this agent still does not apply them.
- Writes each qualifying, completed-day alert once to `Alerts`. A day is eligible only when its date is earlier than the spreadsheet's current date.
- Writes an AI-generated WhatsApp message (validated to 1–6 non-empty lines) to `Client Update`.
- Maintains `Accuracy Review`. A reviewer can enter the correct label and, for Valid leads, interest level. Match formulas calculate reviewed accuracy. Reviewer entries are retained on later runs; a small, redacted sample of mismatches is supplied to Gemini as feedback context.

## Policy and classification notes

- Lead checks run in this order: Junk, Duplicate, Valid. Invalid/dummy mobile numbers, obvious test/gibberish names, and leads with no MBA/PGDM interest are Junk. Duplicate checks use the cleaned Indian mobile number and only consider leads that were not already Junk.
- A missing message is Cold. Hot keywords include application/payment intent, call requests, campus visits, and admission-process requests. Warm keywords include fees, placements, eligibility, scholarships, hostel, batches, and specialisations. These keyword rules are intentionally visible in `Code.gs` so they can be explained and reviewed.
- Cost per valid lead alerts use CRM Valid leads attributed to the same campaign and date. The clicks/zero-leads alert uses the platform's `Leads (platform)` field; the spend alert compares daily cost to that day's budget.
- For a campaign with no numeric bid/target setting (Maximize Conversions or Highest volume), the model can hold, recommend a budget change, or recommend a pause; it cannot invent a bid setting.
- The Brand campaign's max CPC is capped at ₹25. A model recommendation above that cap is rejected before any sheet outputs are written.
- Any budget change, pause, or bid/target change above 5% is marked as requiring human approval. Small bid/target changes are identified as eligible for auto-approval, but this sample workflow always leaves changes unapplied for review.

## Limitations

The script must be installed in the target Google Sheet and the owner must configure their own Gemini API key. I cannot install it into the linked Sheet or run its authenticated Gemini request from this workspace. Test a first run on a copy of the Sheet before relying on its outputs.
=======
# AI-Agent
>>>>>>> 24009e80f1c0486932bcec0eeed23ae5f08d070b
