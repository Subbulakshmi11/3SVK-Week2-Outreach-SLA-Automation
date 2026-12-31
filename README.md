# 3SVK-Week2-Outreach-SLA-Automation


# 3SVK Week 2 – Automated Outreach and SLA Escalation Engine

## Project Overview
This project automates B2B outreach management using Google Sheets and Google Apps Script. It supports outreach queue creation, template-based messages, dry-run dispatch, partner reply tracking and SLA escalation.

## Technologies Used
- Google Sheets
- Google Apps Script
- JavaScript
- Webhook integration

## Main Features
1. **Outreach Queue:** Creates outreach records from validated leads.
2. **Email Templates:** Uses organization-specific templates for Workflow Audit, Workshop Sponsor and Partner Referral.
3. **Dry-Run Dispatch:** Simulates outreach without sending real emails.
4. **Duplicate Prevention:** Uses idempotency keys to prevent duplicate queue records.
5. **Webhook Reply Tracking:** Updates lead status and response timestamp when a partner reply is received.
6. **SLA Escalation:** Checks for leads without responses after 48 hours.
7. **Workflow Logs:** Records setup, dispatch, webhook and SLA execution details.

## Google Sheets Structure
- Outreach_Queue
- Escalations
- Workflow_Audit
- Workshop_Sponsor
- Partner_Referral
- Week2_Logs

The project also uses the existing Clean_Leads sheet from Week 1.

## Testing Results
- 5 outreach records created successfully.
- 5 outreach records processed in dry-run mode.
- Duplicate prevention implemented using idempotency keys.
- Partner reply successfully tested using the local webhook function.
- SLA check executed successfully.
- No real emails were sent.

## Safety and Limitations
The project uses dry-run mode. Real email dispatch is disabled. The webhook reply handler passed a local test; public web-app deployment has not yet been verified. The SLA workflow checks the 48-hour threshold, but a real 48-hour waiting period was not part of the initial test.

## Outcome
Successfully implemented and tested the main Week 2 outreach automation workflow using Google Sheets and Google Apps Script.

