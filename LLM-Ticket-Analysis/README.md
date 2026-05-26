### Freshservice & RingCentral AI Automations (`auto_ticket_tracker.gs`)

An advanced Google Apps Script middleware designed to bridge enterprise ITSM (Freshservice) webhooks, automated telecommunications transcripts (RingCentral AI), and LLMs (Groq) into a unified, actionable tracking dashboard.

**The Problem:** Support desks frequently suffer from disjointed telemetry. Phone calls result in unstructured, noisy transcripts, while standard tickets lack automatic hardware extraction or task categorization, forcing engineers to manually log metrics.
**The Solution:** This script ingests raw webhooks from the helpdesk, normalizes data between emails and VoIP transcripts, and passes the parsed context to a rotating array of LLMs to extract summaries, hardware procurement data, and KPI metrics. 

**Core Architecture:**
* **Payload Normalization:** Intercepts JSON webhooks and utilizes regex to strip email signatures, RingCentral AI footers, and noise phrases to construct a clean data fingerprint.
* **LLM Triaging (Groq API):** Passes the cleaned payload to Llama 3 / Mixtral models to categorize the task and generate a concise incident summary. It utilizes a `429` error catch to automatically rotate models if rate limits are hit.
* **Pass 2 Extraction:** If an engineer selects "Order" or "Book Tech" via the Google Sheets dropdown UI, the script re-triggers the LLM to extract the specific hardware models, serial numbers, and fault codes from the ticket history and automatically routes them to the Procurement or Technician queue.
* **Nightly KPI Archiving:** A time-driven trigger that snapshots the daily helpdesk performance (Calls Taken vs. Tickets Resolved) and moves it to cold storage for reporting.

**Usage:**
Deploy as a Google Apps Script Web App. Bind the resulting `/exec` URL to a Freshservice automation rule targeting `POST` ticket creations and resolutions. Ensure the `GROQ_API_KEY` is securely injected prior to execution.