---
name: ma_skill_email-summary
description: Checks recent, unread, and flagged emails in Outlook, categorizes tasks, drafts simple replies, unflags replied emails, saves a report to OneDrive, and alerts the user when ready.
---

# Email Summary Skill

Use this skill to automate checking Outlook email, organizing follow-ups, and compiling reports.

## Instructions for the Agent

When this skill is triggered, you must perform the following steps sequentially:

### 1. Export Emails from Outlook
Run the following PowerShell command to connect to Outlook COM and export recent (past week), unread, and flagged emails to a temporary JSON file:
```powershell
powershell -ExecutionPolicy Bypass -File "C:\Users\thrift-e\.gemini\config\skills\ma_skill_email-summary\scripts\outlook_helper.ps1" -Action Export
```

### 2. Read the Exported Emails
Read the contents of the exported JSON file using `view_file`:
`C:\Users\thrift-e\.gemini\antigravity\brain\0ddd3529-8742-4248-a107-990f31c2ff65\scratch\extracted_emails.json`

### 3. Analyze Emails & Plan Actions
Analyze the exported emails to:
1. **Filter Out Replied Emails**: If an email has `HasReply: true` in the exported JSON, do NOT include it as an active action item, and do NOT draft a reply for it, as the user has already responded. List these under a "Recently Completed / Responded" section of the report instead.
2. **Summarize New Information**: Bullet points of key messages received.
3. **List Active Action Items & Deadlines**:
    - Include only emails where `HasReply` is not true.
    - Organize them by **Urgency** (High, Medium, Low).
    - Estimate **Time to Complete** (Quick: <15 mins, Medium: 15-60 mins, Long: >60 mins).
    - **Formatting Backlog**: If there are many historical flagged emails (e.g., more than 10), list only the most recent/urgent ones in the main section. Place all other older flagged items in a collapsible `<details><summary>Click to view historical flagged emails backlog (X items)</summary>...</details>` table at the end of the report to keep the report clean and readable.
4. **Decide Follow-Up/Flags**:
    - Identify emails that require follow-up/flagging. Set `FlagStatus` to `"Flag"`.
    - Identify flagged emails that can be unflagged. Set `FlagStatus` to `"Unflag"`.
5. **Draft Simple Replies**: Write professional academic draft replies for active emails that require a simple response.
6. **Mark Read**: Ensure all processed emails are marked as read in Outlook.

### 4. Create Temporary Action & Report Files
Create two temporary files in the scratch directory:
1. **Actions JSON**: Save a JSON array of actions to `C:\Users\thrift-e\.gemini\antigravity\brain\0ddd3529-8742-4248-a107-990f31c2ff65\scratch\actions.json` with the following structure:
   ```json
   [
     {
       "EntryID": "string",
       "DraftReplyText": "string or null",
       "FlagStatus": "Flag" | "Unflag" | "None",
       "MarkRead": true
     }
   ]
   ```
2. **Report Content**: Save the complete Markdown report content to `C:\Users\thrift-e\.gemini\antigravity\brain\0ddd3529-8742-4248-a107-990f31c2ff65\scratch\report_content.md`.

### 5. Apply Actions & Save Report
Run the helper script with the `-Action Update` parameter to apply drafts, update flags, mark processed emails as read, save the report to OneDrive, and prompt a popup:
```powershell
powershell -ExecutionPolicy Bypass -File "C:\Users\thrift-e\.gemini\config\skills\ma_skill_email-summary\scripts\outlook_helper.ps1" -Action Update -ActionsJsonPath "C:\Users\thrift-e\.gemini\antigravity\brain\0ddd3529-8742-4248-a107-990f31c2ff65\scratch\actions.json" -ReportContentPath "C:\Users\thrift-e\.gemini\antigravity\brain\0ddd3529-8742-4248-a107-990f31c2ff65\scratch\report_content.md"
```

### 6. Cleanup Temporary Files
Run a command to delete the temporary files in the scratch folder:
- `extracted_emails.json`
- `actions.json`
- `report_content.md`

### 7. Summarize Execution
Present a brief execution summary to the user (e.g. number of emails processed, drafts created, flags updated, and where the report is saved).
