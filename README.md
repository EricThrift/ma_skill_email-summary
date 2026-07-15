# Email Summary Skill (`ma_skill_email-summary`)

This skill automates checking Outlook email, organizing follow-up tasks, compiling reports, and saving them to OneDrive.

## Features
- **Outlook Export**: Automatically connects to the local Outlook COM interface to retrieve recent (past week), unread, and flagged email items.
- **Completed Follow-Up Filtering**: Identifies emails that have already been replied to, filtering them out of active action items and listing them under a "Recently Completed / Responded" section.
- **Action Planner**: Organizes emails requiring response by urgency (High, Medium, Low) and estimates the time to complete them.
- **Draft Generator**: Drafts academic and professional replies for emails requiring simple follow-up.
- **Automated Update**: Applies updates back to Outlook (e.g., flags/unflags emails, marks emails as read).
- **OneDrive Integration**: Saves the final markdown report directly to your OneDrive.

## Structure
```
ma_skill_email-summary/
├── SKILL.md             # Agent instruction file
├── README.md            # This documentation file
└── scripts/
    └── outlook_helper.ps1 # PowerShell automation script
```

## Setup & Requirements
1. **Operating System**: Windows (required for Outlook COM integration).
2. **Microsoft Outlook**: Installed and configured with your mail account.
3. **Execution Policy**: Must allow running PowerShell scripts (bypass execution policy parameter is included in default execution instructions).

## Usage
The skill is triggered automatically by the agent when you ask to check or summarize your emails. It calls the PowerShell helper script:
```powershell
powershell -ExecutionPolicy Bypass -File "scripts/outlook_helper.ps1" -Action Export
powershell -ExecutionPolicy Bypass -File "scripts/outlook_helper.ps1" -Action Update -ActionsJsonPath <path_to_actions_json> -ReportContentPath <path_to_report_markdown>
```
