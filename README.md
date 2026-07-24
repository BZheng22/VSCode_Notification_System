# Mail Workflow Agent

Automate a simple outbound email campaign workflow:
- Send emails to a contact list (attachments supported)
- Collect replies and extract structured fields
- Export campaign status and extracted fields to Excel
- Send reminder emails to contacts who have not replied

Supports two backends:
- outlook_desktop: Use local Outlook client directly (recommended on Windows)
- smtp_imap: Use SMTP + IMAP credentials

## 1) Setup

1. Install dependencies:

```bash
pip install -r requirements.txt
```

2. Optional for smtp_imap only: copy env template and fill mail credentials:

```bash
cp .env.example .env
```

If you use outlook_desktop backend, SMTP/IMAP credentials are not required.

3. Prepare files:
- Update `contacts.csv`
- Copy `campaign.example.yaml` to your own config file (for example `campaign.yaml`)
- Edit `templates/body.txt` and `templates/reminder_body.txt`
- Put real attachments in `attachments/` and list them in config if needed

## 2) Campaign Config

Example (`campaign.yaml`):

```yaml
campaign_id: q3-followup
mail_backend: outlook_desktop
subject: Please confirm your information
body_file: templates/body.txt
reminder_subject: Reminder - Please reply to confirm
reminder_body_file: templates/reminder_body.txt
contact_file: contacts.csv
imap_folder: INBOX
attachments:
  - attachments/example.pdf
extract_fields:
  confirmed: "confirmed[:：]\\s*(yes|no)"
  available_time: "available time[:：]\\s*(.+)"
  phone: "phone[:：]\\s*([0-9+\\-\\s]{6,})"
```

`extract_fields` uses regex with the first capture group as the field value.

For smtp_imap mode, set `mail_backend: smtp_imap` and prepare `.env`.

## 3) Usage

Send initial campaign:

```bash
python mail_workflow_agent.py --config campaign.yaml send
```

Collect replies and export Excel:

```bash
python mail_workflow_agent.py --config campaign.yaml collect --output output/replies.xlsx
```

Send reminders to non-responders:

```bash
python mail_workflow_agent.py --config campaign.yaml remind
```

Run collect + remind in one command:

```bash
python mail_workflow_agent.py --config campaign.yaml cycle --output output/replies.xlsx
```

## 4) Notes

- State file is written to `data/state_<campaign_id>.json`.
- The script adds `[CID:<campaign_id>]` tag in the subject to improve reply matching.
- If your SMTP/IMAP provider requires app passwords or OAuth, configure credentials accordingly.
- For scheduled automation, run the `cycle` command using Task Scheduler or cron.
- Outlook mode requires Outlook desktop installed and signed in on the same Windows user session.

## 5) Use As A VS Code Agent (Share With Team)

This repo now includes a workspace custom agent:

- `.github/agents/vscode-notification-system.agent.md`

How to use:

1. Open this folder in VS Code.
2. Open Copilot Chat.
3. In the agent picker, choose **VSCode Notification System Agent**.
4. Ask tasks like:
  - Send this email to X with attachment Y.
  - Check inbox replies after a date and extract delivery fields.
  - Add new extracted reply rows to `output/pkid_reply_consolidation.xlsx`.

How to share with colleagues:

1. Commit and push the `.github/agents/` folder with this repo.
2. Your colleague clones/pulls the repo and opens it in VS Code.
3. They will see the same agent in Copilot Chat for this workspace.

Recommended team setup:

- Keep shared campaign configs in repo YAML files.
- Keep consolidation outputs under `output/`.
- Keep extraction labels consistent in emails for reliable parsing.
