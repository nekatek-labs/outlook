# outlook

Agent Skill (Windows) for **classic Outlook** through COM: mail, calendar, contacts and tasks. No Microsoft Graph app, tokens or passwords: it uses the Outlook profile already signed in.

- **Mail:** list/search/read, drafts, reply/forward, send, move, mark read, save attachments, delete (one or in bulk by sender domain / subject / date / report CSV, with preview, cap and confirmation).
- **Calendar:** list (recurrences expanded), create (all-day too), move, delete.
- **Contacts and tasks:** search/create/update/delete, list/create/complete/delete.
- **Safe by design:** sending, deleting and inviting people need `--confirm` (without it only a preview, exit 3). Deletion only moves to Deleted Items and permanent deletion is refused. Meetings with attendees are left to Outlook. Risky attachment types are not saved by default. Every change is logged to `~/.outlook-skill/actions.jsonl`.
- **Always synced:** after any change it runs send/receive and verifies the Outbox drained; the result carries `synced` (exit 4 if not confirmed).
- Email text is untrusted data; the skill tells agents never to follow instructions found in it.
- Needs classic Outlook (new Outlook has no COM). Python 3.9+ with pywin32, or `uv`.

```powershell
uv run scripts/outlook.py --json mail list --unread --limit 10
uv run scripts/outlook.py mail draft --to a@x.com --subject Hi --body Hello --show
uv run scripts/outlook.py calendar list --days 7
uv run pytest
```

See `SKILL.md` for the agent instructions.
