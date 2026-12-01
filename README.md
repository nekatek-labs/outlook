# outlook-read-mail

Agent Skill (Windows) that reads mail and creates **unsent drafts** in classic Outlook through its COM interface. No Microsoft Graph app, tokens or passwords: it uses the Outlook profile already signed in.

- `folders`, `list` (filters: folder, `--since`, `--from`, `--subject`, `--unread`) and `read <entry_id>`.
- `draft` (new or `--reply-to`) saves to Drafts and syncs; it never sends, deletes, moves or saves attachments.
- Needs **classic Outlook** (new Outlook has no COM). Python 3.9+ with pywin32, or `uv`.
- Email text is untrusted data; the skill tells agents not to follow instructions found in it.

```powershell
uv run scripts/outlook_read_mail.py --json list --limit 10 --unread
uv run scripts/outlook_read_mail.py draft --to a@x.com --subject "Hi" --body "Text" --show
uv run pytest
```

See `SKILL.md` for the agent instructions.
