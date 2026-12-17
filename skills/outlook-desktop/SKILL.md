---
name: outlook-desktop
description: Install, register, and use outlook-desktop-mcp (PyPI package local-outlook-mcp), the MCP server that exposes the locally running Outlook Desktop (Windows COM or macOS AppleScript) to AI assistants without Graph API or OAuth. Use when setting up Outlook access for Claude/another MCP client, installing the package or source checkout, configuring Windows Object Model Guard or macOS permissions, or choosing and calling its email/calendar/task tools.
---

# Outlook Desktop MCP

Use this skill to install and operate `outlook-desktop-mcp` (published on PyPI as `local-outlook-mcp`). It turns a locally
running Outlook Desktop profile into an MCP server with 33 tools on Windows
and 26 on macOS. All operations use the existing Outlook session; there is no
Microsoft Graph registration or OAuth flow.

## Requirements

- **Python 3.13+**
- **Windows:** Classic Outlook (`OUTLOOK.EXE`). The new/modern Outlook
  (`olk.exe`) has no COM support. Outlook must be running.
- **macOS:** Microsoft Outlook for Mac 16.x or later, running.
- **Linux:** not supported (unit tests run, integration requires Windows or
  macOS).

## Install

### Option 1 — PyPI (recommended)

The PyPI distribution is **`local-outlook-mcp`**; the GitHub repository and CLI command remain **`outlook-desktop-mcp`**.

```bash
pip install local-outlook-mcp
# or install the CLI isolated from your project env:
uv tool install local-outlook-mcp
```

Register the stdio server with Claude Code:

```bash
claude mcp add outlook-desktop -- outlook-desktop-mcp
```

If you use `uv tool` or prefer running without a permanent install, use `uvx`:

```bash
claude mcp add outlook-desktop -- uvx --from local-outlook-mcp outlook-desktop-mcp
```

Generic MCP client configuration (Claude Desktop and similar):

```json
{
  "mcpServers": {
    "outlook-desktop": {
      "command": "outlook-desktop-mcp",
      "args": []
    }
  }
}
```

### Option 2 — From source

**Windows x64**

```powershell
git clone https://github.com/Aanerud/outlook-desktop-mcp.git
cd outlook-desktop-mcp
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install uv
uv sync
python .venv\Scripts\pywin32_postinstall.py -install
```

**Windows ARM64:** use an ARM64 Python 3.13+ interpreter for the venv, then run
the same `uv sync` and `pywin32_postinstall.py -install` steps. Prebuilt
`win_arm64` wheels exist for all dependencies.

Register the source launcher on Windows:

```bash
claude mcp add outlook-desktop -- powershell.exe -Command "& 'C:\path\to\outlook-desktop-mcp\outlook-desktop-mcp.cmd' mcp"
```

**macOS**

```bash
git clone https://github.com/Aanerud/outlook-desktop-mcp.git
cd outlook-desktop-mcp
python3 -m venv .venv
source .venv/bin/activate
pip install uv
uv sync
```

Register the source venv on macOS:

```bash
claude mcp add outlook-desktop -- /path/to/outlook-desktop-mcp/.venv/bin/python -m outlook_desktop_mcp
```

## Platform setup

### Windows: Outlook programmatic-access prompts

Outlook's Object Model Guard (OOM) can block COM reads that expose address
information or show a prompt reading "A program is trying to access email
address information stored in Outlook". Quiet headless use needs one of:

1. In Outlook: **File > Options > Trust Center > Trust Center Settings >
   Programmatic Access**, get Antivirus status to **Valid**, then select
   **Never warn me about suspicious activity**.
2. Apply the admin registry policy shipped in
   `docs/suppress-outlook-oom-prompts.reg` from an elevated prompt, then fully
   restart Outlook:

   ```powershell
   reg import "C:\path\to\outlook-desktop-mcp\docs\suppress-outlook-oom-prompts.reg"
   ```

3. Click **Allow access for 10 minutes** per session for casual use.

The server skips OOM-protected address fields by default so unanswered prompts
cannot hang tool calls. After applying the policy, set
`OUTLOOK_MCP_ADDRESS_FIELDS=1` to populate organizer/attendee fields and email
sender/To/CC fields on Windows.

### macOS: permissions

Approve both prompts the first time a tool runs:

1. **Privacy & Automation:** allow Python/your launcher to control Microsoft
   Outlook.
2. **Accessibility:** **System Settings > Privacy & Security > Accessibility**
   > enable Python. Without it, Exchange/M365 inbox listing falls back to
   empty/limited results; calendar, tasks, and local folders still work.

## Use the tools

Speak naturally to the assistant, or call tools directly. Examples:

- "Show my 10 most recent inbox emails" (`list_emails`)
- "Read the message from Taylor about the project update" (`search_emails` /
  `read_email`)
- "Reply to that email and save it as a draft" (`draft_reply_email`)
- "Send an email to alice@example.com about Friday's demo" (`send_email`)
- "What's on my calendar next week?" (`list_events`)
- "Create a meeting with bob@example.com tomorrow at 2pm for 30 minutes"
  (`create_meeting`)
- "Search my calendar for reviews in the last 30 days" (`search_events`)
- "Create a high-priority task to review the report, due Friday"
  (`create_task`)
- "Save the attachment from that email to Downloads" (`save_attachment`)
- "Mark that email as read and move it to archive" (`mark_as_read`,
  `move_email`)
- "Set Out of Office for next week" (`set_out_of_office`)

### Tool groups

| Group | Tools |
|-------|-------|
| Email | `send_email`, `draft_email`, `list_emails`, `read_email`, `search_emails`, `reply_email`, `draft_reply_email`, `mark_as_read`, `mark_as_unread`, `move_email`, `list_folders` |
| Calendar | `list_events`, `get_event`, `create_event`, `create_meeting`, `update_event`, `delete_event`, `search_events`, plus Windows-only `respond_to_meeting` |
| Tasks | `list_tasks`, `get_task`, `create_task`, `complete_task`, `delete_task` |
| Attachments | `list_attachments`, `save_attachment` |
| Out of Office | `set_out_of_office`, plus Windows-only `get_out_of_office` |
| Windows only | `list_accounts`, `list_categories`, `set_category`, `list_rules`, `toggle_rule` |

### Calling conventions

- Use ISO 8601 dates/times such as `2026-03-15 14:00` or
  `2026-03-15T14:00:00+01:00`.
- Take `entry_id` values from list/search results on the same machine; Windows
  IDs are hex strings, macOS IDs are numeric.
- `folder` accepts names such as `inbox`, `sent`, `drafts`, `deleted` or a
  custom folder/path. On macOS only the built-in folder references and
  best-effort folder matching are available.
- `account` selects a mailbox on Windows and is ignored on macOS.
- Every tool returns JSON: success objects carry `status` (or are arrays of
  summary objects); failures carry an `error` string. Check for `error`
  before assuming a workplace change succeeded.

## Troubleshooting

- **No tools / server exits:** confirm Outlook is running and, on Windows,
  that it is Classic Outlook, not the new `olk.exe`.
- **macOS inbox empty:** grant Accessibility permission to the Python/launcher
  executable and restart the MCP client.
- **Windows prompts or missing sender/attendee data:** apply the OOM policy
  above and set `OUTLOOK_MCP_ADDRESS_FIELDS=1` in the MCP server environment.
- **Verification without Outlook:** `uv run pytest` runs unit/protocol tests on
  Linux, macOS, and Windows. Live Outlook validation on Windows:
  `outlook-desktop-mcp.cmd test` (set `OUTLOOK_MCP_WRITE_TESTS=1` to include
  mutating tests).
