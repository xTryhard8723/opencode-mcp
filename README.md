# opencode-mcp

Notes on **local** MCP servers that give [OpenCode](https://opencode.ai) v2 access to
Microsoft Outlook and Microsoft Teams **entirely on the local Windows PC**:
no Microsoft Graph API, no OAuth, no Entra app registration, no cloud relay.
They are meant for locked-down corporate machines where Graph access or app
registration is refused by IT policy.

Two candidates were reviewed:

| | [`enoquefcd/local-office-mcp`](https://github.com/enoquefcd/local-office-mcp) | [`Astral0/outlook-com-mcp`](https://github.com/Astral0/outlook-com-mcp) |
|---|---|---|
| Scope | Outlook (mail + calendar) **and Teams** | Outlook (mail, calendar, rules, GAL contacts) |
| Outlook mechanism | PowerShell COM (`New-Object -ComObject Outlook.Application`) | Python `pywin32` COM (`GetActiveObject`, falls back to `Dispatch`) |
| Teams mechanism | Reads the local Teams IndexedDB/LevelDB cache via Python + `ccl_chromium_reader` | None |
| Runtime | Node.js **22+**, PowerShell 5+, Python 3.9+ (Teams only) | Python **3.11+**, `pywin32`, `mcp` SDK |
| Outlook compatibility | Classic Outlook desktop only (not New Outlook / Outlook web) | Classic Outlook desktop only (M365 or Office 2019+) |
| Teams support | Classic Teams 1.x and New Teams 2.x (read-only, cached data) | No |
| Write capabilities | Drafts only (no send tool); calendar create/update/delete; mark read | Drafts, send (opt-in), move, flag, rules, meeting responses/invites |
| Safety guardrails | None built in | `OUTLOOK_MCP_ALLOW_SEND` (default off), recipient domain allowlist, `confirm=True` on sends |
| Corporate-restriction fit | Good: no credentials, no network service needed in stdio mode | Good: designed for exactly this case; inherits the user's Outlook SSO session |

> **Untested:** everything in this repository was verified from the upstream
> source code, repository metadata, and the OpenCode 2.4.2 / 2.5.1 binaries and
> JSON schema. **Nothing here has been run live on a real Windows corporate PC**
> with Classic Outlook or New Teams, and no MCP server was started by OpenCode on
> Windows. The OpenCode config format was checked by loading the example shape
> (with a mock stdio MCP server) in OpenCode 2.5.1 on Linux.

---

## Status of the upstream repositories

Checked on 2026-12-18.

| | `local-office-mcp` | `outlook-com-mcp` |
|---|---|---|
| Exists | Yes | Yes |
| Default branch | `master` | `main` |
| Latest commit on default branch | `d6091ca0ecf0d737ef36ae42a9ce9c518206176a`, 2026-09-02 14:17 (UTC+2) | `ca3059a3b35abb9bdb389833e099e8d2309dcef6`, 2026-05-22 11:13 (UTC+2) |
| Later activity | Dependabot branch only (PR #3, 2026-10-31) | Two unmerged PR branches from 2026-06-09 |
| Stars / forks | 3 / 1 | 4 / 2 |
| Open issues / PRs | 0 issues, 1 open PR (Dependabot: bump `zod` 3 -> 4) | 0 issues, 2 open PRs (#2 inline images, #3 calendar time-shift fix) |
| License | MIT declared in `package.json` and README badge, but **no `LICENSE` file** in the repo | MIT (`LICENSE` file present) |
| Archived | No | No |
| Origin | Fork of `cqyefeng119/windows-outlook-mcp`, renamed and extended with Teams support | Original project |
| Maintenance | Small personal projects; expect to read and possibly patch the code yourself | "Personal project, as is", no support (per its README) |

---

## 1. `local-office-mcp` (Outlook + Teams)

### How it works

- **Outlook:** the Node.js server runs `powershell.exe -NoProfile -NonInteractive
  -ExecutionPolicy Bypass -Command <script>`, which
  creates `Outlook.Application` through COM. It uses the already signed-in
  Outlook profile, so no credentials are involved. A new PowerShell process is
  started for each tool call.
- **Teams:** the server runs `scripts/read_teams_idb.py`, which copies the Teams
  LevelDB folder (`https_teams.microsoft.com_0.indexeddb.leveldb`) to a temp
  folder (the original is locked while Teams is running) and parses it with
  `ccl_chromium_reader`. Since 2026-06-16 the parsed data is cached in a SQLite
  index in the temp directory (`%TEMP%\teams_idb_cache_<hash>\index.sqlite`),
  reused for `TEAMS_CACHE_TTL` seconds (default 300). Nothing is ever written
  back to the Teams cache.
- Transports: **stdio** (default) or HTTP with `--port <N>` (binds `0.0.0.0`,
  intended for WSL clients). For OpenCode on Windows, use stdio.

### MCP tools (25)

- **Email (12):** `get_inbox_emails`, `get_sent_emails`, `get_draft_emails`,
  `get_email_by_id`, `search_inbox_emails`, `search_sent_emails`,
  `search_draft_emails`, `mark_email_as_read`, `summarize_email`,
  `summarize_inbox`, `create_draft` (plain text or HTML, attachments, CID inline
  images), `duplicate_email_as_draft`.
- **Calendar (8):** `list_events`, `create_event_with_show_as`, `set_show_as`,
  `update_event`, `delete_event`, `find_free_slots`, `get_attendee_status`,
  `get_calendars`.
- **Teams (5, read-only):** `teams_get_chats`, `teams_get_messages`,
  `teams_search_messages`, `teams_get_channels`, `teams_list_stores` (debug).

There is **no tool that sends mail**. Write actions on mail only create drafts,
but calendar tools can create, modify and **delete** events directly, and
`mark_email_as_read` changes mail state.

### Requirements and constraints

- Windows 10/11. COM and the Teams cache paths are Windows-specific.
- **Classic Outlook desktop.** New Outlook (the WebView2/Store app) and Outlook
  on the web have no COM interface.
- **Node.js 22 or newer** (`engines.node: ">=22"`, `.nvmrc` = 22, and
  `engine-strict=true` in `.npmrc`, so `npm install` fails on older Node).
- PowerShell 5+ (Windows PowerShell `powershell.exe`).
- Teams tools only: Microsoft Teams installed and opened at least once,
  Python 3.9+ (the error message says 3.10+) and `ccl_chromium_reader`.
  The Python interpreter can be forced with the `PYTHON` environment variable;
  otherwise the server probes `py.exe`, `python3.exe`, `python.exe` and the
  per-user Python folders under `%LOCALAPPDATA%`.
- Teams cache locations probed, in order:
  1. New Teams (MSIX/Store): `%LOCALAPPDATA%\Packages\MSTeams_8wekyb3d8bbwe\LocalCache\Microsoft\MSTeams\EBWebView\WV2Profile_tfw\IndexedDB\...`
  2. Same MSIX path with the `Default` WebView2 profile
  3. New Teams per-user installer: `%LOCALAPPDATA%\Microsoft\Teams\EBWebView\Default\IndexedDB\...`
  4. Classic Teams 1.x: `%APPDATA%\Microsoft\Teams\IndexedDB\...`
- Teams may stay open (the cache is copied first). Only conversations that are
  cached locally (recently visited) are available, results can be up to
  `TEAMS_CACHE_TTL` seconds old, display names are sometimes missing (GUIDs), and
  the first parse of a large cache costs roughly 25 s of CPU.

### Install without admin rights

Node.js and Python can be installed per user, or Node can be used from the
official portable Windows `.zip` extracted under `%USERPROFILE%`. Admin rights
are not required by the project itself.

```powershell
cd $env:USERPROFILE\tools
git clone https://github.com/enoquefcd/local-office-mcp.git
cd local-office-mcp
node --version          # must be v22 or newer
npm install
npm run build           # creates dist\index.js

# Teams support (optional); per-user Python
py -m pip install --user git+https://github.com/cclgroupltd/ccl_chrome_indexeddb.git
```

If `git` is not available, download the repository ZIP from GitHub instead of
cloning. `ccl_chromium_reader` is installed from GitHub (it is not on PyPI), so
that step needs `git` and access to github.com.

### Known issues and caveats

- **Calendar reads were broken before 2026-09-02.** PR #1 fixed `list_events`
  failing with `Method invocation failed ... 'AddDays'`, recurring meetings being
  invisible, and UTC drift in the requested date window. `find_free_slots` had
  silently reported booked fortnights as free. Use the current `master`.
- **HTTP mode (`--port`) was broken** until PR #2 (2026-09-02): every client
  failed on its first tool call with "Already connected to a transport". Not
  relevant for stdio use.
- `create_event_with_show_as` still passes times to PowerShell via
  `toISOString()` (UTC with `Z`). This was not tested; check the time of a
  created event in Outlook.
- Calendar write tools act immediately (including `delete_event`); there is no
  confirmation step or allowlist.
- Corporate policy can restrict COM automation or PowerShell script execution.
  The server passes `-ExecutionPolicy Bypass` for its own process, but
  AppLocker/WDAC or Outlook Object Model Guard prompts from security software
  can still block or hang calls. Not verified in a corporate environment.
- Open Dependabot PR #3 proposes upgrading `zod` to v4; leave it unmerged unless
  you test it.

---

## 2. `outlook-com-mcp` (Outlook only)

### How it works

- A single-file Python server (`src/outlook_com_mcp/server.py`, FastMCP over
  stdio) that drives the running Classic Outlook through `pywin32`. It connects
  with `GetActiveObject("Outlook.Application")` and falls back to `Dispatch`,
  which may launch Outlook.
- It inherits the user's Outlook/SSO session: no tenant permission, no app
  registration, no admin involvement.
- Log file: `%LOCALAPPDATA%\outlook-com-mcp\server.log`.

### MCP tools (27)

- **Mail, read:** `whoami`, `list_folders`, `list_mail`, `read_mail`,
  `search_mail`, `download_attachment`, `health_check`
- **Mail, write (guarded):** `create_draft`, `send_draft`, `reply_mail`,
  `move_mail`, `mark_read`, `flag_mail`, `guardrails_status`
- **Calendar:** `list_events`, `read_event`, `find_freeslots`,
  `find_freeslots_multi`, `create_event_draft`, `send_event_invites`,
  `respond_meeting`
- **Rules:** `list_rules`, `toggle_rule`, `create_rule`, `delete_rule`
- **Contacts (GAL via LDAP):** `search_contacts`, `get_contact_details`

### Guardrails

| Variable | Default | Meaning |
|---|---|---|
| `OUTLOOK_MCP_ALLOW_SEND` | `0` | When `0`, direct sends are refused and drafts are still created. `send_draft` always requires this to be `1` (hardened in May 2026). |
| `OUTLOOK_MCP_ALLOWED_DOMAINS` | empty | Comma-separated recipient domain allowlist. Empty means no restriction; set it to your company domain(s). |
| `OUTLOOK_MCP_SHARED_MAILBOXES` | empty | Shared mailboxes the server may create drafts from (`from_mailbox=`). |

Recommended flow: let the model create a draft, review it in Outlook's Drafts
folder, and send it manually.

### Requirements and constraints

- Windows 10/11.
- **Classic Outlook desktop** (M365 or Office 2019+). New Outlook and Outlook on
  the web are not supported (no COM surface).
- **Python 3.11+** with `pywin32` and the `mcp` SDK. Not published on PyPI;
  install from source.
- Outlook should run in a normal interactive session. Outlook prompts (Object
  Model Guard, modal dialogs) block the COM bridge silently.

### Install without admin rights

Use a per-user Python 3.11+ ("Install for me only") or `uv`, and a virtual
environment inside the cloned folder:

```powershell
cd $env:USERPROFILE\tools
git clone https://github.com/Astral0/outlook-com-mcp.git
cd outlook-com-mcp
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -e .
```

With `uv` (installed per user): `uv venv` then `uv pip install -e .`.
Point OpenCode at `.venv\Scripts\python.exe` so the right interpreter is used.

### Known issues and caveats

- **Open PR #3 (not merged): `create_event_draft` time shift.** On `main`, a
  naive start time is assigned to `appt.Start`, and pywin32/COM conversion
  stored e.g. 12:15 as 10:15 (a -2 h shift). The fix (use `StartUTC`) exists only
  on branch `fix/calendar-startutc`. Until merged, check created events.
- **Open PR #2 (not merged):** `read_mail` returning inline images.
- **`send_event_invites` does not check `OUTLOOK_MCP_ALLOW_SEND`.** It only
  requires `confirm=True`, so meeting invitations can be sent even with sending
  disabled. `respond_meeting` can notify the organizer when
  `send_response=True`. Consider OpenCode permission rules for these tools.
- The README says "No support for shared mailboxes other than the default
  profile", but shared-mailbox support was merged on 2026-05-22 (PR #1); the
  README is outdated on this point.
- `find_freeslots` / `find_freeslots_multi` use Exchange free/busy where
  available; other people's availability depends on what Exchange publishes.
- Outlook rules API is incomplete and silently downgrades unsupported
  conditions.
- `EntryID` is the only stable item identifier.

---

## 3. Which one to use

- **Need Teams as well as Outlook:** `local-office-mcp` is the only one of the
  two that reads Teams.
- **Outlook only, with safer defaults:** `outlook-com-mcp` has more Outlook
  tools and built-in send guardrails, but check the unmerged calendar fix.
- **Both:** possible, but both expose overlapping Outlook tools. Prefer one
  Outlook server; if you run both, consider disabling the Outlook tools of one
  of them with OpenCode permission rules.

---

## 4. Configuring OpenCode v2 (local stdio MCP)

Verified against OpenCode **2.4.2 and 2.5.1** and the published schema
`https://opencode.ai/config.json`.

### Schema

In OpenCode v2, MCP servers live under **`mcp.servers`**:

```json
{
  "$schema": "https://opencode.ai/config.json",
  "mcp": {
    "timeout": { "startup": 30000, "catalog": 30000, "execution": 300000 },
    "servers": {
      "<server-name>": {
        "type": "local",
        "command": ["<executable>", "<arg1>", "<arg2>"],
        "cwd": "<optional working directory>",
        "environment": { "KEY": "value" },
        "disabled": false
      }
    }
  }
}
```

- `type` (must be `"local"`) and `command` (an **array of strings**) are required.
- Optional per server: `cwd`, `environment`, `disabled`, `codemode`, `timeout`
  (`startup`, `catalog`, `execution`, in milliseconds), `protocol`, `pool`.
- `mcp.timeout` sets defaults for all servers.
- The environment key is **`environment`**, not `env` (the `env` key used by
  Claude-style configs is silently ignored).
- To turn a server off use **`"disabled": true`**. An `"enabled"` key inside
  `mcp.servers` is ignored.
- **Legacy format:** the older flat v1 form `"mcp": { "<name>": { "type":
  "local", "command": [...], "enabled": true } }` is still accepted and
  converted internally to `mcp.servers` (`enabled` becomes `disabled`). Prefer
  `mcp.servers` for new configs.

### Where the config lives (Windows)

- **Global:** `%USERPROFILE%\.config\opencode\opencode.json` (or
  `opencode.jsonc`). If `XDG_CONFIG_HOME` is set, it is
  `%XDG_CONFIG_HOME%\opencode\opencode.json` instead. `OPENCODE_CONFIG_DIR`
  overrides the directory.
- **Project:** `opencode.json` / `opencode.jsonc` in the project directory (or a
  parent directory), or `.opencode\opencode.json`.
- Global and project configs are merged. `opencode debug config` lists the
  config sources that were loaded.
- `cli.json` in the global config directory holds TUI/CLI settings, not MCP
  servers.

### Windows paths and escaping

JSON requires backslashes to be doubled: write
`"C:\\Users\\<you>\\tools\\local-office-mcp\\dist\\index.js"`.
Use absolute paths to the script and, where possible, to the interpreter, so the
server does not depend on `PATH`. If `node` is not on `PATH`, use the full path
to `node.exe`.

If a command shim is needed, note that npm-installed commands on Windows are
`.cmd` files; calling the real executable (`node.exe`, `python.exe`) directly
avoids shim problems.

### Examples

- [`examples/opencode.local-office-mcp.json`](examples/opencode.local-office-mcp.json)
- [`examples/opencode.outlook-com-mcp.json`](examples/opencode.outlook-com-mcp.json)
- [`examples/opencode.both.json`](examples/opencode.both.json)

Replace `<you>` with your Windows user name and adjust paths (for example the
Python version folder). For `local-office-mcp`, the `PYTHON` and
`TEAMS_CACHE_TTL` entries are only needed for Teams tools and can be removed.
For `outlook-com-mcp`, replace `examplecorp.com` with your company domain(s).

The examples raise the MCP timeouts because Outlook COM calls start a new
PowerShell process each time and the first Teams cache parse can take tens of
seconds.

### Checking and troubleshooting

```powershell
opencode mcp list          # configured MCP servers and their status
opencode debug config      # which config files were loaded and their contents
opencode debug paths       # global config/data/state directories
```

| Symptom | Likely cause |
|---|---|
| Server not listed | Config not in a loaded location, JSON syntax error, or `command` given as a string instead of an array (the whole MCP entry is dropped). |
| Server listed as disabled | `"disabled": true`, or legacy `"enabled": false`. |
| Environment variable has no effect | Used `env` instead of `environment`. |
| `spawn ... ENOENT` / failed status | Wrong path, or `node` / `python` not found; use absolute paths. |
| Outlook tools fail | New Outlook is active instead of Classic Outlook, Outlook shows a modal dialog, or COM automation is blocked by policy. |
| Teams tools fail | Teams never opened, cache path not detected (use `--idb_path` by running the script manually), or `ccl_chromium_reader` missing from the Python that the server picked (`PYTHON`). |
| Garbled accented characters (`outlook-com-mcp`) | `PYTHONIOENCODING=utf-8` missing. |

---

## Untested

- Neither MCP server was run on Windows, with Classic Outlook, New Outlook or
  New Teams.
- The OpenCode examples were validated as JSON and the schema shape was checked
  with OpenCode 2.5.1 on Linux using a mock stdio server; they were not loaded on
  Windows or in PowerShell.
- Behavior under corporate restrictions (AppLocker/WDAC, PowerShell execution
  policy, Outlook Object Model Guard, blocked GitHub/npm/PyPI access) was not
  tested.
