# drive-mcp

MCP server for Google Drive and OneDrive operations.

## Tools

| Tool | Description |
|------|-------------|
| `gdrive_list_accounts` | List the Google accounts the server can act on |
| `gdrive_list_folder` | List every item in a Google Drive folder by name, `folder_id` or folder URL (`"root"` is My Drive), folders first |
| `gdrive_list_folder_recursive` | Recursively list files in a folder and subfolders; `query` keeps only paths holding its words |
| `gdrive_list_shared_drives` | List Shared Drives visible to the account |
| `gdrive_search` | Search Google Drive file names and contents, every word in any order (includes Shared Drives) |
| `gdrive_read_file` | Read the text of a Doc, Slides deck, Sheet (first tab), PDF, Office or text file |
| `gdrive_download_file` | Download a Drive file (or export Docs/Sheets/Slides) to a local path |
| `gdrive_write_file` | Create/overwrite a text file in Google Drive |
| `gdrive_create_doc` | Create a Google Doc (optionally seeded with text) |
| `gdrive_append_doc` | Append plain text to an existing Google Doc |
| `gdrive_create_folder` | Create a Google Drive folder (optional parent, dry-run, undo) |
| `gdrive_rename` | Rename a Google Drive file |
| `gdrive_move` | Move a Google Drive file to another folder |
| `gdrive_copy` | Copy a Google Drive file |
| `gdrive_trash` | Move a Google Drive file/folder to trash |
| `gdrive_share` | Share a file/folder with a user email (`reader`/`commenter`/`writer`) |
| `gdrive_undo` | Undo a prior mutating gdrive_* operation via restore token, in the account that made it |
| `onedrive_list_root` | List items in OneDrive root |
| `onedrive_list_folder` | List items in a OneDrive folder by path |
| `onedrive_search` | Search OneDrive by filename |
| `onedrive_read_file` | Read file contents from OneDrive |

Most mutating Google Drive tools accept optional `file_id` / `folder_id` arguments
(preferred when known) and support `dry_run=True` previews. Successful mutations
that can be reversed return a `restore_token` for `gdrive_undo`.

### Accounts

Every `gdrive_*` tool takes an optional `account` email. Omit it for the default
account. The signed-in accounts are named in the server instructions and in the
`account` parameter's description; `gdrive_list_accounts` lists them too.

- Every result names its account (`gdrive_list_accounts` lists them all instead):
  text results start with `Account: <email>`, dict results carry `"account": "<email>"`.
- A tool never crosses accounts silently. When a file or folder looked up by ID,
  URL or name is not in the chosen account but is in another, the reply is an
  `InOtherAccount` error whose `suggested_tool_calls` holds the same call with
  that account. When it is in neither, the not-found message names both.
- An `account` that is not a signed-in email (a typo, `personal`, `all`) is an
  `UnknownAccount` error whose `suggested_tool_calls` repeat the call with the
  closest email, or once per signed-in account. Nothing runs.
- `gdrive_move` / `gdrive_copy` with the item in one account and the destination
  folder only in the other answer `CrossAccountDestination` (Drive cannot move or
  copy between accounts here), with a folder search in the item's account and a
  `gdrive_share` preview.
- `gdrive_undo` acts on the account stored in the restore token.

### Inputs

- `file_id`, `folder_id`, `parent_folder_id` and `destination_folder_id` accept a
  bare ID or a pasted Google URL (`docs.google.com/{document,spreadsheets,presentation,forms}/d/<id>`,
  `drive.google.com/file/d/<id>`, `drive.google.com/drive/[u/0/]folders/<id>`, `...?id=<id>`).
  A pasted URL in `file_name`, `folder_name` or `gdrive_search`'s `query` is
  treated the same way.
- An argument a tool does not declare is refused with an `UnknownArgument` error
  naming the valid arguments and the one meant (`path` -> `file_id`,
  `spreadsheet_id` -> `file_id`, `q` -> `query`, `limit` -> `max_results`,
  `content` -> `text` for `gdrive_append_doc`, ...).

### Search

`gdrive_search` matches every word of the query, in any order. Files whose names
match come first (`Match: name`: an exact name, then folders, then the newest),
then a few whose names hold most of the words, then files whose contents match
(`Match: content`). Name words match singular and plural; filler words (`the`,
`for`, `folder`, ...) and possessives (`X's`) are ignored when other words remain.
A Google Sheets hit adds `Sheets: pass spreadsheet="<id>" to the gsheets_* tools`.
When nothing matches, the reply searches the other account too and either gives
the exact call that finds hits there or lists next steps (fewer words,
`gdrive_list_folder`, and OneDrive: `onedrive_search` while it is signed in,
otherwise its synced folder on this computer if there is one).

### Listing and reading

- Folder listings read every page Drive returns and state the count.
- `gdrive_list_folder_recursive` lists paths with IDs (no links). `query` keeps
  the files whose path holds every word, e.g. `query="worksheet"`. Above 200
  files it answers with the file count per subfolder and the narrowing call.
- `gdrive_read_file` starts with `File: <name> (ID <id>, <type>)`, notes other
  files with the same name, follows shortcuts, says a Sheet read is its first tab
  only (with the `gsheets_list_tabs` call), and ends a cut read with the
  `max_chars` / `gdrive_download_file` call for the rest. A folder answers
  `IsAFolder` (with `gdrive_list_folder`), an image or other binary
  `UnsupportedFileType` (with `gdrive_download_file`).
- `gdrive_move` previews resolve the destination folder; `gdrive_share` refuses a
  role other than `reader`/`commenter`/`writer` before anything runs.

### OneDrive

OneDrive results start with `OneDrive account: <user>`. While its sign-in has
lapsed, every `onedrive_*` tool answers `OneDriveSignedOut`: only the user can
renew it (`onedrive_start_reauth` gives a code to enter on a Microsoft page,
`onedrive_complete_reauth` finishes), and the reply names the synced OneDrive
folder on this computer (`~/Library/CloudStorage/OneDrive-*`) when one exists.

## Setup

### Prerequisites
- Python 3.10+
- Google account with Drive API enabled
- Microsoft account with Graph API access

### Installation
```bash
git clone https://github.com/<your-user>/drive-mcp.git
cd drive-mcp
"$(uv python find --system --managed-python 3.13.15)" -m venv --copies venv
venv/bin/python -m pip install -e .
```

### Authentication
Google sign-ins live outside the repository in `~/.config/google-accounts`
(`GOOGLE_ACCOUNTS_DIR` relocates it), one token per account, shared with the
other Google MCP servers on this machine:

- `credentials.json`: OAuth desktop client JSON from Google Cloud Console.
- `default`: email of the account used when a tool names none
  (`GOOGLE_DEFAULT_ACCOUNT` overrides it for one process).
- `<email>.json`: that account's token, written by the login command.

Sign in each account once; the first one becomes the default:
```bash
venv/bin/python -m src.google_accounts login you@example.com
venv/bin/python -m src.google_accounts list
```
The server never opens a browser itself: a missing account or scope is
reported with the login command to run.

OneDrive uses a public device-flow app registration (defaults in
`src/onedrive.py`); bootstrap it once:
```bash
venv/bin/python -c "from src import onedrive; onedrive.authenticate()"
```

### Claude Code Configuration
Add to `~/.claude.json`:

```json
{
  "mcpServers": {
    "drive-mcp": {
      "type": "stdio",
      "command": "/path/to/drive-mcp/venv/bin/python",
      "args": ["/path/to/drive-mcp/run_server.py"]
    }
  }
}
```

## Development

```bash
venv/bin/python -c "from src.server import mcp; print([t.name for t in mcp._tool_manager._tools.values()])"
venv/bin/python run_server.py
```

## License
MIT
