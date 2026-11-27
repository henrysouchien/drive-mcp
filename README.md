# drive-mcp

MCP server for Google Drive and OneDrive operations.

## Tools

| Tool | Description |
|------|-------------|
| `gdrive_list_accounts` | List the Google accounts the server can act on |
| `gdrive_list_folder` | List files in a Google Drive folder by name or `folder_id` |
| `gdrive_list_folder_recursive` | Recursively list files in a folder and subfolders |
| `gdrive_list_shared_drives` | List Shared Drives visible to the account |
| `gdrive_search` | Search Google Drive by filename (includes Shared Drives) |
| `gdrive_read_file` | Read file contents from Google Drive |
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
| `gdrive_undo` | Undo a prior mutating gdrive_* operation via restore token |
| `onedrive_list_root` | List items in OneDrive root |
| `onedrive_list_folder` | List items in a OneDrive folder by path |
| `onedrive_search` | Search OneDrive by filename |
| `onedrive_read_file` | Read file contents from OneDrive |

Most mutating Google Drive tools accept optional `file_id` / `folder_id` arguments
(preferred when known) and support `dry_run=True` previews. Successful mutations
that can be reversed return a `restore_token` for `gdrive_undo`.

Every `gdrive_*` tool takes an optional `account` email. Omit it for the default
account; `gdrive_list_accounts` names the configured ones.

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
