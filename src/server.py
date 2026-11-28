"""
MCP Server for Google Drive and OneDrive.
Provides tools for listing and searching files in both cloud storage services.
"""

import base64
import contextvars
import functools
import inspect
import json
from collections import Counter
from dataclasses import dataclass
from typing import Any, Callable

from . import google_accounts
from . import google_drive
from . import onedrive
from .file_text import UnsupportedFileType
from .strict_tools import StrictFastMCP

_ANY_ITEM_REF = ("file_id", "folder_id", "file_path", "folder_path")
_FOLDER_REF = ("folder_id", "destination_folder_id", "parent_folder_id")

# Commonly guessed argument names -> the real ones, in order of preference.
ARGUMENT_SYNONYMS: dict[str, tuple[str, ...]] = {
    **dict.fromkeys(
        (
            "path", "url", "file", "id", "file_url", "link", "fileId",
            "document_id", "doc_id", "spreadsheet", "spreadsheet_id",
        ),
        _ANY_ITEM_REF,
    ),
    **dict.fromkeys(("folder", "folder_url", "folder_path", "folderId"), _FOLDER_REF),
    **dict.fromkeys(("parent", "parent_id", "parent_folder_name"), ("parent_folder_id", "parent_folder")),
    **dict.fromkeys(
        ("destination", "destination_id", "destination_folder_name", "dest_folder_id"),
        ("destination_folder_id", "destination_folder"),
    ),
    "name": ("file_name", "folder_name", "title"),
    **dict.fromkeys(("q", "search", "term", "keywords", "search_query"), ("query",)),
    "text": ("query", "content"),
    **dict.fromkeys(("limit", "max", "count", "page_size", "top_k"), ("max_results",)),
    **dict.fromkeys(("user", "email_account", "account_email", "account_id"), ("account",)),
    "email": ("account",),
    **dict.fromkeys(("body", "data", "contents"), ("content",)),
    **dict.fromkeys(("new_title", "rename_to"), ("new_name",)),
    **dict.fromkeys(("destination_path", "save_path", "output_path", "download_path"), ("local_path",)),
    **dict.fromkeys(("max_length", "max_characters"), ("max_chars",)),
    **dict.fromkeys(("share_with", "email_address", "recipient"), ("email",)),
    "notify": ("send_notification",),
    "preview": ("dry_run",),
    "content": ("text",),
    "token": ("restore_token",),
}

_FOLDER_ID_HELP = "Folder ID from gdrive_search or gdrive_list_folder, or a pasted Google Drive folder URL."

# Create the MCP server
mcp = StrictFastMCP(
    "drive-mcp",
    instructions=(
        "Google Drive and Docs for every signed-in Google account. Use these "
        "gdrive_* tools when a task needs the user's Drive files; other Drive "
        "connectors may reach only one account. "
        + google_drive.google_accounts.describe_accounts()
        + " Pass `account` (an email) to pick one; the default is used otherwise. "
        "Every result names its account, and an item that is in the other "
        "account is answered with the exact call to make. file_id and folder_id "
        "also accept a pasted Google Drive/Docs/Sheets URL. Read and edit "
        "spreadsheet cells with the gsheets_* tools. The user's files are also "
        "kept in OneDrive, a separate store: when looking for a file or its "
        "latest version, search there too with onedrive_search."
    ),
    synonyms=ARGUMENT_SYNONYMS,
    argument_descriptions={
        "account": google_accounts.account_argument(),
        "file_id": (
            "Drive file ID (the ID: line of gdrive_search or gdrive_list_folder) "
            "or a pasted Google Drive/Docs/Sheets/Slides URL."
        ),
        "folder_id": (
            "Drive folder ID (the ID: of a folder line from gdrive_search or "
            'gdrive_list_folder), a pasted folder URL, or "root" for My Drive.'
        ),
        "destination_folder_id": _FOLDER_ID_HELP,
        "parent_folder_id": _FOLDER_ID_HELP,
    },
)

# Name and caller-set arguments of the gdrive_* tool now running (see _gdrive_tool).
_CURRENT_CALL: contextvars.ContextVar[tuple[str, dict[str, Any]] | None] = (
    contextvars.ContextVar("drive_mcp_current_call", default=None)
)


@dataclass
class ToolError:
    error_class: str
    message: str
    names_correction: dict[str, Any] | None = None
    suggested_tool_calls: list[dict[str, Any]] | None = None

    def to_envelope(self) -> dict[str, Any]:
        return {
            "status": "error",
            "error_class": self.error_class,
            "message": self.message,
            "names_correction": self.names_correction or {},
            "suggested_tool_calls": self.suggested_tool_calls or [],
        }


def _exception_envelope(exc: Exception) -> dict[str, Any]:
    if isinstance(exc, google_accounts.UnknownAccount):
        return _unknown_account_envelope(exc)
    if isinstance(exc, onedrive.OneDriveSignedOut):
        return _onedrive_signed_out_envelope()
    if isinstance(exc, google_drive.NotAFolder):
        return _not_a_folder_envelope(exc.item)
    return ToolError(error_class=type(exc).__name__, message=str(exc)).to_envelope()


def _chosen_account() -> str | None:
    """Email of the account the running gdrive_* call acts on (None if unknown)."""
    call = _CURRENT_CALL.get()
    try:
        return google_accounts.resolve(call[1].get("account") if call else None)
    except ValueError:
        return None


def _unknown_account_envelope(exc: google_accounts.UnknownAccount) -> dict[str, Any]:
    """The same call, once per account the caller may have meant; nothing runs."""
    call = _CURRENT_CALL.get()
    emails = exc.suggestions
    if len(emails) == 1:
        correction = f'Use "{emails[0]}".'
    else:
        correction = "Use one of: " + ", ".join(f'"{email}"' for email in emails) + "."
    return ToolError(
        error_class="UnknownAccount",
        message=str(exc),
        names_correction={"account": correction},
        suggested_tool_calls=(
            [{"name": call[0], "args": {**call[1], "account": email}} for email in emails]
            if call
            else []
        ),
    ).to_envelope()


def _onedrive_signed_out_envelope() -> dict[str, Any]:
    message = (
        "OneDrive is signed out, and only the user can sign it in again: "
        "onedrive_start_reauth gives a code for them to enter on a Microsoft sign-in "
        "page, then onedrive_complete_reauth finishes. Tell the user."
    )
    synced = onedrive.synced_folders()
    if synced:
        message += (
            " Meanwhile OneDrive's synced copy on this computer is at "
            f"{', '.join(str(path) for path in synced)}; read the files there."
        )
    return ToolError(error_class="OneDriveSignedOut", message=message).to_envelope()


def _not_a_folder_envelope(item: dict[str, Any]) -> dict[str, Any]:
    account = _chosen_account()
    return ToolError(
        error_class="NotAFolder",
        message=f"'{item.get('name')}' is a file ({_kind(item.get('mimeType', ''))}), not a folder.",
        names_correction={"folder_id": "Pass a folder ID; read this file with gdrive_read_file."},
        suggested_tool_calls=[
            {
                "name": "gdrive_read_file",
                "args": {"file_id": item["id"], **({"account": account} if account else {})},
            }
        ],
    ).to_envelope()


def _not_found_envelope(kind: str, value: str, discovery_tool: str) -> dict[str, Any]:
    return ToolError(
        error_class=f"{kind.title()}NotFound",
        message=f"{kind} not found: {value}",
        names_correction={kind: f"Run {discovery_tool} and use an exact returned name or ID."},
        suggested_tool_calls=[{"name": discovery_tool, "args": {"query": value}}],
    ).to_envelope()


def _id_not_found_envelope(kind: str, value: str, checked: list[str]) -> dict[str, Any]:
    return ToolError(
        error_class=f"{kind.title()}NotFound",
        message=(
            f"No {kind} with ID '{value}' in {' or '.join(checked)}. IDs come from the "
            "ID: lines of gdrive_search and gdrive_list_folder."
        ),
        names_correction={kind: "Check the ID, or find the item by name with gdrive_search."},
    ).to_envelope()


def _missing_ref_envelope(kind: str, names: tuple[str, str]) -> dict[str, Any]:
    name_arg, id_arg = names
    return ToolError(
        error_class="MissingReference",
        message=f"Provide {id_arg} (an ID or pasted Google URL) or {name_arg} (the exact name).",
        names_correction={
            id_arg: f"Pass the {kind}'s ID from gdrive_search or gdrive_list_folder, or a pasted URL."
        },
    ).to_envelope()


def _make_restore_token(payload: dict[str, Any]) -> str:
    token_payload = {"version": 1, **payload}
    raw = json.dumps(token_payload, separators=(",", ":"), sort_keys=True).encode("utf-8")
    return base64.urlsafe_b64encode(raw).decode("ascii")


def _parse_restore_token(restore_token: str) -> dict[str, Any]:
    try:
        raw = base64.urlsafe_b64decode(restore_token.encode("ascii"))
        payload = json.loads(raw.decode("utf-8"))
    except Exception as exc:
        raise ValueError("Invalid restore_token") from exc
    if not isinstance(payload, dict) or payload.get("version") != 1:
        raise ValueError("Invalid restore_token")
    return payload


def _gdrive_tool(fn: Callable[..., Any]) -> Callable[..., Any]:
    """Make a gdrive_* tool state its account and remember its call.

    Text results gain a first line `Account: <email>`; dict results gain
    `"account": <email>`. While the tool runs, `_CURRENT_CALL` holds its name
    and the arguments the caller set (those differing from their defaults), so
    a lookup that finds the item in another account can return the exact call.
    """
    signature = inspect.signature(fn)

    @functools.wraps(fn)
    def wrapper(*args: Any, **kwargs: Any) -> Any:
        bound = signature.bind(*args, **kwargs)
        bound.apply_defaults()
        given = {
            name: value
            for name, value in bound.arguments.items()
            if value != signature.parameters[name].default
        }
        token = _CURRENT_CALL.set((fn.__name__, given))
        try:
            result = fn(*args, **kwargs)
        finally:
            _CURRENT_CALL.reset(token)
        return _state_account(result, bound.arguments.get("account"))

    return wrapper


def _state_account(result: Any, account: str | None) -> Any:
    try:
        email = google_accounts.resolve(account)
    except Exception:
        # Unknown account: the tool's own error already names the valid ones.
        return result
    if isinstance(result, str):
        return f"Account: {email}\n\n{result}"
    if isinstance(result, dict):
        result.setdefault("account", email)
    return result


def _format_call(name: str, args: dict[str, Any]) -> str:
    """Render a call as text, e.g. gdrive_search(query="x", account="a@b.com")."""
    rendered = ", ".join(
        f"{key}={json.dumps(value, ensure_ascii=False) if isinstance(value, str) else repr(value)}"
        for key, value in args.items()
    )
    return f"{name}({rendered})"


def _in_other_account_envelope(what: str, chosen: str, other: str) -> dict[str, Any]:
    call = _CURRENT_CALL.get()
    envelope = ToolError(
        error_class="InOtherAccount",
        message=f"{what} is not in {chosen}; it is in {other}.",
        names_correction={"account": f'Pass account="{other}".'},
        suggested_tool_calls=(
            [{"name": call[0], "args": {**call[1], "account": other}}] if call else []
        ),
    ).to_envelope()
    envelope["account"] = chosen
    return envelope


def _lookup_miss(
    kind: str,
    value: str,
    account: str | None,
    lookup: Callable[[Any], dict[str, Any] | None],
    *,
    by_id: bool = False,
    found_elsewhere: Callable[[str, dict[str, Any]], dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Envelope for an item the chosen account does not have.

    Repeats the same read-only lookup in every other account: a hit there is an
    InOtherAccount redirect (or `found_elsewhere`'s envelope); otherwise the
    not-found envelope names the accounts checked.
    """
    chosen = google_accounts.resolve(account)
    checked = [chosen]
    unchecked: list[str] = []
    for other in google_accounts.other_accounts(chosen):
        try:
            found = lookup(google_drive.authenticate(other))
        except Exception as exc:
            unchecked.append(f"{other} ({exc})")
            continue
        if found:
            if found_elsewhere:
                return found_elsewhere(other, found)
            return _in_other_account_envelope(f"{kind} '{value}'", chosen, other)
        checked.append(other)
    if by_id:
        envelope = _id_not_found_envelope(kind, value, checked)
    else:
        envelope = _not_found_envelope(kind, value, "gdrive_search")
        envelope["message"] += f". Checked {' and '.join(checked)}."
    if unchecked:
        envelope["message"] += f" Could not check {', '.join(unchecked)}."
    return envelope


def _resolve_file_or_error(
    service,
    *,
    file_name: str | None = None,
    file_id: str | None = None,
    account: str | None = None,
) -> tuple[dict[str, Any] | None, dict[str, Any] | None]:
    if file_name and not file_id and google_drive.is_google_url(file_name):
        file_id, file_name = file_name, None  # a pasted link names the item by ID
    if not file_name and not file_id:
        return None, _missing_ref_envelope("file", ("file_name", "file_id"))
    try:
        info = google_drive.resolve_file(service, file_name=file_name, file_id=file_id)
    except ValueError as exc:
        return None, _exception_envelope(exc)
    if not info:
        return None, _lookup_miss(
            "file",
            file_id or file_name or "",
            account,
            lambda other: google_drive.resolve_file(
                other, file_name=file_name, file_id=file_id
            ),
            by_id=bool(file_id),
        )
    return info, None


def _resolve_folder_or_error(
    service,
    *,
    folder_name: str | None = None,
    folder_id: str | None = None,
    required: bool = True,
    account: str | None = None,
    names: tuple[str, str] = ("folder_name", "folder_id"),
    moving: dict[str, Any] | None = None,
) -> tuple[dict[str, Any] | None, dict[str, Any] | None]:
    """Resolve a folder in the chosen account.

    `names` are the calling tool's own arguments for the folder; `moving` is the
    item a move or copy would put there, which turns a folder found only in
    another account into a CrossAccountDestination error instead of a redirect.
    """
    if folder_name and not folder_id and google_drive.is_google_url(folder_name):
        folder_id, folder_name = folder_name, None
    if not folder_name and not folder_id:
        if required:
            return None, _missing_ref_envelope("folder", names)
        return None, None
    try:
        info = google_drive.resolve_folder(
            service,
            folder_name=folder_name,
            folder_id=folder_id,
        )
    except ValueError as exc:
        return None, _exception_envelope(exc)
    if not info:
        return None, _lookup_miss(
            "folder",
            folder_id or folder_name or "",
            account,
            lambda other: google_drive.resolve_folder(
                other, folder_name=folder_name, folder_id=folder_id
            ),
            by_id=bool(folder_id),
            found_elsewhere=(
                (lambda other, folder: _cross_account_envelope(moving, folder, account, other, names))
                if moving
                else None
            ),
        )
    return info, None


def _cross_account_envelope(
    item: dict[str, Any],
    folder: dict[str, Any],
    account: str | None,
    other: str,
    names: tuple[str, str],
) -> dict[str, Any]:
    """A move/copy whose destination folder is only in another account: say so once."""
    chosen = google_accounts.resolve(account)
    call = _CURRENT_CALL.get()
    verb = "copy" if call and call[0] == "gdrive_copy" else "move"
    envelope = ToolError(
        error_class="CrossAccountDestination",
        message=(
            f"'{item.get('name')}' is in {chosen}, but folder '{folder.get('name')}' is in "
            f"{other}. Drive cannot {verb} an item between accounts here. Pick a folder "
            f"in {chosen}, or share the item with {other} (gdrive_share) and then run "
            f'gdrive_copy with account="{other}".'
        ),
        names_correction={names[1]: f"Pick a folder in {chosen}."},
        suggested_tool_calls=[
            {"name": "gdrive_search", "args": {"query": folder.get("name", ""), "account": chosen}},
            {
                "name": "gdrive_share",
                "args": {
                    "file_id": item["id"],
                    "email": other,
                    "role": "reader",
                    "dry_run": True,
                    "account": chosen,
                },
            },
        ],
    ).to_envelope()
    envelope["account"] = chosen
    return envelope


def _empty_folder_reply(
    label: str,
    account: str | None,
    *,
    folder_name: str | None,
    folder_id: str | None,
) -> str:
    """Say a folder is empty; for a folder named (or My Drive root), check the other accounts."""
    reply = f"Folder '{label}' is empty."
    if folder_id and google_drive.normalize_id(folder_id) != "root":
        return reply  # an ID names one item, so another account has nothing different
    call = _CURRENT_CALL.get()
    checked = []
    for other in google_accounts.other_accounts(account):
        try:
            service = google_drive.authenticate(other)
            folder = google_drive.resolve_folder(
                service, folder_name=folder_name, folder_id=folder_id
            )
            count = len(google_drive.list_files_in_folder(service, folder["id"])) if folder else 0
        except Exception:
            continue
        if count and call:
            return (
                f"{reply}\n{other} has a folder '{folder['name']}' with {count} items: "
                f"call {_format_call(call[0], {**call[1], 'account': other})}."
            )
        checked.append(other)
    if checked:
        reply += f" {' and '.join(checked)} has no non-empty folder by that name either."
    return reply


def _onedrive_hint(query: str) -> str | None:
    """Point at OneDrive only where it can answer: signed in, or its synced copy."""
    try:
        if onedrive.is_signed_in():
            return (
                "- Some files live in OneDrive, not Google Drive: "
                f"{_format_call('onedrive_search', {'query': query})}."
            )
    except Exception:
        pass
    synced = onedrive.synced_folders()
    if synced:
        return (
            "- Some files live in OneDrive, which is signed out (only the user can sign it "
            f"in again); its synced copy on this computer is at {', '.join(str(p) for p in synced)}."
        )
    return None


def _onedrive_match_note(query: str) -> str:
    """Say when OneDrive, a separate store, also holds files matching a Drive search."""
    try:
        if not (onedrive.is_signed_in() and onedrive.search_files(query, 1)):
            return ""
    except Exception:
        return ""
    return (
        "\n\nOneDrive also has files matching these words, and may hold a newer "
        f"copy: call {_format_call('onedrive_search', {'query': query})}."
    )


def _empty_search_reply(query: str, max_results: int, account: str | None) -> str:
    """Name the accounts searched and the next call to make."""
    chosen = google_accounts.resolve(account)
    searched = [chosen]
    notes: list[str] = []
    for other in google_accounts.other_accounts(chosen):
        try:
            hits = google_drive.search_files(google_drive.authenticate(other), query, max_results)
        except Exception as exc:
            notes.append(f"{other} could not be searched: {exc}")
            continue
        if hits:
            args: dict[str, Any] = {"query": query}
            if max_results != 20:
                args["max_results"] = max_results
            args["account"] = other
            count = f"{len(hits)}+" if len(hits) >= max_results else str(len(hits))
            noun = "file" if count == "1" else "files"
            return (
                f"No files found matching '{query}' in {chosen} (file names and contents).\n"
                f"{other} has {count} matching {noun}: call {_format_call('gdrive_search', args)}."
            )
        searched.append(other)
    onedrive_hint = _onedrive_hint(query)
    return "\n".join(
        [
            f"No files found matching '{query}' in {' or '.join(searched)} "
            "(file names and contents).",
            *notes,
            "Next steps:",
            "- Try fewer or different words; every word must match.",
            '- Browse folders with gdrive_list_folder (folder_id="root" is My Drive).',
            *([onedrive_hint] if onedrive_hint else []),
        ]
    )


def _other_account_name_hint(query: str, max_results: int, account: str | None) -> str:
    """Point at another account that has files named for the query."""
    for other in google_accounts.other_accounts(account):
        try:
            named = google_drive.search_names(google_drive.authenticate(other), query, 20)
        except Exception:
            continue
        if named:
            args: dict[str, Any] = {"query": query}
            if max_results != 20:
                args["max_results"] = max_results
            args["account"] = other
            count = "20+" if len(named) >= 20 else str(len(named))
            noun = "file" if count == "1" else "files"
            return (
                f"\n\nNo file name here holds all of these words. {other} has {count} "
                f"{noun} named for them: call {_format_call('gdrive_search', args)}."
            )
    return ""


_KINDS = {
    google_drive.GOOGLE_DOC_MIME: "Google Doc",
    google_drive.GOOGLE_SHEET_MIME: "Google Sheet",
    google_drive.GOOGLE_SLIDES_MIME: "Google Slides",
    google_drive.GOOGLE_FOLDER_MIME: "folder",
    google_drive.GOOGLE_SHORTCUT_MIME: "shortcut",
    "application/pdf": "PDF",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": "Word document",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": "Excel workbook",
    "application/vnd.openxmlformats-officedocument.presentationml.presentation": "PowerPoint deck",
}


def _kind(mime_type: str) -> str:
    return _KINDS.get(mime_type, mime_type)


def _format_file_lines(
    files: list[dict[str, Any]], *, use_path: bool = False, links: bool = True
) -> str:
    lines: list[str] = []
    for f in files:
        icon = "📁" if f.get("mimeType") == google_drive.GOOGLE_FOLDER_MIME else "📄"
        label = f.get("path") if use_path else f.get("name")
        lines.append(f"{icon} {label}")
        if f.get("id"):
            lines.append(f"   ID: {f['id']}")
        if f.get("modifiedTime"):
            lines.append(f"   Modified: {f['modifiedTime']}")
        if links and f.get("webViewLink"):
            lines.append(f"   Link: {f['webViewLink']}")
        if f.get("match"):
            lines.append(f"   Match: {f['match']}")
        if f.get("mimeType") == google_drive.GOOGLE_SHEET_MIME and f.get("id"):
            lines.append(f'   Sheets: pass spreadsheet="{f["id"]}" to the gsheets_* tools')
    return "\n".join(lines)


# A recursive listing longer than this answers with a per-subfolder summary instead.
_MAX_RECURSIVE_FILES = 200


def _recursive_summary(
    service,
    folder: dict[str, Any],
    files: list[dict[str, Any]],
    query: str | None,
    account: str | None,
) -> str:
    """Files per first-level subfolder, with IDs, and how to narrow the listing."""
    counts = Counter(f["path"].split("/", 1)[0] if "/" in f["path"] else "" for f in files)
    loose = counts.pop("", 0)
    subfolder_ids = {
        item["name"]: item["id"]
        for item in google_drive.list_files_in_folder(service, folder["id"])
        if item.get("mimeType") == google_drive.GOOGLE_FOLDER_MIME
    }
    matching = f"files whose path holds '{query}'" if query else "files"
    lines = [
        f"'{folder['name']}' holds {len(files)} {matching}, more than the "
        f"{_MAX_RECURSIVE_FILES} listed at once. Files per subfolder:",
        "",
    ]
    for name, count in sorted(counts.items()):
        lines.append(f"📁 {name} ({count} files)")
        if name in subfolder_ids:
            lines.append(f"   ID: {subfolder_ids[name]}")
    if loose:
        lines.append(f"📄 {loose} files directly in '{folder['name']}'")
    account_arg = {"account": account} if account else {}
    narrow = _format_call(
        "gdrive_list_folder_recursive",
        {"folder_id": folder["id"], "query": query or "words from the file names", **account_arg},
    )
    lines += [
        "",
        f"Narrow it: {narrow} lists only paths holding those words, or pass one "
        "subfolder ID above as folder_id.",
    ]
    return "\n".join(lines)


def _follow_shortcut_or_error(
    service, item: dict[str, Any], account: str
) -> tuple[dict[str, Any] | None, dict[str, Any] | None]:
    """The shortcut's target (read-only use), or an error when it is gone."""
    target = google_drive.follow_shortcut(service, item)
    if target is not None:
        return target, None
    return None, ToolError(
        error_class="ShortcutTargetMissing",
        message=f"'{item.get('name')}' is a shortcut whose target is gone or not shared with {account}.",
        names_correction={"file_id": "Find the original file with gdrive_search."},
        suggested_tool_calls=[
            {"name": "gdrive_search", "args": {"query": item.get("name", ""), "account": account}}
        ],
    ).to_envelope()


def _is_a_folder_envelope(item: dict[str, Any], account: str) -> dict[str, Any]:
    via = " (reached through a shortcut)" if item.get("shortcut") else ""
    return ToolError(
        error_class="IsAFolder",
        message=f"'{item.get('name')}' is a folder{via}; list it instead of reading it.",
        names_correction={"file_id": "This ID is a folder; pass it to gdrive_list_folder."},
        suggested_tool_calls=[
            {"name": "gdrive_list_folder", "args": {"folder_id": item["id"], "account": account}}
        ],
    ).to_envelope()


def _unsupported_file_envelope(
    item: dict[str, Any], account: str, exc: UnsupportedFileType
) -> dict[str, Any]:
    return ToolError(
        error_class="UnsupportedFileType",
        message=f"{exc} Download it to work with the file itself.",
        names_correction={"file_id": "Use gdrive_download_file for this file type."},
        suggested_tool_calls=[
            {
                "name": "gdrive_download_file",
                "args": {"file_id": item["id"], "local_path": "/tmp", "account": account},
            }
        ],
    ).to_envelope()


def _read_header(service, item: dict[str, Any], account: str, by_name: str | None) -> str:
    """Which file was read, other files with the same name, and the Sheet first-tab note."""
    line = f"File: {item.get('name')} (ID {item['id']}, {_kind(item.get('mimeType', ''))})"
    if item.get("shortcut"):
        line += f", opened through the shortcut '{item['shortcut']['name']}'"
    lines = [line]
    if by_name:
        skip = {item["id"], (item.get("shortcut") or {}).get("id")}
        others = [
            other
            for other in google_drive.find_files_by_name(service, by_name, limit=5)
            if other["id"] not in skip
        ]
        if others:
            def where(entry: dict[str, Any]) -> str:
                return google_drive.get_parent_folder_name(service, entry) or "no folder"

            listed = "; ".join(
                f"ID {other['id']} in '{where(other)}' ({_kind(other.get('mimeType', ''))})"
                for other in others
            )
            lines.append(
                f"Note: {len(others) + 1} files are named '{by_name}'. This one is in "
                f"'{where(item)}'. Others: {listed}. Pass file_id to choose."
            )
    if item.get("mimeType") == google_drive.GOOGLE_SHEET_MIME:
        call = _format_call("gsheets_list_tabs", {"spreadsheet": item["id"], "account": account})
        lines.append(f"Google Sheet: first tab only, as CSV. Other tabs and cell ranges: {call}.")
    return "\n".join(lines)


def _truncate(text: str, max_chars: int, item: dict[str, Any], account: str) -> str:
    """Cut text at max_chars, saying how to get the rest."""
    if len(text) <= max_chars:
        return text
    download = _format_call(
        "gdrive_download_file", {"file_id": item["id"], "local_path": "/tmp", "account": account}
    )
    return (
        f"{text[:max_chars]}\n\n... [truncated at {max_chars:,} of {len(text):,} characters. "
        f"For all of it call again with max_chars={len(text)}, or save the file with {download}.]"
    )


_SHARE_ROLES = ("reader", "commenter", "writer")
# Role names people use for Drive's roles; offered as a correction, never applied.
_ROLE_CORRECTIONS = {
    "editor": "writer",
    "edit": "writer",
    "write": "writer",
    "viewer": "reader",
    "view": "reader",
    "read": "reader",
    "comment": "commenter",
}


def _invalid_role_envelope(role: str) -> dict[str, Any]:
    meant = _ROLE_CORRECTIONS.get(role.strip().lower())
    call = _CURRENT_CALL.get()
    return ToolError(
        error_class="InvalidRole",
        message=f"Drive has no sharing role '{role}'. Roles: {', '.join(_SHARE_ROLES)}.",
        names_correction={
            "role": f'Use "{meant}" (Drive\'s name for it).' if meant else "Use reader, commenter or writer."
        },
        suggested_tool_calls=(
            [{"name": call[0], "args": {**call[1], "role": meant}}] if meant and call else []
        ),
    ).to_envelope()


# =============================================================================
# GOOGLE DRIVE TOOLS
# =============================================================================

@mcp.tool()
def gdrive_list_accounts() -> dict:
    """
    List the Google accounts this server can act on.

    Every gdrive_* tool takes an optional `account` email; the account marked
    default is used when it is omitted. The signed-in accounts are also named in
    the server instructions and in every tool's `account` description, so this
    call is rarely needed.

    Sibling tools: gdrive_list_folder and gdrive_list_shared_drives list the
    contents of one account's Drive.
    """
    try:
        return {"status": "ok", "accounts": google_drive.list_accounts()}
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
@_gdrive_tool
def gdrive_list_folder(
    folder_name: str | None = None,
    folder_id: str | None = None,
    account: str | None = None,
) -> str | dict:
    """
    List files in a Google Drive folder by name or folder_id.

    Args:
        folder_name: Name of the folder to list (e.g., "Stock Investor Accelerator")
        folder_id: Optional stable folder ID from gdrive_search, or a pasted Drive
            folder URL (preferred when known); "root" is My Drive
        account: Google account email; default account when omitted

    Discovery: use gdrive_search first when the exact folder_name/folder_id is unknown.

    Sibling tools: use gdrive_list_folder_recursive to include subfolders and
    gdrive_read_file to read a discovered file.
    """
    try:
        service = google_drive.authenticate(account)
        folder, error = _resolve_folder_or_error(
            service,
            folder_name=folder_name,
            folder_id=folder_id,
            account=account,
        )
        if error:
            return error

        files = google_drive.list_files_in_folder(service, folder["id"])
        label = folder["name"]
        if not files:
            return _empty_folder_reply(
                label, account, folder_name=folder_name, folder_id=folder_id
            )

        return f"Files in '{label}' ({len(files)}):\n\n{_format_file_lines(files)}"
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
@_gdrive_tool
def gdrive_list_folder_recursive(
    folder_name: str | None = None,
    folder_id: str | None = None,
    account: str | None = None,
    query: str | None = None,
) -> str | dict:
    """
    Recursively list all files in a Google Drive folder and its subfolders.

    Each file is listed by its path below the folder, with ID and modified time.
    With `query`, only files whose path (subfolder names and file name) holds
    every word are listed, e.g. query="worksheet" finds the worksheets inside a
    course folder's module subfolders. More than 200 files are answered with the
    file count per subfolder and the call to narrow the listing.

    Args:
        folder_name: Name of the folder to list (e.g., "Stock Investor Accelerator")
        folder_id: Optional stable folder ID from gdrive_search, or a pasted Drive
            folder URL (preferred when known); "root" is My Drive
        account: Google account email; default account when omitted
        query: Optional words every listed path must hold, any order, singular or
            plural (e.g. "worksheet")

    Discovery: use gdrive_search first when the exact folder_name/folder_id is unknown.

    Use this for: finding files by name inside one folder tree.
    Not for: searching all of Drive or file contents — see `gdrive_search`.

    Sibling tools: use gdrive_list_folder for a shallow listing and
    gdrive_read_file to read a discovered file.
    """
    try:
        service = google_drive.authenticate(account)
        folder, error = _resolve_folder_or_error(
            service,
            folder_name=folder_name,
            folder_id=folder_id,
            account=account,
        )
        if error:
            return error

        files = google_drive.list_files_recursive(service, folder["id"])
        label = folder["name"]
        if not files:
            return _empty_folder_reply(
                label, account, folder_name=folder_name, folder_id=folder_id
            )

        total = len(files)
        if query:
            words = google_drive.search_words(query)
            files = [f for f in files if google_drive.path_matches(f["path"], words)]
            if not files:
                return (
                    f"No file under '{label}' has a path holding '{query}' "
                    f"({total} files checked). Try fewer words, or search names and "
                    "contents everywhere with gdrive_search."
                )
        if len(files) > _MAX_RECURSIVE_FILES:
            return _recursive_summary(service, folder, files, query, account)

        heading = (
            f"Files under '{label}' whose path holds '{query}' ({len(files)} of {total} files)"
            if query
            else f"All files in '{label}' ({total} files)"
        )
        return f"{heading}:\n\n{_format_file_lines(files, use_path=True, links=False)}"
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
@_gdrive_tool
def gdrive_search(
    query: str,
    max_results: int = 20,
    account: str | None = None,
) -> str | dict:
    """
    Search Google Drive file names and file contents (includes Shared Drives).

    The words of `query` match in any order. Files whose names hold every word
    come first (`Match: name`; an exact name, then folders, then the newest),
    then a few whose names hold most of them (`Match: name (3 of 4 words)`),
    then files whose contents hold every word (`Match: content`). Singular and
    plural name words both match; filler words ("the", "for", "folder", ...) and
    possessives ("Henry's") are ignored when other words remain. A pasted Google
    link is answered with the item it names. A Google Sheets hit also says the
    next call: pass spreadsheet="<ID>" to the gsheets_* tools. When no file name
    holds every word, the reply says whether another account has one; when
    nothing matches, it names the accounts searched and what to try next.

    Args:
        query: Words to find in file names or contents, e.g. "course worksheet"
        max_results: Maximum number of results to return (default: 20)
        account: Google account email; default account when omitted

    Sibling tools: use gdrive_read_file with a returned ID to read a hit,
    gdrive_list_folder_recursive with query= to find files inside one folder,
    and gdrive_list_folder to browse when the words are unknown.
    """
    try:
        service = google_drive.authenticate(account)
        if google_drive.is_google_url(query):
            return _search_by_link(service, query, account)
        files = google_drive.search_files(service, query, max_results)

        if not files:
            return _empty_search_reply(query, max_results, account)

        hint = ""
        if all(f.get("match", "name") != "name" for f in files):
            hint = _other_account_name_hint(query, max_results, account)
        return (
            f"Search results for '{query}' ({len(files)} files):\n\n"
            f"{_format_file_lines(files)}{hint}{_onedrive_match_note(query)}"
        )
    except Exception as e:
        return _exception_envelope(e)


def _search_by_link(service, link: str, account: str | None) -> str | dict:
    """A pasted Google link as a search: the item it names, or the redirect to its account."""
    item, error = _resolve_file_or_error(service, file_id=link, account=account)
    if error:
        return error
    account_arg = {"account": account} if account else {}
    if item.get("mimeType") == google_drive.GOOGLE_FOLDER_MIME:
        next_call = _format_call("gdrive_list_folder", {"folder_id": item["id"], **account_arg})
    else:
        next_call = _format_call("gdrive_read_file", {"file_id": item["id"], **account_arg})
    return (
        f"Search results for '{link}' (1 file):\n\n"
        f"{_format_file_lines([{**item, 'match': 'link'}])}\n\n"
        f"The link names this item; open it with {next_call}."
    )


@mcp.tool()
@_gdrive_tool
def gdrive_list_shared_drives(
    max_results: int = 20,
    account: str | None = None,
) -> str | dict:
    """
    List Shared Drives visible to the authenticated Google account.

    Args:
        max_results: Maximum number of Shared Drives to return (default: 20)
        account: Google account email; default account when omitted

    Sibling tools: use gdrive_search / gdrive_list_folder with folder_id values
    discovered inside a Shared Drive.
    """
    try:
        service = google_drive.authenticate(account)
        drives = google_drive.list_shared_drives(service, max_results)
        if not drives:
            return "No Shared Drives found."

        lines = [f"Shared Drives ({len(drives)}):\n"]
        for drive in drives:
            lines.append(f"📁 {drive['name']}")
            lines.append(f"   ID: {drive['id']}")
        return "\n".join(lines)
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
@_gdrive_tool
def gdrive_read_file(
    file_name: str | None = None,
    max_chars: int = 100000,
    file_id: str | None = None,
    account: str | None = None,
) -> str | dict:
    """
    Read the contents of a file from Google Drive.

    Supports:
    - Google Docs and Slides (exported as plain text)
    - Google Sheets (the first tab only, as CSV; use the gsheets_* tools for
      other tabs and cell ranges)
    - PDFs and Office files (.docx, .xlsx, .pptx), text extracted
    - Text files (.txt, .md, .csv, .json, etc.)

    The reply starts with a `File:` line naming the file read (name, ID, type),
    and says when other files have the same name. A shortcut is followed to its
    target. A folder, an image or another binary file is answered with the call
    that fits it (gdrive_list_folder, gdrive_download_file).

    Args:
        file_name: Name of the file to read (e.g., "My Document" or "report.pdf")
        max_chars: Maximum characters to return (default: 100000)
        file_id: Optional stable file ID from gdrive_search, or a pasted Google
            Docs/Sheets/Slides/Drive URL (preferred when known)
        account: Google account email; default account when omitted

    Discovery: use gdrive_search, gdrive_list_folder, or
    gdrive_list_folder_recursive first to find the exact file_name or file_id.

    Use this for: the text of a Doc, Slides deck, PDF, Office or text file, or
    the first tab of a Sheet.
    Not for: Sheet tabs or cell ranges — use gsheets_read_range; saving a file
    or reading a binary one — see `gdrive_download_file`.

    Sibling tools: gdrive_search finds the file_id; gdrive_list_folder lists a folder.
    """
    try:
        service = google_drive.authenticate(account)
        email = google_accounts.resolve(account)
        file_info, error = _resolve_file_or_error(
            service,
            file_name=file_name,
            file_id=file_id,
            account=account,
        )
        if error:
            return error
        target, error = _follow_shortcut_or_error(service, file_info, email)
        if error:
            return error
        if target["mimeType"] == google_drive.GOOGLE_FOLDER_MIME:
            return _is_a_folder_envelope(target, email)
        try:
            text = google_drive.read_file_content(
                service, target["id"], target["mimeType"], target.get("name", "")
            )
        except UnsupportedFileType as exc:
            return _unsupported_file_envelope(target, email, exc)
        by_name = file_name if file_name and not file_id and not google_drive.is_google_url(file_name) else None
        header = _read_header(service, target, email, by_name)
        return f"{header}\n\n{_truncate(text, max_chars, target, email)}"
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
@_gdrive_tool
def gdrive_download_file(
    local_path: str,
    file_name: str | None = None,
    file_id: str | None = None,
    dry_run: bool = False,
    account: str | None = None,
) -> str | dict:
    """
    Download a Google Drive file to a local filesystem path.

    Google Docs/Sheets/Slides are exported to Office formats (.docx/.xlsx/.pptx).
    Other files are downloaded in their native binary form.

    Discovery: use gdrive_search or gdrive_list_folder first to obtain
    `file_name` / `file_id` values.

    Use this for: saving a Drive file locally for offline/binary use.
    Not for: reading text content in-chat — see `gdrive_read_file`.

    A shortcut is followed to its target; a folder is answered with the
    gdrive_list_folder call instead.

    Args:
        local_path: Destination file path, or directory to download into
        file_name: Name of the file to download
        file_id: Optional stable file ID or pasted Google URL (preferred when known)
        dry_run: Preview the download without writing bytes
        account: Google account email; default account when omitted
    """
    try:
        service = google_drive.authenticate(account)
        email = google_accounts.resolve(account)
        found, error = _resolve_file_or_error(
            service,
            file_name=file_name,
            file_id=file_id,
            account=account,
        )
        if error:
            return error
        file_info, error = _follow_shortcut_or_error(service, found, email)
        if error:
            return error
        if file_info["mimeType"] == google_drive.GOOGLE_FOLDER_MIME:
            return _is_a_folder_envelope(file_info, email)

        if dry_run:
            return {
                "dry_run": True,
                "would_download": file_info["name"],
                "file_id": file_info["id"],
                "mime_type": file_info["mimeType"],
                "local_path": local_path,
            }

        result = google_drive.download_file_to_path(
            service,
            file_info["id"],
            file_info["mimeType"],
            local_path,
            file_name=file_info["name"],
        )
        return {
            "status": "ok",
            "message": f"Downloaded '{file_info['name']}' to '{result['local_path']}'",
            "file_id": file_info["id"],
            "name": file_info["name"],
            **result,
        }
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
@_gdrive_tool
def gdrive_rename(
    file_name: str | None = None,
    new_name: str | None = None,
    dry_run: bool = False,
    file_id: str | None = None,
    account: str | None = None,
) -> str | dict:
    """
    Rename a file in Google Drive.

    Discovery: run `gdrive_list_folder` or `gdrive_search` first to obtain
    `file_name` / `file_id` values.

    Use this for: renaming files in place.
    Not for: moving a file to a different folder — see `gdrive_move`.

    Use dry_run=True to preview the change without committing.

    Args:
        file_name: Current name of the file to rename
        new_name: New name for the file
        dry_run: Preview the rename without committing it
        file_id: Optional stable file ID or pasted Google URL (preferred when known)
        account: Google account email; default account when omitted
    """
    try:
        if not new_name:
            return ToolError(
                error_class="MissingArgument",
                message="new_name is required",
                names_correction={"new_name": "Provide the destination file name."},
                suggested_tool_calls=[],
            ).to_envelope()
        service = google_drive.authenticate(account)
        file_info, error = _resolve_file_or_error(
            service,
            file_name=file_name,
            file_id=file_id,
            account=account,
        )
        if error:
            return error
        current_name = file_info.get("name") or file_name or file_id
        if dry_run:
            current_parent = google_drive.get_parent_folder_name(service, file_info)
            return {
                "dry_run": True,
                "would_rename": current_name,
                "to": new_name,
                "current_id": file_info["id"],
                "current_parent": current_parent,
            }
        result = google_drive.rename_file(service, file_info["id"], new_name)
        restore_token = _make_restore_token(
            {
                "operation": "gdrive_rename",
                "file_id": file_info["id"],
                "restore_name": current_name,
                "current_name": result["name"],
                "account": google_accounts.resolve(account),
            }
        )
        return {
            "status": "ok",
            "message": f"Renamed '{current_name}' to '{result['name']}'",
            "file_id": result["id"],
            "name": result["name"],
            "restore_token": restore_token,
            "undo_tool": "gdrive_undo",
        }
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
@_gdrive_tool
def gdrive_move(
    file_name: str | None = None,
    destination_folder: str | None = None,
    dry_run: bool = False,
    file_id: str | None = None,
    destination_folder_id: str | None = None,
    account: str | None = None,
) -> str | dict:
    """
    Move a file to a different folder in Google Drive.

    Discovery: run `gdrive_list_folder` or `gdrive_search` first to obtain
    `file_name` / `file_id` and destination folder values.

    Use this for: moving files between folders.
    Not for: renaming a file in place — see `gdrive_rename`.

    Use dry_run=True to preview the change without committing.

    Args:
        file_name: Name of the file to move
        destination_folder: Name of the destination folder
        dry_run: Preview the move without committing it
        file_id: Optional stable file ID or pasted Google URL (preferred when known)
        destination_folder_id: Optional stable destination folder ID or pasted folder URL
        account: Google account email; default account when omitted
    """
    try:
        service = google_drive.authenticate(account)
        file_info, error = _resolve_file_or_error(
            service,
            file_name=file_name,
            file_id=file_id,
            account=account,
        )
        if error:
            return error

        folder, folder_error = _resolve_folder_or_error(
            service,
            folder_name=destination_folder,
            folder_id=destination_folder_id,
            account=account,
            names=("destination_folder", "destination_folder_id"),
            moving=file_info,
        )
        if folder_error:
            return folder_error

        if dry_run:
            current_parent = google_drive.get_parent_folder_name(service, file_info)
            return {
                "dry_run": True,
                "would_move": file_info.get("name") or file_name or file_id,
                "from": current_parent,
                "to": folder["name"],
                "to_id": folder["id"],
                "current_id": file_info["id"],
            }

        result = google_drive.move_file(service, file_info["id"], folder["id"])
        restore_token = _make_restore_token(
            {
                "operation": "gdrive_move",
                "file_id": file_info["id"],
                "restore_parent_ids": file_info.get("parents") or [],
                "destination_parent_id": folder["id"],
                "destination_folder": folder["name"],
                "file_name": result["name"],
                "account": google_accounts.resolve(account),
            }
        )
        return {
            "status": "ok",
            "message": f"Moved '{result['name']}' to '{folder['name']}'",
            "file_id": result["id"],
            "name": result["name"],
            "parents": result.get("parents", []),
            "restore_token": restore_token,
            "undo_tool": "gdrive_undo",
        }
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
@_gdrive_tool
def gdrive_create_folder(
    folder_name: str,
    parent_folder: str | None = None,
    parent_folder_id: str | None = None,
    exist_ok: bool = False,
    dry_run: bool = False,
    account: str | None = None,
) -> str | dict:
    """
    Create a folder in Google Drive.

    Discovery: run `gdrive_search` or `gdrive_list_folder` first to obtain
    parent folder name/ID values when nesting under an existing folder.

    Use this for: creating a new folder (optionally under a parent).
    Not for: creating a Google Doc — see `gdrive_create_doc`.
    Not for: renaming an existing folder — see `gdrive_rename`.
    Not for: moving an existing folder — see `gdrive_move`.

    Use dry_run=True to preview the change without committing.
    Use exist_ok=True to return an existing same-named child folder instead of erroring.

    Args:
        folder_name: Name of the folder to create
        parent_folder: Optional parent folder name (defaults to My Drive root)
        parent_folder_id: Optional stable parent folder ID or pasted folder URL
        exist_ok: If a matching folder already exists under the parent, return it
        dry_run: Preview the create without committing it
        account: Google account email; default account when omitted
    """
    try:
        service = google_drive.authenticate(account)
        parent, parent_error = _resolve_folder_or_error(
            service,
            folder_name=parent_folder,
            folder_id=parent_folder_id,
            account=account,
            required=False,
        )
        if parent_error:
            return parent_error

        parent_id = parent["id"] if parent else None
        parent_label = parent["name"] if parent else "My Drive root"
        existing = google_drive.find_child_folder(service, folder_name, parent_id)

        if dry_run:
            return {
                "dry_run": True,
                "would_create": folder_name,
                "parent_folder": parent_label,
                "already_exists": bool(existing),
                "existing_id": existing["id"] if existing else None,
                "exist_ok": exist_ok,
            }

        if existing:
            if exist_ok:
                return {
                    "status": "ok",
                    "created": False,
                    "message": (
                        f"Folder '{folder_name}' already exists under '{parent_label}'"
                    ),
                    "file_id": existing["id"],
                    "name": existing["name"],
                    "parents": existing.get("parents", []),
                    "webViewLink": existing.get("webViewLink", ""),
                }
            return ToolError(
                error_class="FolderAlreadyExists",
                message=(
                    f"folder already exists under '{parent_label}': {folder_name}"
                ),
                names_correction={
                    "folder_name": (
                        "Choose a new name, or pass exist_ok=True to reuse "
                        "the existing folder."
                    )
                },
                suggested_tool_calls=[
                    {
                        "name": "gdrive_list_folder",
                        "args": {
                            "folder_name": parent_folder,
                            "folder_id": parent_folder_id or parent_id,
                        },
                    }
                ],
            ).to_envelope()

        result = google_drive.create_folder(service, folder_name, parent_id)
        restore_token = _make_restore_token(
            {
                "operation": "gdrive_create_folder",
                "file_id": result["id"],
                "folder_name": result["name"],
                "parent_folder": parent_label,
                "account": google_accounts.resolve(account),
            }
        )
        return {
            "status": "ok",
            "created": True,
            "message": f"Created folder '{result['name']}' under '{parent_label}'",
            "file_id": result["id"],
            "name": result["name"],
            "parents": result.get("parents", []),
            "webViewLink": result.get("webViewLink", ""),
            "restore_token": restore_token,
            "undo_tool": "gdrive_undo",
        }
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
@_gdrive_tool
def gdrive_write_file(
    file_name: str,
    content: str,
    parent_folder: str | None = None,
    parent_folder_id: str | None = None,
    mime_type: str | None = None,
    file_id: str | None = None,
    overwrite: bool = False,
    dry_run: bool = False,
    account: str | None = None,
) -> str | dict:
    """
    Create or overwrite a text/binary-capable file in Google Drive.

    Discovery: run `gdrive_search` or `gdrive_list_folder` first to obtain
    parent folder and optional existing `file_id` values.

    Use this for: writing markdown/text/json/csv files into Drive.
    Not for: creating a Google Doc — see `gdrive_create_doc`.
    Not for: spreadsheet edits — use gsheets-mcp.

    Use dry_run=True to preview the change without committing.
    Overwrites only when file_id is provided or overwrite=True finds a same-named
    file under the parent. Undo trashes newly created files; content overwrites
    are not undoable via restore_token.

    Args:
        file_name: Destination file name (e.g., "notes.md")
        content: File contents to write
        parent_folder: Optional parent folder name (defaults to My Drive root)
        parent_folder_id: Optional stable parent folder ID or pasted folder URL
        mime_type: Optional MIME type (guessed from file_name when omitted)
        file_id: Optional existing file ID or pasted Google URL to overwrite
        overwrite: If True, overwrite an existing same-named file under the parent
        dry_run: Preview the write without committing it
        account: Google account email; default account when omitted
    """
    try:
        service = google_drive.authenticate(account)
        parent, parent_error = _resolve_folder_or_error(
            service,
            folder_name=parent_folder,
            folder_id=parent_folder_id,
            account=account,
            required=False,
        )
        if parent_error:
            return parent_error

        parent_id = parent["id"] if parent else None
        parent_label = parent["name"] if parent else "My Drive root"
        target_id = None

        if file_id:
            existing, error = _resolve_file_or_error(
                service, file_id=file_id, account=account
            )
            if error:
                return error
            target_id = existing["id"]
        elif overwrite:
            existing = google_drive.find_child_item(service, file_name, parent_id)
            if existing:
                target_id = existing["id"]

        resolved_mime = google_drive.guess_mime_type(file_name, mime_type)
        if dry_run:
            return {
                "dry_run": True,
                "would_write": file_name,
                "parent_folder": parent_label,
                "mime_type": resolved_mime,
                "bytes": len(content.encode("utf-8")),
                "overwrite": bool(target_id),
                "file_id": target_id,
            }

        result = google_drive.write_file(
            service,
            file_name,
            content,
            parent_id=parent_id,
            mime_type=resolved_mime,
            file_id=target_id,
        )
        created = target_id is None
        response: dict[str, Any] = {
            "status": "ok",
            "created": created,
            "message": (
                f"{'Created' if created else 'Updated'} '{result['name']}' "
                f"under '{parent_label}'"
            ),
            "file_id": result["id"],
            "name": result["name"],
            "mimeType": result.get("mimeType", resolved_mime),
            "parents": result.get("parents", []),
            "webViewLink": result.get("webViewLink", ""),
        }
        if created:
            response["restore_token"] = _make_restore_token(
                {
                    "operation": "gdrive_write_file",
                    "file_id": result["id"],
                    "file_name": result["name"],
                    "account": google_accounts.resolve(account),
                }
            )
            response["undo_tool"] = "gdrive_undo"
        return response
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
@_gdrive_tool
def gdrive_create_doc(
    title: str,
    content: str | None = None,
    parent_folder: str | None = None,
    parent_folder_id: str | None = None,
    dry_run: bool = False,
    account: str | None = None,
) -> str | dict:
    """
    Create a Google Doc in Drive, optionally seeded with plain-text content.

    Discovery: run `gdrive_search` or `gdrive_list_folder` first to obtain
    parent folder name/ID values.

    Use this for: creating a Google Doc artifact.
    Not for: creating a folder — see `gdrive_create_folder`.
    Not for: writing a plain .md/.txt file — see `gdrive_write_file`.
    Not for: spreadsheets — use gsheets-mcp.

    Use dry_run=True to preview the change without committing.

    Args:
        title: Title of the Google Doc
        content: Optional plain-text content to seed into the Doc
        parent_folder: Optional parent folder name (defaults to My Drive root)
        parent_folder_id: Optional stable parent folder ID or pasted folder URL
        dry_run: Preview the create without committing it
        account: Google account email; default account when omitted
    """
    try:
        service = google_drive.authenticate(account)
        parent, parent_error = _resolve_folder_or_error(
            service,
            folder_name=parent_folder,
            folder_id=parent_folder_id,
            account=account,
            required=False,
        )
        if parent_error:
            return parent_error

        parent_id = parent["id"] if parent else None
        parent_label = parent["name"] if parent else "My Drive root"
        if dry_run:
            return {
                "dry_run": True,
                "would_create_doc": title,
                "parent_folder": parent_label,
                "content_chars": len(content or ""),
            }

        result = google_drive.create_google_doc(
            service,
            title,
            content=content,
            parent_id=parent_id,
        )
        restore_token = _make_restore_token(
            {
                "operation": "gdrive_create_doc",
                "file_id": result["id"],
                "title": result["name"],
                "account": google_accounts.resolve(account),
            }
        )
        return {
            "status": "ok",
            "created": True,
            "message": f"Created Google Doc '{result['name']}' under '{parent_label}'",
            "file_id": result["id"],
            "name": result["name"],
            "mimeType": result.get("mimeType"),
            "parents": result.get("parents", []),
            "webViewLink": result.get("webViewLink", ""),
            "restore_token": restore_token,
            "undo_tool": "gdrive_undo",
        }
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
@_gdrive_tool
def gdrive_append_doc(
    text: str,
    file_name: str | None = None,
    file_id: str | None = None,
    dry_run: bool = False,
    account: str | None = None,
) -> str | dict:
    """
    Append plain text to the end of an existing Google Doc.

    Discovery: run `gdrive_search` or `gdrive_list_folder` first to obtain
    `file_name` / `file_id` values.

    Use this for: adding text to a Google Doc without touching what is there.
    Not for: creating a new Doc — see `gdrive_create_doc`.
    Not for: plain .md/.txt files — see `gdrive_write_file`.

    Use dry_run=True to preview the change without committing. Appends are not
    undoable via restore_token.

    Args:
        text: Text to append; start it with a newline to begin a new paragraph
        file_name: Name of the Google Doc
        file_id: Optional stable file ID or pasted Google URL (preferred when known)
        dry_run: Preview the append without committing it
        account: Google account email; default account when omitted
    """
    try:
        service = google_drive.authenticate(account)
        file_info, error = _resolve_file_or_error(
            service,
            file_name=file_name,
            file_id=file_id,
            account=account,
        )
        if error:
            return error
        if file_info["mimeType"] != google_drive.GOOGLE_DOC_MIME:
            return ToolError(
                error_class="NotAGoogleDoc",
                message=f"'{file_info['name']}' is not a Google Doc ({file_info['mimeType']})",
                names_correction={"file_id": "Pass a Google Doc; use gdrive_write_file for other files."},
                suggested_tool_calls=[],
            ).to_envelope()
        if dry_run:
            return {
                "dry_run": True,
                "would_append_to": file_info["name"],
                "file_id": file_info["id"],
                "chars": len(text),
            }

        google_drive.append_doc_text(file_info["id"], text, account)
        return {
            "status": "ok",
            "message": f"Appended {len(text)} characters to '{file_info['name']}'",
            "file_id": file_info["id"],
            "name": file_info["name"],
            "webViewLink": file_info.get("webViewLink", ""),
        }
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
@_gdrive_tool
def gdrive_copy(
    file_name: str | None = None,
    new_name: str | None = None,
    destination_folder: str | None = None,
    destination_folder_id: str | None = None,
    file_id: str | None = None,
    dry_run: bool = False,
    account: str | None = None,
) -> str | dict:
    """
    Copy a Google Drive file, optionally renaming and/or placing under a new folder.

    Discovery: run `gdrive_search` or `gdrive_list_folder` first to obtain
    `file_name` / `file_id` and destination folder values.

    Use this for: duplicating a file/template.
    Not for: moving the original file — see `gdrive_move`.

    Use dry_run=True to preview the change without committing.

    Args:
        file_name: Name of the file to copy
        new_name: Optional name for the copy
        destination_folder: Optional destination folder name
        destination_folder_id: Optional stable destination folder ID or pasted folder URL
        file_id: Optional stable file ID or pasted Google URL (preferred when known)
        dry_run: Preview the copy without committing it
        account: Google account email; default account when omitted
    """
    try:
        service = google_drive.authenticate(account)
        file_info, error = _resolve_file_or_error(
            service,
            file_name=file_name,
            file_id=file_id,
            account=account,
        )
        if error:
            return error

        dest = None
        if destination_folder or destination_folder_id:
            dest, dest_error = _resolve_folder_or_error(
                service,
                folder_name=destination_folder,
                folder_id=destination_folder_id,
                account=account,
                names=("destination_folder", "destination_folder_id"),
                moving=file_info,
            )
            if dest_error:
                return dest_error

        dest_label = dest["name"] if dest else "same parent"
        copy_name = new_name or f"{file_info['name']} (Copy)"
        if dry_run:
            return {
                "dry_run": True,
                "would_copy": file_info["name"],
                "to_name": copy_name,
                "destination_folder": dest_label,
                "current_id": file_info["id"],
            }

        result = google_drive.copy_file(
            service,
            file_info["id"],
            new_name=copy_name,
            parent_id=dest["id"] if dest else None,
        )
        restore_token = _make_restore_token(
            {
                "operation": "gdrive_copy",
                "file_id": result["id"],
                "source_file_id": file_info["id"],
                "file_name": result["name"],
                "account": google_accounts.resolve(account),
            }
        )
        return {
            "status": "ok",
            "message": f"Copied '{file_info['name']}' to '{result['name']}'",
            "file_id": result["id"],
            "name": result["name"],
            "parents": result.get("parents", []),
            "webViewLink": result.get("webViewLink", ""),
            "restore_token": restore_token,
            "undo_tool": "gdrive_undo",
        }
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
@_gdrive_tool
def gdrive_trash(
    file_name: str | None = None,
    file_id: str | None = None,
    dry_run: bool = False,
    account: str | None = None,
) -> str | dict:
    """
    Move a Google Drive file or folder to trash.

    Discovery: run `gdrive_search` or `gdrive_list_folder` first to obtain
    `file_name` / `file_id` values.

    Use this for: soft-deleting a file/folder (recoverable from trash).
    Not for: permanently deleting — not supported by this server.

    Use dry_run=True to preview the change without committing.

    Args:
        file_name: Name of the file/folder to trash
        file_id: Optional stable file ID or pasted Google URL (preferred when known)
        dry_run: Preview the trash without committing it
        account: Google account email; default account when omitted
    """
    try:
        service = google_drive.authenticate(account)
        file_info, error = _resolve_file_or_error(
            service,
            file_name=file_name,
            file_id=file_id,
            account=account,
        )
        if error:
            return error

        if dry_run:
            return {
                "dry_run": True,
                "would_trash": file_info["name"],
                "current_id": file_info["id"],
                "mime_type": file_info.get("mimeType"),
            }

        result = google_drive.trash_file(service, file_info["id"])
        restore_token = _make_restore_token(
            {
                "operation": "gdrive_trash",
                "file_id": result["id"],
                "file_name": result["name"],
                "account": google_accounts.resolve(account),
            }
        )
        return {
            "status": "ok",
            "message": f"Moved '{result['name']}' to trash",
            "file_id": result["id"],
            "name": result["name"],
            "trashed": result.get("trashed", True),
            "restore_token": restore_token,
            "undo_tool": "gdrive_undo",
        }
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
@_gdrive_tool
def gdrive_share(
    email: str,
    role: str = "reader",
    file_name: str | None = None,
    file_id: str | None = None,
    send_notification: bool = False,
    dry_run: bool = False,
    account: str | None = None,
) -> str | dict:
    """
    Share a Google Drive file/folder with a user email.

    Discovery: run `gdrive_search` or `gdrive_list_folder` first to obtain
    `file_name` / `file_id` values.

    Use this for: granting reader/commenter/writer access to a collaborator.
    Not for: transferring ownership.

    Valid roles: reader, commenter, writer.
    Use dry_run=True to preview the change without committing.

    Args:
        email: Collaborator email address
        role: Access role — one of reader, commenter, writer
        file_name: Name of the file/folder to share
        file_id: Optional stable file ID or pasted Google URL (preferred when known)
        send_notification: Whether Google should email the collaborator
        dry_run: Preview the share without committing it
        account: Google account email; default account when omitted
    """
    try:
        if role not in _SHARE_ROLES:
            return _invalid_role_envelope(role)
        service = google_drive.authenticate(account)
        file_info, error = _resolve_file_or_error(
            service,
            file_name=file_name,
            file_id=file_id,
            account=account,
        )
        if error:
            return error

        if dry_run:
            return {
                "dry_run": True,
                "would_share": file_info["name"],
                "file_id": file_info["id"],
                "email": email,
                "role": role,
                "send_notification": send_notification,
            }

        permission = google_drive.share_file(
            service,
            file_info["id"],
            email,
            role=role,
            send_notification=send_notification,
        )
        restore_token = _make_restore_token(
            {
                "operation": "gdrive_share",
                "file_id": file_info["id"],
                "permission_id": permission["id"],
                "email": email,
                "role": role,
                "account": google_accounts.resolve(account),
            }
        )
        return {
            "status": "ok",
            "message": f"Shared '{file_info['name']}' with {email} as {role}",
            "file_id": file_info["id"],
            "name": file_info["name"],
            "permission_id": permission["id"],
            "email": permission.get("emailAddress", email),
            "role": permission.get("role", role),
            "restore_token": restore_token,
            "undo_tool": "gdrive_undo",
        }
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
def gdrive_undo(restore_token: str) -> dict:
    """
    Undo a prior Drive mutation using its restore_token.

    Supports: gdrive_rename, gdrive_move, gdrive_create_folder, gdrive_write_file
    (create only), gdrive_create_doc, gdrive_copy, gdrive_trash, gdrive_share.

    Acts on the account that made the change (stored in the token); the
    result's `account` names it.

    Args:
        restore_token: Token returned by a mutating gdrive_* tool after commit
    """
    try:
        payload = _parse_restore_token(restore_token)
        account = google_accounts.resolve(payload.get("account"))
        service = google_drive.authenticate(account)
        operation = payload.get("operation")

        if operation == "gdrive_rename":
            result = google_drive.rename_file(
                service,
                str(payload["file_id"]),
                str(payload["restore_name"]),
            )
            return {
                "status": "ok",
                "operation": operation,
                "message": f"Restored file name to '{result['name']}'",
                "file_id": result["id"],
                "name": result["name"],
                "account": account,
            }

        if operation == "gdrive_move":
            result = google_drive.set_file_parents(
                service,
                str(payload["file_id"]),
                list(payload.get("restore_parent_ids") or []),
            )
            return {
                "status": "ok",
                "operation": operation,
                "message": f"Restored '{result['name']}' to its previous parent folder(s)",
                "file_id": result["id"],
                "name": result["name"],
                "parents": result.get("parents", []),
                "account": account,
            }

        if operation in {
            "gdrive_create_folder",
            "gdrive_write_file",
            "gdrive_create_doc",
            "gdrive_copy",
        }:
            result = google_drive.trash_file(service, str(payload["file_id"]))
            return {
                "status": "ok",
                "operation": operation,
                "message": f"Moved created item '{result['name']}' to trash",
                "file_id": result["id"],
                "name": result["name"],
                "trashed": result.get("trashed", True),
                "account": account,
            }

        if operation == "gdrive_trash":
            result = google_drive.untrash_file(service, str(payload["file_id"]))
            return {
                "status": "ok",
                "operation": operation,
                "message": f"Restored '{result['name']}' from trash",
                "file_id": result["id"],
                "name": result["name"],
                "trashed": result.get("trashed", False),
                "account": account,
            }

        if operation == "gdrive_share":
            google_drive.delete_permission(
                service,
                str(payload["file_id"]),
                str(payload["permission_id"]),
            )
            return {
                "status": "ok",
                "operation": operation,
                "message": (
                    f"Removed {payload.get('role')} access for "
                    f"{payload.get('email')} from file {payload['file_id']}"
                ),
                "file_id": payload["file_id"],
                "permission_id": payload["permission_id"],
                "account": account,
            }

        raise ValueError("restore_token operation is not supported by gdrive_undo")
    except Exception as e:
        return _exception_envelope(e)


# =============================================================================
# ONEDRIVE TOOLS
# =============================================================================

def _onedrive_result(text: str) -> str:
    """Start a OneDrive reply with the Microsoft account it came from."""
    account = onedrive.signed_in_account()
    return f"OneDrive account: {account}\n\n{text}" if account else text


@mcp.tool()
def onedrive_list_root() -> str | dict:
    """
    List items in the OneDrive root folder.

    Sibling tools: use onedrive_list_folder for nested folders and
    onedrive_read_file to read a discovered file.
    """
    try:
        items = onedrive.list_root_items()

        if not items:
            return _onedrive_result("OneDrive root is empty.")

        result = "OneDrive root contents:\n\n"
        for item in items:
            icon = "📁" if item.get("folder") else "📄"
            result += f"{icon} {item['name']}\n"
            if item.get('lastModifiedDateTime'):
                result += f"   Modified: {item['lastModifiedDateTime']}\n"
            if item.get('webUrl'):
                result += f"   Link: {item['webUrl']}\n"

        return _onedrive_result(result)
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
def onedrive_list_folder(folder_path: str) -> str | dict:
    """
    List items in a OneDrive folder by path.

    Args:
        folder_path: Path to the folder (e.g., "Documents/Projects" or "Stock Investor Accelerator")

    Discovery: use onedrive_list_root or onedrive_search first when the exact
    folder_path is unknown.

    Sibling tools: use onedrive_list_root for the top-level folder and
    onedrive_read_file to read a discovered file.
    """
    try:
        items = onedrive.list_folder_by_path(folder_path)

        if not items:
            return _onedrive_result(f"Folder '{folder_path}' is empty or not found.")

        result = f"Contents of '{folder_path}':\n\n"
        for item in items:
            icon = "📁" if item.get("folder") else "📄"
            result += f"{icon} {item['name']}\n"
            if item.get('lastModifiedDateTime'):
                result += f"   Modified: {item['lastModifiedDateTime']}\n"
            if item.get('webUrl'):
                result += f"   Link: {item['webUrl']}\n"

        return _onedrive_result(result)
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
def onedrive_search(query: str, max_results: int = 20) -> str | dict:
    """
    Search for files in OneDrive by name.

    Args:
        query: Search term to find in file names
        max_results: Maximum number of results to return (default: 20)
    """
    try:
        files = onedrive.search_files(query, max_results)

        if not files:
            return _onedrive_result(f"No files found matching '{query}'.")

        result = f"Search results for '{query}' ({len(files)} files):\n\n"
        for f in files:
            icon = "📁" if f.get("folder") else "📄"
            result += f"{icon} {f['name']}\n"
            if f.get('lastModifiedDateTime'):
                result += f"   Modified: {f['lastModifiedDateTime']}\n"
            if f.get('webUrl'):
                result += f"   Link: {f['webUrl']}\n"

        return _onedrive_result(result)
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
def onedrive_read_file(file_path: str, max_chars: int = 100000) -> str | dict:
    """
    Read the contents of a file from OneDrive.

    Supports:
    - Text files (.txt, .md, .csv, .json, etc.)
    - PDFs (text extracted)
    - Word documents (.docx)
    - Excel spreadsheets (.xlsx) - exported as CSV-like format
    - PowerPoint presentations (.pptx)

    Args:
        file_path: Path to the file (e.g., "Documents/report.pdf" or "Stock Investor Accelerator/notes.txt")
        max_chars: Maximum characters to return (default: 100000)

    Discovery: use onedrive_search, onedrive_list_root, or
    onedrive_list_folder first to find the exact file_path.
    """
    try:
        return _onedrive_result(onedrive.read_file_by_path(file_path, max_chars))
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
def onedrive_start_reauth() -> str | dict:
    """
    Start OneDrive sign-in for the user. Returns a URL and a code the user must
    enter there; then call onedrive_complete_reauth.
    """
    try:
        result = onedrive.start_reauth()
        return (
            "OneDrive re-authentication started.\n\n"
            f"1. Visit: {result['verification_uri']}\n"
            f"2. Enter code: {result['user_code']}\n"
            f"3. Code expires in: {result.get('expires_in')} seconds\n\n"
            "After completing the browser step, call onedrive_complete_reauth()."
        )
    except Exception as e:
        return _exception_envelope(e)


@mcp.tool()
def onedrive_complete_reauth() -> str | dict:
    """
    Check if OneDrive re-authentication completed. Call after user visits URL.
    """
    try:
        if not onedrive.AUTH_FLOW_FILE.exists():
            return ToolError(
                error_class="NoReauthInProgress",
                message="No OneDrive sign-in is in progress; start one with onedrive_start_reauth.",
                suggested_tool_calls=[{"name": "onedrive_start_reauth", "args": {}}],
            ).to_envelope()
        result = onedrive.poll_reauth()
        status = result.get("status")

        if status == "success":
            account = result.get("account")
            if account:
                return f"OneDrive re-authentication successful for {account}."
            return "OneDrive re-authentication successful."

        if status == "pending":
            description = result.get("error_description", "Authorization is still pending.")
            return (
                "OneDrive re-authentication is still pending.\n"
                f"{description}\n"
                "Call onedrive_complete_reauth() again in a few seconds."
            )

        description = result.get("error_description", result.get("error", "Unknown error"))
        return ToolError(
            error_class="OneDriveReauthFailed",
            message=f"OneDrive re-authentication failed: {description}",
            names_correction={},
            suggested_tool_calls=[{"name": "onedrive_start_reauth", "args": {}}],
        ).to_envelope()
    except Exception as e:
        return _exception_envelope(e)


# =============================================================================
# MAIN ENTRY POINT
# =============================================================================

def main():
    mcp.run()


if __name__ == "__main__":
    main()
