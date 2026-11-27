"""
Google Drive API client for MCP server.
Extracted from drive_indexer.ipynb
"""

import io
import mimetypes
import re
from pathlib import Path

from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

from . import google_accounts
from .file_text import EXTRACTORS, OFFICE_MIME_TYPES, UnsupportedFileType

# Full access to Drive files
SCOPES = [
    'https://www.googleapis.com/auth/drive',
]
DOCS_SCOPE = 'https://www.googleapis.com/auth/documents'

# Google Workspace MIME types that need export
GOOGLE_DOC_MIME = 'application/vnd.google-apps.document'
GOOGLE_SHEET_MIME = 'application/vnd.google-apps.spreadsheet'
GOOGLE_SLIDES_MIME = 'application/vnd.google-apps.presentation'
GOOGLE_FOLDER_MIME = 'application/vnd.google-apps.folder'
GOOGLE_SHORTCUT_MIME = 'application/vnd.google-apps.shortcut'

# Metadata every lookup by ID or name returns.
ITEM_FIELDS = 'id, name, mimeType, parents, webViewLink, modifiedTime, trashed, size, shortcutDetails'


class NotAFolder(ValueError):
    """A folder reference that names a file."""

    def __init__(self, item: dict) -> None:
        self.item = item
        super().__init__(f"'{item.get('name')}' is not a folder ({item.get('mimeType')}).")


# Text-based MIME types we can read directly
TEXT_MIME_TYPES = [
    'text/plain',
    'text/markdown',
    'text/csv',
    'text/html',
    'application/json',
    'application/xml',
    'text/xml',
]


def list_accounts() -> list[dict]:
    """List configured accounts; the default one is used when none is named."""
    return google_accounts.list_accounts()


def authenticate(account: str | None = None):
    """Return a Drive service for an account email (default account when omitted)."""
    creds = google_accounts.credentials(account, SCOPES)
    return build('drive', 'v3', credentials=creds)


def append_doc_text(file_id: str, text: str, account: str | None = None) -> None:
    """Append plain text to the end of a Google Doc's body."""
    creds = google_accounts.credentials(account, [DOCS_SCOPE])
    build('docs', 'v1', credentials=creds).documents().batchUpdate(
        documentId=file_id,
        body={'requests': [{'insertText': {'endOfSegmentLocation': {}, 'text': text}}]},
    ).execute()


def rename_file(service, file_id: str, new_name: str) -> dict:
    """Rename a file in Google Drive."""
    return service.files().update(
        fileId=file_id,
        body={'name': new_name},
        supportsAllDrives=True,
        fields='id, name'
    ).execute()


def move_file(service, file_id: str, new_parent_id: str) -> dict:
    """Move a file to a different folder in Google Drive."""
    file_info = service.files().get(
        fileId=file_id,
        fields='parents',
        supportsAllDrives=True
    ).execute()
    previous_parents = ','.join(file_info.get('parents', []))
    return service.files().update(
        fileId=file_id,
        addParents=new_parent_id,
        removeParents=previous_parents,
        supportsAllDrives=True,
        fields='id, name, parents'
    ).execute()


def set_file_parents(service, file_id: str, parent_ids: list[str]) -> dict:
    """Replace a file's parent folders."""
    file_info = service.files().get(
        fileId=file_id,
        fields='parents',
        supportsAllDrives=True
    ).execute()
    current_parents = ','.join(file_info.get('parents', []))
    kwargs = {
        'fileId': file_id,
        'removeParents': current_parents,
        'supportsAllDrives': True,
        'fields': 'id, name, parents',
    }
    if parent_ids:
        kwargs['addParents'] = ','.join(parent_ids)
    return service.files().update(**kwargs).execute()


def trash_file(service, file_id: str) -> dict:
    """Move a file or folder to trash."""
    return service.files().update(
        fileId=file_id,
        body={'trashed': True},
        supportsAllDrives=True,
        fields='id, name, trashed'
    ).execute()


def untrash_file(service, file_id: str) -> dict:
    """Restore a file or folder from trash."""
    return service.files().update(
        fileId=file_id,
        body={'trashed': False},
        supportsAllDrives=True,
        fields='id, name, trashed'
    ).execute()


def get_file_metadata(service, file_id: str, fields: str = ITEM_FIELDS) -> dict | None:
    """Fetch file metadata by ID. Returns None when not found."""
    try:
        return service.files().get(
            fileId=file_id,
            fields=fields,
            supportsAllDrives=True,
        ).execute()
    except HttpError as exc:
        if getattr(exc, 'resp', None) is not None and exc.resp.status == 404:
            return None
        raise


# Where a Drive/Docs/Sheets/Slides/Forms URL carries the item ID.
_URL_ID_PATTERNS = (
    re.compile(r"/d/([A-Za-z0-9_-]+)"),
    re.compile(r"/folders/([A-Za-z0-9_-]+)"),
    re.compile(r"[?&]id=([A-Za-z0-9_-]+)"),
)


def normalize_id(value: str | None) -> str | None:
    """Return the bare Drive ID from an ID or a pasted Google URL."""
    if value is None:
        return None
    text = value.strip()
    if "google.com/" not in text:
        return text
    for pattern in _URL_ID_PATTERNS:
        match = pattern.search(text)
        if match:
            return match.group(1)
    return text


def is_google_url(value: str | None) -> bool:
    """True for a pasted Google URL that carries an item ID."""
    return bool(value) and "google.com/" in value and normalize_id(value) != value.strip()


def follow_shortcut(service, item: dict) -> dict | None:
    """The item a shortcut points at (with `shortcut` naming the shortcut), or the item itself.

    Returns None when the shortcut's target is gone or not visible to this account.
    """
    if item.get('mimeType') != GOOGLE_SHORTCUT_MIME:
        return item
    target_id = (item.get('shortcutDetails') or {}).get('targetId')
    target = get_file_metadata(service, target_id) if target_id else None
    if target is None:
        return None
    return {**target, 'shortcut': {'id': item['id'], 'name': item.get('name')}}


def resolve_file(
    service,
    file_name: str | None = None,
    file_id: str | None = None,
    fields: str = ITEM_FIELDS,
) -> dict | None:
    """Resolve a file by ID or Google URL (preferred) or exact name."""
    if file_id:
        return get_file_metadata(service, normalize_id(file_id), fields=fields)
    if file_name:
        return find_file_by_name(service, file_name, fields=fields)
    raise ValueError("Provide file_name or file_id")


def resolve_folder(
    service,
    folder_name: str | None = None,
    folder_id: str | None = None,
) -> dict | None:
    """Resolve a folder by ID or Google URL (preferred) or exact name.

    A shortcut to a folder resolves to that folder; an ID of a file raises NotAFolder.
    """
    if folder_id:
        info = get_file_metadata(service, normalize_id(folder_id))
        if info and info.get('mimeType') == GOOGLE_SHORTCUT_MIME:
            target = follow_shortcut(service, info)
            info = target if target and target.get('mimeType') == GOOGLE_FOLDER_MIME else info
        if not info:
            return None
        if info.get('mimeType') != GOOGLE_FOLDER_MIME:
            raise NotAFolder(info)
        return info
    if folder_name:
        return find_file_by_name(service, folder_name, folder_only=True)
    raise ValueError("Provide folder_name or folder_id")


def guess_mime_type(file_name: str, explicit: str | None = None) -> str:
    """Guess a MIME type from an explicit value or filename extension."""
    if explicit:
        return explicit
    guessed, _ = mimetypes.guess_type(file_name)
    return guessed or 'text/plain'


def write_file(
    service,
    file_name: str,
    content: str | bytes,
    *,
    parent_id: str | None = None,
    mime_type: str | None = None,
    file_id: str | None = None,
) -> dict:
    """Create or overwrite a Drive file with text/binary content."""
    resolved_mime = guess_mime_type(file_name, mime_type)
    data = content.encode('utf-8') if isinstance(content, str) else content
    media = MediaIoBaseUpload(
        io.BytesIO(data),
        mimetype=resolved_mime,
        resumable=False,
    )

    if file_id:
        kwargs = {
            'fileId': file_id,
            'media_body': media,
            'supportsAllDrives': True,
            'fields': 'id, name, mimeType, parents, webViewLink, size',
        }
        if file_name:
            kwargs['body'] = {'name': file_name}
        return service.files().update(**kwargs).execute()

    body: dict = {
        'name': file_name,
        'mimeType': resolved_mime,
    }
    if parent_id:
        body['parents'] = [parent_id]
    return service.files().create(
        body=body,
        media_body=media,
        supportsAllDrives=True,
        fields='id, name, mimeType, parents, webViewLink, size',
    ).execute()


def create_google_doc(
    service,
    title: str,
    *,
    content: str | None = None,
    parent_id: str | None = None,
) -> dict:
    """Create a Google Doc, optionally seeding content via text conversion."""
    body: dict = {
        'name': title,
        'mimeType': GOOGLE_DOC_MIME,
    }
    if parent_id:
        body['parents'] = [parent_id]

    if content is None:
        return service.files().create(
            body=body,
            supportsAllDrives=True,
            fields='id, name, mimeType, parents, webViewLink',
        ).execute()

    media = MediaIoBaseUpload(
        io.BytesIO(content.encode('utf-8')),
        mimetype='text/plain',
        resumable=False,
    )
    return service.files().create(
        body=body,
        media_body=media,
        supportsAllDrives=True,
        fields='id, name, mimeType, parents, webViewLink',
    ).execute()


def copy_file(
    service,
    file_id: str,
    *,
    new_name: str | None = None,
    parent_id: str | None = None,
) -> dict:
    """Copy a file, optionally renaming and/or placing under a new parent."""
    body: dict = {}
    if new_name:
        body['name'] = new_name
    if parent_id:
        body['parents'] = [parent_id]
    return service.files().copy(
        fileId=file_id,
        body=body,
        supportsAllDrives=True,
        fields='id, name, mimeType, parents, webViewLink',
    ).execute()


def share_file(
    service,
    file_id: str,
    email: str,
    role: str = 'reader',
    *,
    send_notification: bool = False,
) -> dict:
    """Share a file with a user email and role."""
    allowed_roles = {'reader', 'commenter', 'writer'}
    if role not in allowed_roles:
        raise ValueError(
            f"Invalid role '{role}'. Allowed: {', '.join(sorted(allowed_roles))}"
        )
    return service.permissions().create(
        fileId=file_id,
        body={
            'type': 'user',
            'role': role,
            'emailAddress': email,
        },
        sendNotificationEmail=send_notification,
        supportsAllDrives=True,
        fields='id, role, emailAddress, type',
    ).execute()


def delete_permission(service, file_id: str, permission_id: str) -> None:
    """Remove a sharing permission from a file."""
    service.permissions().delete(
        fileId=file_id,
        permissionId=permission_id,
        supportsAllDrives=True,
    ).execute()


def download_file_bytes(service, file_id: str, mime_type: str) -> tuple[bytes, str]:
    """
    Download file bytes.

    Google Workspace files are exported to a practical default format.
    Returns (bytes, suggested_extension_or_empty).
    """
    export_map = {
        GOOGLE_DOC_MIME: ('application/vnd.openxmlformats-officedocument.wordprocessingml.document', '.docx'),
        GOOGLE_SHEET_MIME: (
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            '.xlsx',
        ),
        GOOGLE_SLIDES_MIME: (
            'application/vnd.openxmlformats-officedocument.presentationml.presentation',
            '.pptx',
        ),
    }

    if mime_type in export_map:
        export_mime, extension = export_map[mime_type]
        content = service.files().export_media(
            fileId=file_id,
            mimeType=export_mime,
        ).execute()
        return content, extension

    return _media_bytes(service, file_id), ''


def download_file_to_path(
    service,
    file_id: str,
    mime_type: str,
    local_path: str | Path,
    *,
    file_name: str | None = None,
) -> dict:
    """Download a Drive file to a local filesystem path."""
    content, export_ext = download_file_bytes(service, file_id, mime_type)
    path = Path(local_path).expanduser()
    if path.exists() and path.is_dir():
        base = file_name or file_id
        path = path / f"{base}{export_ext}"
    elif export_ext and path.suffix == '':
        path = path.with_suffix(export_ext)

    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(content)
    return {
        'local_path': str(path.resolve()),
        'bytes_written': len(content),
        'export_extension': export_ext or None,
    }


def list_shared_drives(service, max_results: int = 20) -> list[dict]:
    """List Shared Drives visible to the authenticated account."""
    results = service.drives().list(
        pageSize=max_results,
        fields='drives(id, name)',
    ).execute()
    return results.get('drives', [])


def find_child_item(
    service,
    name: str,
    parent_id: str | None = None,
    *,
    folder_only: bool = False,
) -> dict | None:
    """Find a non-trashed item by name under a parent (or My Drive root)."""
    query = (
        f"name = '{_escape_query(name)}' and trashed = false and "
        f"'{parent_id or 'root'}' in parents"
    )
    if folder_only:
        query += f" and mimeType = '{GOOGLE_FOLDER_MIME}'"
    results = service.files().list(
        q=query,
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
        fields="files(id, name, mimeType, parents, webViewLink)",
        pageSize=1,
    ).execute()
    items = results.get('files', [])
    return items[0] if items else None


def find_child_folder(
    service,
    folder_name: str,
    parent_id: str | None = None,
) -> dict | None:
    """Find a non-trashed folder by name under a parent (or My Drive root)."""
    return find_child_item(
        service,
        folder_name,
        parent_id,
        folder_only=True,
    )


def create_folder(
    service,
    folder_name: str,
    parent_id: str | None = None,
) -> dict:
    """Create a folder, optionally under a parent folder."""
    body: dict = {
        'name': folder_name,
        'mimeType': GOOGLE_FOLDER_MIME,
    }
    if parent_id:
        body['parents'] = [parent_id]
    return service.files().create(
        body=body,
        supportsAllDrives=True,
        fields='id, name, mimeType, parents, webViewLink',
    ).execute()


def get_parent_folder_name(service, file_info: dict) -> str | None:
    """Return the name of the file's first parent folder, if present."""
    parent_ids = file_info.get('parents') or []
    if not parent_ids:
        return None

    parent = service.files().get(
        fileId=parent_ids[0],
        fields='id, name',
        supportsAllDrives=True
    ).execute()
    return parent.get('name')


def _escape_query(value: str) -> str:
    """Escape single quotes for Drive API query strings."""
    return value.replace("\\", "\\\\").replace("'", "\\'")


def get_folder_id(service, folder_name: str) -> str | None:
    """Get the ID of a folder by name."""
    query = (
        f"name = '{_escape_query(folder_name)}' and "
        f"mimeType = '{GOOGLE_FOLDER_MIME}' and trashed = false"
    )
    results = service.files().list(
        q=query,
        spaces='drive',
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
        fields="files(id, name)"
    ).execute()
    folders = results.get('files', [])
    if not folders:
        return None
    return folders[0]['id']


def _list_children(service, folder_id: str) -> list[dict]:
    """Every non-trashed child of a folder, all pages, folders first then by name."""
    items: list[dict] = []
    page_token = None
    while True:
        results = service.files().list(
            q=f"'{folder_id}' in parents and trashed = false",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
            fields="nextPageToken, files(id, name, mimeType, webViewLink, modifiedTime)",
            pageSize=1000,
            orderBy='folder,name',
            pageToken=page_token,
        ).execute()
        items.extend(results.get('files', []))
        page_token = results.get('nextPageToken')
        if not page_token:
            return items


def list_files_in_folder(service, folder_id: str) -> list[dict]:
    """List all files in a folder (non-recursive)."""
    return _list_children(service, folder_id)


def list_files_recursive(service, folder_id: str, path: str = "") -> list[dict]:
    """Recursively list all files in a folder and subfolders."""
    all_files = []
    for item in _list_children(service, folder_id):
        current_path = f"{path}/{item['name']}" if path else item['name']
        if item['mimeType'] == GOOGLE_FOLDER_MIME:
            all_files.extend(list_files_recursive(service, item['id'], current_path))
        else:
            all_files.append({
                'id': item['id'],
                'name': item['name'],
                'path': current_path,
                'mimeType': item['mimeType'],
                'webViewLink': item.get('webViewLink', ''),
                'modifiedTime': item.get('modifiedTime', '')
            })

    return all_files


# Words a search treats as optional: dropped when the query holds other words.
_FILLER_WORDS = frozenset({
    'a', 'an', 'and', 'are', 'file', 'files', 'folder', 'folders', 'for', 'her', 'his',
    'in', 'is', 'my', 'of', 'on', 'our', 'the', 'their', 'to', 'what', 'where', 'which',
    'with', 'your',
})
_EDGE_PUNCTUATION = ".,:;!?\"'()[]“”‘’"


def _is_optional(word: str) -> bool:
    """A filler word or a possessive such as `Henry's`."""
    lowered = word.lower()
    return lowered in _FILLER_WORDS or lowered.endswith(("'s", "’s"))


def search_words(query: str) -> list[str]:
    """Words of a search phrase.

    Edge punctuation is trimmed, punctuation-only tokens dropped, and filler words
    and possessives are left out when the query holds any other word.
    """
    words = [word.strip(_EDGE_PUNCTUATION) for word in query.split()]
    words = [word for word in words if any(char.isalnum() for char in word)]
    if not words:
        return [query.strip()]
    return [word for word in words if not _is_optional(word)] or words


def name_word(word: str) -> str:
    """The singular of a word, for matching names.

    Drive's name `contains` matches the start of a word, so the singular also
    finds the plural ("worksheet" finds "worksheets", not the other way round).
    """
    lowered = word.lower()
    if len(word) > 3 and lowered.endswith('s') and not lowered.endswith('ss'):
        return word[:-1]
    return word


def path_matches(path: str, words: list[str]) -> bool:
    """True when a path holds every word (singular, case-insensitive)."""
    lowered = path.lower()
    return all(name_word(word).lower() in lowered for word in words)


def _list_matching(
    service, field: str, words: list[str], page_size: int, *, every_word: bool = True
) -> list[dict]:
    """List non-trashed files whose `field` contains every (or any) word, across all drives."""
    if field == 'name':
        words = [name_word(word) for word in words]
    clauses = [f"{field} contains '{_escape_query(word)}'" for word in words]
    matching = ' and '.join(clauses) if every_word else f"({' or '.join(clauses)})"
    results = service.files().list(
        q=f"{matching} and trashed = false",
        corpora='allDrives',
        includeItemsFromAllDrives=True,
        supportsAllDrives=True,
        fields="files(id, name, mimeType, webViewLink, modifiedTime)",
        pageSize=page_size,
    ).execute()
    return results.get('files', [])


# A search shows at most this many files whose names hold only some of the words.
_MAX_PARTIAL_NAME_HITS = 5
# Name matches fetched before ranking, so an exact name is not cut off by Drive's order.
_NAME_CANDIDATES = 100


def search_names(service, query: str, max_results: int = 20) -> list[dict]:
    """Files whose names hold every word of `query`, in any order.

    An exact name comes first, then folders, then the newest.
    """
    words = search_words(query)
    hits = _list_matching(service, 'name', words, min(max(max_results, _NAME_CANDIDATES), 1000))
    exact = {query.strip().lower(), ' '.join(words).lower()}
    hits.sort(key=lambda item: item.get('modifiedTime', ''), reverse=True)
    hits.sort(
        key=lambda item: (
            item.get('name', '').lower() not in exact,
            item.get('mimeType') != GOOGLE_FOLDER_MIME,
        )
    )
    return hits[:max_results]


def _partial_name_hits(service, words: list[str], seen: set[str]) -> list[dict]:
    """Files whose names hold most of the words: best match, folders, then newest first.

    A name made up only of query words also counts, however few: "YouTube" for
    the query "YouTube production".
    """
    if len(words) < 2:
        return []
    needed = max(2, (len(words) + 1) // 2)
    lowered = [name_word(word).lower() for word in words]
    scored = []
    for item in _list_matching(service, 'name', words, 100, every_word=False):
        name = item['name'].lower()
        count = sum(word in name for word in lowered)
        parts = re.findall(r'[a-z0-9]+', name)
        covered = bool(parts) and all(
            part in lowered or part.rstrip('s') in lowered for part in parts
        )
        if count and (count >= needed or covered) and item['id'] not in seen:
            scored.append((count, item))
    scored.sort(key=lambda pair: pair[1].get('modifiedTime', ''), reverse=True)
    scored.sort(
        key=lambda pair: (-pair[0], pair[1]['mimeType'] != GOOGLE_FOLDER_MIME)
    )
    return [
        {**item, 'match': f'name ({count} of {len(words)} words)'}
        for count, item in scored[:_MAX_PARTIAL_NAME_HITS]
    ]


def search_files(service, query: str, max_results: int = 20) -> list[dict]:
    """Search My Drive and Shared Drives for the words of `query`, in any order.

    Files whose names hold all the words come first (`match: 'name'`), then a few
    whose names hold most of them (`match: 'name (3 of 4 words)'`), then files
    found by full-text search of their contents (`match: 'content'`), without
    duplicates and at most `max_results` in total.
    """
    words = search_words(query)
    hits = [{**item, 'match': 'name'} for item in search_names(service, query, max_results)]
    seen = {item['id'] for item in hits}
    if len(hits) < max_results:
        partial = _partial_name_hits(service, words, seen)[: max_results - len(hits)]
        hits.extend(partial)
        seen.update(item['id'] for item in partial)
    remaining = max_results - len(hits)
    if remaining > 0:
        # fullText also matches names, so ask for enough to cover the name hits.
        page_size = min(remaining + len(seen), 1000)
        for item in _list_matching(service, 'fullText', words, page_size):
            if item['id'] not in seen:
                seen.add(item['id'])
                hits.append({**item, 'match': 'content'})
    return hits[:max_results]


def find_files_by_name(
    service,
    file_name: str,
    *,
    fields: str = ITEM_FIELDS,
    folder_only: bool = False,
    limit: int = 1,
) -> list[dict]:
    """Non-trashed files with exactly this name (case-insensitive), at most `limit`."""
    query = f"name = '{_escape_query(file_name)}' and trashed = false"
    if folder_only:
        query += f" and mimeType = '{GOOGLE_FOLDER_MIME}'"
    results = service.files().list(
        q=query,
        corpora='allDrives',
        includeItemsFromAllDrives=True,
        supportsAllDrives=True,
        fields=f"files({fields})",
        pageSize=limit,
    ).execute()
    return results.get('files', [])


def find_file_by_name(
    service,
    file_name: str,
    *,
    fields: str = ITEM_FIELDS,
    folder_only: bool = False,
) -> dict | None:
    """Find a non-trashed file by exact name. Returns the first match."""
    files = find_files_by_name(service, file_name, fields=fields, folder_only=folder_only)
    return files[0] if files else None


# Google formats read through an export, by MIME type.
_TEXT_EXPORTS = {
    GOOGLE_DOC_MIME: 'text/plain',
    GOOGLE_SHEET_MIME: 'text/csv',  # Drive exports only the first tab
    GOOGLE_SLIDES_MIME: 'text/plain',
}


def _media_bytes(service, file_id: str) -> bytes:
    """Download a stored (non-Google-format) file's bytes."""
    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, service.files().get_media(fileId=file_id))
    done = False
    while not done:
        _, done = downloader.next_chunk()
    return buffer.getvalue()


def read_file_content(service, file_id: str, mime_type: str, name: str = "") -> str:
    """
    The whole text of a file, by MIME type.

    - Google Docs and Slides: exported as plain text
    - Google Sheets: the first tab, exported as CSV
    - PDFs and Office files (.docx, .xlsx, .pptx): text extracted
    - Text files: downloaded as UTF-8

    Any other type raises UnsupportedFileType.
    """
    if mime_type in _TEXT_EXPORTS:
        content = service.files().export_media(fileId=file_id, mimeType=_TEXT_EXPORTS[mime_type]).execute()
        return content.decode('utf-8')
    kind = 'pdf' if mime_type == 'application/pdf' else OFFICE_MIME_TYPES.get(mime_type)
    if kind:
        return EXTRACTORS[kind](_media_bytes(service, file_id))
    if mime_type in TEXT_MIME_TYPES or mime_type.startswith('text/'):
        return service.files().get_media(fileId=file_id).execute().decode('utf-8')
    raise UnsupportedFileType(name or file_id, mime_type)


# Quick test when run directly
if __name__ == "__main__":
    print("Testing Google Drive connection...")
    service = authenticate()
    print("✓ Authenticated successfully")

    # List root files
    results = service.files().list(pageSize=5, fields="files(id, name)").execute()
    files = results.get('files', [])
    print(f"✓ Found {len(files)} files in root")
    for f in files:
        print(f"  - {f['name']}")
