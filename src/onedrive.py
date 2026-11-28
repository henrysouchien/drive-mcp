"""
OneDrive API client for MCP server.
Extracted from drive_indexer.ipynb
Uses Microsoft Graph API with device flow authentication.
"""

import json
import msal
import requests
from pathlib import Path

from .file_text import EXTRACTORS, UnsupportedFileType

# Text-based file extensions we can read directly
TEXT_EXTENSIONS = ['.txt', '.md', '.csv', '.json', '.xml', '.html', '.htm', '.py', '.js', '.ts', '.yaml', '.yml']

# Where the OneDrive desktop app keeps its synced copy on macOS.
SYNC_ROOT = Path.home() / 'Library' / 'CloudStorage'


class OneDriveSignedOut(Exception):
    """OneDrive has no usable sign-in; only the user can renew it (device code)."""


# Azure App Registration config
CLIENT_ID = "c7b60d92-d23f-474b-9708-fb8890be59e3"
TENANT_ID = "c57d3288-4e87-42e2-bd6c-fb6f632680c3"
AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPES = ["Files.Read.All", "User.Read"]

# Token cache file
BASE_DIR = Path(__file__).parent.parent
TOKEN_CACHE_FILE = BASE_DIR / 'onedrive_token_cache.json'
AUTH_FLOW_FILE = BASE_DIR / 'onedrive_auth_flow.json'

# Global token storage
_access_token = None


def _get_token_cache():
    """Load or create MSAL token cache."""
    cache = msal.SerializableTokenCache()
    if TOKEN_CACHE_FILE.exists():
        cache.deserialize(TOKEN_CACHE_FILE.read_text())
    return cache


def _save_token_cache(cache):
    """Save MSAL token cache to file."""
    if cache.has_state_changed:
        TOKEN_CACHE_FILE.write_text(cache.serialize())


def _get_msal_app(cache):
    """Build an MSAL public client app."""
    return msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY, token_cache=cache)


def _try_silent_refresh() -> str | None:
    """Try silent token acquisition from cache."""
    global _access_token

    cache = _get_token_cache()
    app = _get_msal_app(cache)
    accounts = app.get_accounts()
    if not accounts:
        return None

    result = app.acquire_token_silent(SCOPES, account=accounts[0])
    if result and "access_token" in result:
        _access_token = result["access_token"]
        _save_token_cache(cache)
        return _access_token

    return None


def check_auth_status() -> dict:
    """
    Non-destructive auth check using silent token acquisition only.
    Returns {"authenticated": bool, "account": str | None}
    """
    cache = _get_token_cache()
    app = _get_msal_app(cache)
    accounts = app.get_accounts()
    account_name = accounts[0].get("username") if accounts else None

    token = _try_silent_refresh()
    return {
        "authenticated": bool(token),
        "account": account_name,
    }


def start_reauth() -> dict:
    """
    Start non-blocking device flow and persist flow state.
    Returns {"verification_uri", "user_code", "expires_in"}
    """
    cache = _get_token_cache()
    app = _get_msal_app(cache)
    flow = app.initiate_device_flow(scopes=SCOPES)

    if "user_code" not in flow:
        raise Exception("Failed to initiate OneDrive device flow.")

    AUTH_FLOW_FILE.write_text(json.dumps(flow))
    return {
        "verification_uri": flow.get("verification_uri"),
        "user_code": flow.get("user_code"),
        "expires_in": flow.get("expires_in"),
    }


def poll_reauth() -> dict:
    """
    Poll OneDrive device flow once (non-blocking).
    Returns {"status": "success"|"pending"|"error", ...}
    """
    global _access_token

    if not AUTH_FLOW_FILE.exists():
        raise Exception("No re-authentication flow in progress. Call onedrive_start_reauth() first.")

    cache = _get_token_cache()
    app = _get_msal_app(cache)
    flow = json.loads(AUTH_FLOW_FILE.read_text())

    result = app.acquire_token_by_device_flow(flow, exit_condition=lambda flow: True)

    # MSAL mutates flow (latest_attempt_at / interval), so persist every poll.
    AUTH_FLOW_FILE.write_text(json.dumps(flow))

    if result and "access_token" in result:
        _access_token = result["access_token"]
        _save_token_cache(cache)
        AUTH_FLOW_FILE.unlink(missing_ok=True)
        return {
            "status": "success",
            "account": result.get("id_token_claims", {}).get("preferred_username"),
        }

    if not result:
        return {
            "status": "pending",
            "error": "authorization_pending",
            "error_description": "Waiting for user to complete authentication.",
        }

    error = result.get("error", "unknown_error")
    error_description = result.get("error_description", "Unknown authentication error.")
    if error in ("authorization_pending", "slow_down"):
        return {
            "status": "pending",
            "error": error,
            "error_description": error_description,
        }

    AUTH_FLOW_FILE.unlink(missing_ok=True)
    return {
        "status": "error",
        "error": error,
        "error_description": error_description,
    }


def authenticate(force_new: bool = False) -> str:
    """
    Authenticate with Microsoft Graph API.
    Returns access token.
    Uses device flow which requires user to visit a URL and enter a code.
    """
    global _access_token

    cache = _get_token_cache()
    app = _get_msal_app(cache)

    # Try to get token silently from cache
    accounts = app.get_accounts()
    if accounts and not force_new:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])
        if result and "access_token" in result:
            _save_token_cache(cache)
            _access_token = result["access_token"]
            return _access_token

    # Need to do device flow
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        raise Exception("Failed to initiate device flow")

    print("\n" + "=" * 50)
    print("OneDrive Authentication Required")
    print("=" * 50)
    print(f"Go to: {flow['verification_uri']}")
    print(f"Enter code: {flow['user_code']}")
    print("=" * 50 + "\n")

    result = app.acquire_token_by_device_flow(flow)

    if "access_token" not in result:
        raise Exception(f"Authentication failed: {result.get('error_description', 'Unknown error')}")

    _save_token_cache(cache)
    _access_token = result["access_token"]
    return _access_token


def signed_in_account() -> str | None:
    """Username of the cached OneDrive sign-in, without a network call."""
    accounts = _get_msal_app(_get_token_cache()).get_accounts()
    return accounts[0].get("username") if accounts else None


def is_signed_in() -> bool:
    """True when a token is held or can be refreshed silently."""
    return bool(_access_token or _try_silent_refresh())


def synced_folders() -> list[Path]:
    """OneDrive folders synced to this computer by the desktop app, if any."""
    if not SYNC_ROOT.is_dir():
        return []
    return sorted(path for path in SYNC_ROOT.glob('OneDrive*') if path.is_dir())


def _get_headers():
    """Get authorization headers. Never triggers interactive auth."""
    global _access_token
    if not _access_token and not _try_silent_refresh():
        raise OneDriveSignedOut("OneDrive is not signed in.")
    return {"Authorization": f"Bearer {_access_token}"}


def _authorized_get(url: str) -> requests.Response:
    """GET with the OneDrive token, refreshing it once on a 401."""
    response = requests.get(url, headers=_get_headers())
    if response.status_code == 401:
        if not _try_silent_refresh():
            raise OneDriveSignedOut("The OneDrive sign-in has expired.")
        response = requests.get(url, headers=_get_headers())
    response.raise_for_status()
    return response


def _api_get(url: str) -> dict:
    """Make GET request to Graph API."""
    return _authorized_get(url).json()


def list_root_items() -> list[dict]:
    """List items in OneDrive root folder."""
    data = _api_get("https://graph.microsoft.com/v1.0/me/drive/root/children")
    return data.get("value", [])


def _get_by_path(path: str, suffix: str = "") -> dict:
    """GET an item by its path from the drive root.

    OneDrive web links show the root as `Documents/`, so callers copy that into
    the path; when such a path is not found it is retried without the prefix.
    """
    path = path.strip("/")

    def get(candidate: str) -> dict:
        encoded = candidate.replace(" ", "%20")
        return _api_get(f"https://graph.microsoft.com/v1.0/me/drive/root:/{encoded}{suffix}")

    try:
        return get(path)
    except requests.exceptions.HTTPError as exc:
        not_found = exc.response is not None and exc.response.status_code == 404
        if not_found and path.lower().startswith("documents/"):
            return get(path[len("documents/"):])
        raise


def list_folder_by_path(folder_path: str) -> list[dict]:
    """List items in a folder by path (e.g., 'Projects/Reports')."""
    return _get_by_path(folder_path, ":/children").get("value", [])


def list_folder_by_id(folder_id: str) -> list[dict]:
    """List items in a folder by ID."""
    url = f"https://graph.microsoft.com/v1.0/me/drive/items/{folder_id}/children"
    data = _api_get(url)
    return data.get("value", [])


def list_files_recursive(folder_id: str, path: str = "") -> list[dict]:
    """Recursively list all files in a folder and subfolders."""
    all_files = []
    items = list_folder_by_id(folder_id)

    for item in items:
        current_path = f"{path}/{item['name']}" if path else item['name']
        if item.get("folder"):
            # Recurse into subfolder
            all_files.extend(list_files_recursive(item["id"], current_path))
        else:
            all_files.append({
                'id': item['id'],
                'name': item['name'],
                'path': current_path,
                'webUrl': item.get('webUrl', ''),
                'lastModifiedDateTime': item.get('lastModifiedDateTime', ''),
                'size': item.get('size', 0)
            })

    return all_files


def search_files(query: str, max_results: int = 20) -> list[dict]:
    """Search for files by name."""
    url = f"https://graph.microsoft.com/v1.0/me/drive/root/search(q='{query}')?$top={max_results}"
    data = _api_get(url)
    return data.get("value", [])


def get_file_by_path(file_path: str) -> dict:
    """Get file metadata by path."""
    return _get_by_path(file_path)


def _download_file_content(download_url: str) -> bytes:
    """Download file content from a download URL."""
    return _authorized_get(download_url).content


def read_file_by_path(file_path: str, max_chars: int = 100000) -> str:
    """
    Read file content by path.

    Supports text files, PDFs and Office files (.docx, .xlsx, .pptx). A missing
    path raises FileNotFoundError, a folder IsADirectoryError, any other type
    UnsupportedFileType.
    """
    try:
        file_info = get_file_by_path(file_path)
    except requests.exceptions.HTTPError as exc:
        if exc.response is not None and exc.response.status_code == 404:
            raise FileNotFoundError(f"No OneDrive file at '{file_path}'.") from exc
        raise

    if 'folder' in file_info:
        raise IsADirectoryError(f"'{file_path}' is a OneDrive folder; list it with onedrive_list_folder.")

    file_name = file_info.get('name', file_path)
    download_url = file_info.get('@microsoft.graph.downloadUrl')
    if not download_url:
        raise FileNotFoundError(f"OneDrive gives no download URL for '{file_path}'.")

    ext = Path(file_name).suffix.lower()
    extract = EXTRACTORS.get(ext.lstrip('.'))
    is_text = ext in TEXT_EXTENSIONS or file_info.get('file', {}).get('mimeType', '').startswith('text/')
    if not extract and not is_text:
        raise UnsupportedFileType(file_name, ext or 'extension-less')

    content = _download_file_content(download_url)
    text = extract(content) if extract else content.decode('utf-8')
    if len(text) > max_chars:
        text = text[:max_chars] + f"\n\n... [truncated, {len(text)} total chars]"
    return text


# Quick test when run directly
if __name__ == "__main__":
    print("Testing OneDrive connection...")
    token = authenticate()
    print("✓ Authenticated successfully")

    items = list_root_items()
    print(f"✓ Found {len(items)} items in root:")
    for item in items:
        icon = "📁" if item.get("folder") else "📄"
        print(f"  {icon} {item['name']}")
