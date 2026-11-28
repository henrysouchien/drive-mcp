"""Keep this repository's generic ``src`` package isolated in shared dev envs,
and keep tests away from the real Google sign-in store."""

from __future__ import annotations

import json
from pathlib import Path
import sys

import pytest


REPO_ROOT = Path(__file__).resolve().parents[1]
root_text = str(REPO_ROOT)
if root_text in sys.path:
    sys.path.remove(root_text)
sys.path.insert(0, root_text)

loaded_src = sys.modules.get("src")
loaded_path = Path(getattr(loaded_src, "__file__", "") or "/").resolve()
if loaded_src is not None and REPO_ROOT not in loaded_path.parents:
    for module_name in tuple(sys.modules):
        if module_name == "src" or module_name.startswith("src."):
            sys.modules.pop(module_name, None)


FAKE_DEFAULT_ACCOUNT = "main@example.com"
FAKE_OTHER_ACCOUNT = "second@example.com"


@pytest.fixture(autouse=True)
def fake_google_accounts(monkeypatch, tmp_path_factory):
    """Two signed-in fake accounts, so no test reads ~/.config/google-accounts."""
    from src import google_accounts

    store = tmp_path_factory.mktemp("google-accounts")
    token = {
        "type": "authorized_user",
        "client_id": "client",
        "client_secret": "secret",
        "refresh_token": "refresh",
        "scopes": ["scope-a"],
    }
    for email in (FAKE_DEFAULT_ACCOUNT, FAKE_OTHER_ACCOUNT):
        (store / f"{email}.json").write_text(json.dumps(token), encoding="utf-8")
    (store / "credentials.json").write_text("{}", encoding="utf-8")
    (store / "default").write_text(f"{FAKE_DEFAULT_ACCOUNT}\n", encoding="utf-8")
    monkeypatch.setattr(google_accounts, "ACCOUNTS_DIR", store)
    monkeypatch.setattr(google_accounts, "_cache", {})
    monkeypatch.delenv("GOOGLE_DEFAULT_ACCOUNT", raising=False)
    return store


@pytest.fixture(autouse=True)
def onedrive_signed_out(monkeypatch):
    """No test reaches the real OneDrive sign-in unless it says so."""
    from src import onedrive

    monkeypatch.setattr(onedrive, "is_signed_in", lambda: False)
