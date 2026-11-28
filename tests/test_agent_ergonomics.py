"""What an agent sees from drive-mcp on its first tries: reads that say what they
read, listings that are complete and fit, previews that tell the truth, and
errors that carry the next call."""

import asyncio
import json
from pathlib import Path
from unittest.mock import Mock, patch

import pytest
from mcp.server.fastmcp.exceptions import ToolError

from src import google_accounts, google_drive, onedrive, server

MAIN = "main@example.com"
OTHER = "second@example.com"
DOC = google_drive.GOOGLE_DOC_MIME
SHEET = google_drive.GOOGLE_SHEET_MIME
FOLDER = google_drive.GOOGLE_FOLDER_MIME
SHORTCUT = google_drive.GOOGLE_SHORTCUT_MIME
DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


def _per_account_services():
    services = {MAIN: Mock(name="main"), OTHER: Mock(name="second")}
    return services, lambda account=None: services[google_accounts.resolve(account)]


def _read(item, text="body", **kwargs):
    """gdrive_read_file on a Drive that resolves to `item`."""
    with (
        patch.object(server.google_drive, "authenticate", return_value=Mock()),
        patch.object(server.google_drive, "resolve_file", return_value=item),
        patch.object(server.google_drive, "read_file_content", return_value=text) as read,
    ):
        return server.gdrive_read_file(**{"file_id": item["id"], **kwargs}), read


# --- search words and ranking ------------------------------------------------


def test_search_ignores_possessives_and_filler_words_and_matches_plurals():
    assert google_drive.search_words("Henry's YouTube production folder") == ["YouTube", "production"]
    assert google_drive.search_words("where are the course worksheets?") == ["course", "worksheets"]
    assert google_drive.search_words("the") == ["the"]
    assert google_drive.name_word("worksheets") == "worksheet"
    assert google_drive.name_word("class") == "class"


def test_name_matches_put_the_exact_name_first_then_folders_then_newest():
    hits = [
        {"id": "old", "name": "YouTube notes", "mimeType": DOC, "modifiedTime": "2024-01-01"},
        {"id": "new", "name": "YouTube plan", "mimeType": DOC, "modifiedTime": "2026-01-01"},
        {"id": "dir", "name": "Louise - YouTube", "mimeType": FOLDER, "modifiedTime": "2023-01-01"},
        {"id": "exact", "name": "YouTube", "mimeType": FOLDER, "modifiedTime": "2020-01-01"},
    ]
    service = Mock()
    service.files.return_value.list.return_value.execute.return_value = {"files": hits}

    ranked = google_drive.search_names(service, "youtube", 3)

    assert [hit["id"] for hit in ranked] == ["exact", "dir", "new"]


def test_a_pasted_link_as_search_query_returns_the_item_it_names():
    doc = {"id": "D1", "name": "Brief", "mimeType": DOC}
    with (
        patch.object(server.google_drive, "authenticate", return_value=Mock()),
        patch.object(server.google_drive, "resolve_file", return_value=doc) as resolve,
        patch.object(server.google_drive, "search_files") as search_files,
    ):
        result = server.gdrive_search("https://docs.google.com/document/d/D1/edit")

    assert "📄 Brief\n   ID: D1" in result
    assert 'gdrive_read_file(file_id="D1")' in result
    assert resolve.call_args.kwargs["file_id"] == "https://docs.google.com/document/d/D1/edit"
    search_files.assert_not_called()


def test_a_pasted_link_in_file_name_is_read_by_id():
    doc = {"id": "D1", "name": "Brief", "mimeType": DOC}
    with (
        patch.object(server.google_drive, "authenticate", return_value=Mock()),
        patch.object(server.google_drive, "resolve_file", return_value=doc) as resolve,
        patch.object(server.google_drive, "read_file_content", return_value="text"),
    ):
        result = server.gdrive_read_file(file_name="https://docs.google.com/document/d/D1/edit")

    assert result.endswith("\n\ntext")
    resolve.assert_called_once()
    assert resolve.call_args.kwargs["file_name"] is None


# --- listings ---------------------------------------------------------------


def test_folder_listing_reads_every_page():
    pages = [
        {"files": [{"id": str(i), "name": str(i), "mimeType": DOC} for i in range(100)], "nextPageToken": "p2"},
        {"files": [{"id": "last", "name": "last", "mimeType": DOC}]},
    ]
    service = Mock()
    service.files.return_value.list.return_value.execute.side_effect = pages

    files = google_drive.list_files_in_folder(service, "F")

    assert len(files) == 101
    assert service.files.return_value.list.call_args.kwargs["pageToken"] == "p2"


def _recursive(files, top_level=(), **kwargs):
    folder = {"id": "F", "name": "Course", "mimeType": FOLDER}
    with (
        patch.object(server.google_drive, "authenticate", return_value=Mock()),
        patch.object(server.google_drive, "resolve_folder", return_value=folder),
        patch.object(server.google_drive, "list_files_recursive", return_value=files),
        patch.object(server.google_drive, "list_files_in_folder", return_value=list(top_level)),
    ):
        return server.gdrive_list_folder_recursive(folder_id="F", **kwargs)


def _file(path, index=0):
    return {
        "id": f"id{index}", "name": path.rsplit("/", 1)[-1], "path": path, "mimeType": DOC,
        "modifiedTime": "2025-01-01", "webViewLink": f"https://docs.google.com/document/d/id{index}",
    }


def test_recursive_listing_keeps_only_paths_holding_the_query_words():
    files = [
        _file("Module 1/Module_1_Worksheets/Valuation", 1),
        _file("Module 1/Slides/Intro", 2),
        _file("Bonus/Risk-assessment-worksheet.pdf", 3),
    ]

    result = _recursive(files, query="worksheets")

    assert "(2 of 3 files)" in result
    assert "Module 1/Module_1_Worksheets/Valuation" in result
    assert "Bonus/Risk-assessment-worksheet.pdf" in result
    assert "Intro" not in result
    assert "Link:" not in result


def test_recursive_listing_too_long_to_show_gives_counts_per_subfolder_and_the_narrowing_call():
    files = [_file(f"Module {i % 2}/Doc {i}", i) for i in range(server._MAX_RECURSIVE_FILES + 1)]
    top = [{"id": "M0", "name": "Module 0", "mimeType": FOLDER}, {"id": "M1", "name": "Module 1", "mimeType": FOLDER}]

    result = _recursive(files, top_level=top)

    assert "📁 Module 0 (101 files)\n   ID: M0" in result
    assert "📁 Module 1 (100 files)\n   ID: M1" in result
    assert 'gdrive_list_folder_recursive(folder_id="F", query=' in result
    assert "Doc 7" not in result


# --- reading ----------------------------------------------------------------


def test_read_names_the_file_it_read():
    result, read = _read({"id": "D1", "name": "Brief", "mimeType": DOC})

    assert result == f"Account: {MAIN}\n\nFile: Brief (ID D1, Google Doc)\n\nbody"
    read.assert_called_once()


def test_read_follows_a_shortcut_to_its_target():
    shortcut = {"id": "S1", "name": "Brief (shortcut)", "mimeType": SHORTCUT, "shortcutDetails": {"targetId": "D1"}}
    target = {"id": "D1", "name": "Brief", "mimeType": DOC}
    with patch.object(server.google_drive, "get_file_metadata", return_value=target):
        result, read = _read(shortcut)

    assert "File: Brief (ID D1, Google Doc), opened through the shortcut 'Brief (shortcut)'" in result
    assert read.call_args.args[1] == "D1"


@pytest.mark.parametrize("via_shortcut", [False, True])
def test_reading_a_folder_points_at_listing_it(via_shortcut):
    folder = {"id": "F1", "name": "Book", "mimeType": FOLDER}
    item = (
        {"id": "S1", "name": "Book", "mimeType": SHORTCUT, "shortcutDetails": {"targetId": "F1"}}
        if via_shortcut
        else folder
    )
    with patch.object(server.google_drive, "get_file_metadata", return_value=folder):
        result, read = _read(item)

    assert result["error_class"] == "IsAFolder"
    assert result["suggested_tool_calls"] == [
        {"name": "gdrive_list_folder", "args": {"folder_id": "F1", "account": MAIN}}
    ]
    read.assert_not_called()


def test_read_extracts_the_text_of_a_word_file():
    with (
        patch.object(server.google_drive, "authenticate", return_value=Mock()),
        patch.object(server.google_drive, "resolve_file", return_value={"id": "W1", "name": "Script.docx", "mimeType": DOCX}),
        patch.object(google_drive, "_media_bytes", return_value=b"bytes") as media,
        patch.dict(google_drive.EXTRACTORS, {"docx": lambda content: "Dear reader"}),
    ):
        result = server.gdrive_read_file(file_id="W1")

    assert result.endswith("File: Script.docx (ID W1, Word document)\n\nDear reader")
    media.assert_called_once()


def test_read_of_an_image_offers_the_download_call():
    with (
        patch.object(server.google_drive, "authenticate", return_value=Mock()),
        patch.object(server.google_drive, "resolve_file", return_value={"id": "P1", "name": "logo.png", "mimeType": "image/png"}),
    ):
        result = server.gdrive_read_file(file_id="P1")

    assert result["error_class"] == "UnsupportedFileType"
    assert result["suggested_tool_calls"] == [
        {"name": "gdrive_download_file", "args": {"file_id": "P1", "local_path": "/tmp", "account": MAIN}}
    ]


def test_read_of_a_sheet_says_it_is_the_first_tab_and_names_the_gsheets_call():
    result, _ = _read({"id": "S1", "name": "Ideas", "mimeType": SHEET})

    assert (
        'Google Sheet: first tab only, as CSV. Other tabs and cell ranges: '
        f'gsheets_list_tabs(spreadsheet="S1", account="{MAIN}").'
    ) in result


def test_read_by_a_name_several_files_share_lists_the_others():
    first = {"id": "A", "name": "Outline.png", "mimeType": "text/plain", "parents": ["PA"]}
    second = {"id": "B", "name": "Outline.png", "mimeType": "text/plain", "parents": ["PB"]}
    with (
        patch.object(server.google_drive, "find_files_by_name", return_value=[first, second]),
        patch.object(
            server.google_drive,
            "get_parent_folder_name",
            side_effect=lambda service, item: {"PA": "Course", "PB": "Archive"}[item["parents"][0]],
        ),
    ):
        result, _ = _read(first, file_id=None, file_name="Outline.png")

    assert (
        "Note: 2 files are named 'Outline.png'. This one is in 'Course'. "
        "Others: ID B in 'Archive' (text/plain). Pass file_id to choose."
    ) in result


def test_a_truncated_read_says_how_to_get_the_rest():
    result, _ = _read({"id": "D1", "name": "Book", "mimeType": DOC}, text="x" * 50, max_chars=10)

    assert "[truncated at 10 of 50 characters. For all of it call again with max_chars=50" in result
    assert f'gdrive_download_file(file_id="D1", local_path="/tmp", account="{MAIN}")' in result


def test_an_id_in_neither_account_is_not_searched_for_as_words():
    with (
        patch.object(server.google_drive, "authenticate", return_value=Mock()),
        patch.object(server.google_drive, "resolve_file", return_value=None),
    ):
        result = server.gdrive_read_file(file_id="1nope")

    assert result["error_class"] == "FileNotFound"
    assert result["message"].startswith(f"No file with ID '1nope' in {MAIN} or {OTHER}.")
    assert result["suggested_tool_calls"] == []


def test_a_file_id_given_as_folder_offers_reading_it():
    item = {"id": "S1", "name": "Ideas", "mimeType": SHEET}
    with (
        patch.object(server.google_drive, "authenticate", return_value=Mock()),
        patch.object(server.google_drive, "resolve_folder", side_effect=google_drive.NotAFolder(item)),
    ):
        result = server.gdrive_list_folder(folder_id="S1")

    assert result["error_class"] == "NotAFolder"
    assert result["suggested_tool_calls"] == [
        {"name": "gdrive_read_file", "args": {"file_id": "S1", "account": MAIN}}
    ]


# --- writes: honest previews ------------------------------------------------


def test_move_preview_of_a_missing_destination_is_not_found_in_either_account():
    services, authenticate = _per_account_services()
    file_info = {"id": "f1", "name": "Plan", "mimeType": DOC, "parents": ["p"]}
    with (
        patch.object(server.google_drive, "authenticate", side_effect=authenticate),
        patch.object(server.google_drive, "resolve_file", return_value=file_info),
        patch.object(server.google_drive, "resolve_folder", return_value=None),
        patch.object(server.google_drive, "move_file") as move_file,
    ):
        result = server.gdrive_move(file_id="f1", destination_folder="Nowhere", dry_run=True)

    assert result["error_class"] == "FolderNotFound"
    move_file.assert_not_called()


def test_move_without_a_destination_names_moves_own_arguments():
    with (
        patch.object(server.google_drive, "authenticate", return_value=Mock()),
        patch.object(server.google_drive, "resolve_file", return_value={"id": "f1", "name": "Plan", "mimeType": DOC}),
    ):
        result = server.gdrive_move(file_id="f1", dry_run=True)

    assert result["error_class"] == "MissingReference"
    assert "destination_folder_id" in result["message"]
    assert "destination_folder" in result["message"]


@pytest.mark.parametrize("tool", ["gdrive_move", "gdrive_copy"])
def test_destination_only_in_the_other_account_is_one_error_not_a_redirect_loop(tool):
    services, authenticate = _per_account_services()
    file_info = {"id": "f1", "name": "Plan", "mimeType": DOC}
    folder = {"id": "D1", "name": "Studio", "mimeType": FOLDER}
    with (
        patch.object(server.google_drive, "authenticate", side_effect=authenticate),
        patch.object(
            server.google_drive,
            "resolve_file",
            side_effect=lambda service, **_: file_info if service is services[MAIN] else None,
        ),
        patch.object(
            server.google_drive,
            "resolve_folder",
            side_effect=lambda service, **_: folder if service is services[OTHER] else None,
        ),
    ):
        result = getattr(server, tool)(file_id="f1", destination_folder_id="D1", dry_run=True)

    assert result["error_class"] == "CrossAccountDestination"
    assert f"'Plan' is in {MAIN}, but folder 'Studio' is in {OTHER}" in result["message"]
    assert all(call["name"] != tool for call in result["suggested_tool_calls"])
    assert result["suggested_tool_calls"][0] == {
        "name": "gdrive_search", "args": {"query": "Studio", "account": MAIN}
    }


def test_share_preview_refuses_a_role_drive_does_not_have():
    with (
        patch.object(server.google_drive, "authenticate") as authenticate,
        patch.object(server.google_drive, "share_file") as share_file,
    ):
        result = server.gdrive_share(email="a@b.com", role="editor", file_id="f1", dry_run=True)

    assert result["error_class"] == "InvalidRole"
    assert result["suggested_tool_calls"] == [
        {"name": "gdrive_share", "args": {"email": "a@b.com", "role": "writer", "file_id": "f1", "dry_run": True}}
    ]
    authenticate.assert_not_called()
    share_file.assert_not_called()


def test_append_doc_previews_and_refuses_a_non_doc():
    doc = {"id": "D1", "name": "Notes", "mimeType": DOC}
    with (
        patch.object(server.google_drive, "authenticate", return_value=Mock()),
        patch.object(server.google_drive, "resolve_file", return_value=doc),
        patch.object(server.google_drive, "append_doc_text") as append,
    ):
        preview = server.gdrive_append_doc(text="\nhi", file_id="D1", dry_run=True)

    assert preview == {"dry_run": True, "would_append_to": "Notes", "file_id": "D1", "chars": 3, "account": MAIN}
    append.assert_not_called()

    with (
        patch.object(server.google_drive, "authenticate", return_value=Mock()),
        patch.object(server.google_drive, "resolve_file", return_value={**doc, "mimeType": SHEET}),
    ):
        refused = server.gdrive_append_doc(text="x", file_id="D1", dry_run=True)

    assert refused["error_class"] == "NotAGoogleDoc"


def test_append_doc_content_argument_is_corrected_to_text():
    with pytest.raises(ToolError) as raised:
        asyncio.run(server.mcp.call_tool("gdrive_append_doc", {"file_id": "D1", "content": "hi"}))

    error = json.loads(str(raised.value))
    assert error["names_correction"] == {"content": "Use `text`."}
    assert error["suggested_tool_calls"] == [
        {"name": "gdrive_append_doc", "args": {"file_id": "D1", "text": "hi"}}
    ]


# --- accounts ---------------------------------------------------------------


def test_list_accounts_marks_the_default():
    assert server.gdrive_list_accounts() == {
        "status": "ok",
        "accounts": [{"account": MAIN, "default": True}, {"account": OTHER, "default": False}],
    }


def test_a_misspelt_account_gets_the_same_call_with_the_close_email():
    result = server.gdrive_search("plan", account="second@example.con")

    assert result["error_class"] == "UnknownAccount"
    assert result["suggested_tool_calls"] == [
        {"name": "gdrive_search", "args": {"query": "plan", "account": OTHER}}
    ]


def test_an_alias_account_gets_the_same_call_once_per_account_and_nothing_runs():
    with patch.object(server.google_drive, "search_files") as search_files:
        result = server.gdrive_search("plan", account="personal")

    assert result["error_class"] == "UnknownAccount"
    assert [call["args"]["account"] for call in result["suggested_tool_calls"]] == [MAIN, OTHER]
    search_files.assert_not_called()


# --- OneDrive -----------------------------------------------------------------


@pytest.mark.parametrize(
    ("tool", "patched", "args"),
    [
        ("onedrive_read_file", "read_file_by_path", {"file_path": "Book/README.md"}),
        ("onedrive_list_folder", "list_folder_by_path", {"folder_path": "Book"}),
    ],
)
def test_onedrive_signed_out_says_only_the_user_can_renew_and_where_the_synced_copy_is(tool, patched, args):
    synced = Path("/Users/someone/Library/CloudStorage/OneDrive-Acme")
    with (
        patch.object(server.onedrive, patched, side_effect=onedrive.OneDriveSignedOut("signed out")),
        patch.object(server.onedrive, "synced_folders", return_value=[synced]),
    ):
        result = getattr(server, tool)(**args)

    assert result["error_class"] == "OneDriveSignedOut"
    assert "only the user can sign it in again" in result["message"]
    assert str(synced) in result["message"]
    assert result["suggested_tool_calls"] == []


def test_onedrive_results_name_the_microsoft_account():
    with (
        patch.object(server.onedrive, "search_files", return_value=[{"name": "Book.docx"}]),
        patch.object(server.onedrive, "signed_in_account", return_value="me@acme.com"),
    ):
        result = server.onedrive_search("book")

    assert result.startswith("OneDrive account: me@acme.com\n\n")


def test_onedrive_complete_reauth_without_a_flow_points_at_starting_one(tmp_path):
    with patch.object(server.onedrive, "AUTH_FLOW_FILE", tmp_path / "missing.json"):
        result = server.onedrive_complete_reauth()

    assert result["error_class"] == "NoReauthInProgress"
    assert result["suggested_tool_calls"] == [{"name": "onedrive_start_reauth", "args": {}}]


def test_empty_search_mentions_onedrive_only_where_it_can_help():
    _, authenticate = _per_account_services()
    synced = Path("/Users/someone/Library/CloudStorage/OneDrive-Acme")

    def search(signed_in, folders):
        with (
            patch.object(server.google_drive, "authenticate", side_effect=authenticate),
            patch.object(server.google_drive, "search_files", return_value=[]),
            patch.object(server.onedrive, "is_signed_in", return_value=signed_in),
            patch.object(server.onedrive, "synced_folders", return_value=folders),
        ):
            return server.gdrive_search("manuscript")

    assert 'onedrive_search(query="manuscript")' in search(True, [])
    signed_out_synced = search(False, [synced])
    assert "onedrive_search" not in signed_out_synced and str(synced) in signed_out_synced
    assert "OneDrive" not in search(False, [])


def test_onedrive_path_copied_from_a_web_link_is_retried_without_documents():
    import requests

    asked = []

    def api_get(url):
        asked.append(url)
        if "/root:/Documents/" in url:
            raise requests.exceptions.HTTPError(response=Mock(status_code=404))
        return {"value": [{"name": "chapters"}]}

    with patch.object(onedrive, "_api_get", side_effect=api_get):
        items = onedrive.list_folder_by_path("Documents/My Book/v2")

    assert items == [{"name": "chapters"}]
    assert asked[-1].endswith("/root:/My%20Book/v2:/children")
