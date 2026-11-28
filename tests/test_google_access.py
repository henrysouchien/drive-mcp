"""Agent-facing Google access: account in every result, redirects to the other
account, pasted URLs, word/content search, and strict argument names."""

import asyncio
import json
from unittest.mock import Mock, patch

import pytest
from mcp.server.fastmcp.exceptions import ToolError

from src import google_accounts, google_drive, server

MAIN = "main@example.com"
OTHER = "second@example.com"
SHEET = google_drive.GOOGLE_SHEET_MIME


def _per_account_services():
    """One mock Drive service per fake account, returned by authenticate."""
    services = {MAIN: Mock(name="main"), OTHER: Mock(name="second")}
    return services, lambda account=None: services[google_accounts.resolve(account)]


@pytest.mark.parametrize(
    "pasted",
    [
        "https://docs.google.com/document/d/1AbC_d-9/edit?usp=sharing",
        "https://docs.google.com/spreadsheets/d/1AbC_d-9/edit#gid=0",
        "https://docs.google.com/presentation/d/1AbC_d-9/edit",
        "https://docs.google.com/forms/d/1AbC_d-9/viewform",
        "https://drive.google.com/file/d/1AbC_d-9/view?usp=drive_link",
        "https://drive.google.com/drive/folders/1AbC_d-9",
        "https://drive.google.com/drive/u/0/folders/1AbC_d-9?usp=sharing",
        "https://drive.google.com/open?id=1AbC_d-9",
        "https://drive.google.com/uc?export=download&id=1AbC_d-9",
        "  1AbC_d-9  ",
    ],
)
def test_pasted_google_urls_resolve_to_the_bare_id(pasted):
    assert google_drive.normalize_id(pasted) == "1AbC_d-9"


def test_read_file_accepts_a_pasted_docs_url():
    service = Mock()
    service.files.return_value.get.return_value.execute.return_value = {
        "id": "1AbC", "name": "Brief", "mimeType": google_drive.GOOGLE_DOC_MIME,
    }

    with (
        patch.object(server.google_drive, "authenticate", return_value=service),
        patch.object(server.google_drive, "read_file_content", return_value="text") as read,
    ):
        result = server.gdrive_read_file(file_id="https://docs.google.com/document/d/1AbC/edit")

    assert result == f"Account: {MAIN}\n\nFile: Brief (ID 1AbC, Google Doc)\n\ntext"
    assert service.files.return_value.get.call_args.kwargs["fileId"] == "1AbC"
    read.assert_called_once_with(service, "1AbC", google_drive.GOOGLE_DOC_MIME, "Brief")


def test_list_folder_accepts_a_pasted_folder_url_and_names_the_account():
    service = Mock()
    service.files.return_value.get.return_value.execute.return_value = {
        "id": "F1", "name": "Course", "mimeType": google_drive.GOOGLE_FOLDER_MIME,
    }
    files = [{"id": "S1", "name": "Tracker", "mimeType": SHEET}]

    with (
        patch.object(server.google_drive, "authenticate", return_value=service),
        patch.object(server.google_drive, "list_files_in_folder", return_value=files) as listing,
    ):
        result = server.gdrive_list_folder(
            folder_id="https://drive.google.com/drive/u/0/folders/F1", account=OTHER
        )

    assert result.startswith(f"Account: {OTHER}\n")
    assert 'Sheets: pass spreadsheet="S1" to the gsheets_* tools' in result
    listing.assert_called_once_with(service, "F1")


def test_file_in_the_other_account_redirects_with_the_exact_call():
    services, authenticate = _per_account_services()
    found = {"id": "abc", "name": "Notes", "mimeType": "text/plain"}

    with (
        patch.object(server.google_drive, "authenticate", side_effect=authenticate),
        patch.object(
            server.google_drive,
            "resolve_file",
            side_effect=lambda service, **_: found if service is services[OTHER] else None,
        ),
        patch.object(server.google_drive, "download_file_to_path") as download,
    ):
        result = server.gdrive_download_file(local_path="/tmp", file_id="abc", dry_run=True)

    assert result == {
        "status": "error",
        "error_class": "InOtherAccount",
        "message": f"file 'abc' is not in {MAIN}; it is in {OTHER}.",
        "names_correction": {"account": f'Pass account="{OTHER}".'},
        "suggested_tool_calls": [
            {
                "name": "gdrive_download_file",
                "args": {"local_path": "/tmp", "file_id": "abc", "dry_run": True, "account": OTHER},
            }
        ],
        "account": MAIN,
    }
    download.assert_not_called()


def test_folder_named_in_the_other_account_redirects():
    services, authenticate = _per_account_services()
    folder = {"id": "F1", "name": "Courses", "mimeType": google_drive.GOOGLE_FOLDER_MIME}

    with (
        patch.object(server.google_drive, "authenticate", side_effect=authenticate),
        patch.object(
            server.google_drive,
            "resolve_folder",
            side_effect=lambda service, **_: folder if service is services[MAIN] else None,
        ),
    ):
        result = server.gdrive_list_folder(folder_name="Courses", account=OTHER)

    assert result["error_class"] == "InOtherAccount"
    assert result["account"] == OTHER
    assert result["suggested_tool_calls"] == [
        {"name": "gdrive_list_folder", "args": {"folder_name": "Courses", "account": MAIN}}
    ]


class _FakeFiles:
    """files().list() that answers name, some-words-in-name and fullText queries from fixed lists."""

    def __init__(self, name_hits, content_hits, partial_hits=()):
        self.hits = {"name": name_hits, "fullText": content_hits, "partial": list(partial_hits)}
        self.calls = []

    def list(self, **kwargs):
        self.calls.append(kwargs)
        if "fullText contains" in kwargs["q"]:
            field = "fullText"
        else:
            field = "partial" if " or " in kwargs["q"] else "name"
        return Mock(execute=Mock(return_value={"files": self.hits[field][: kwargs["pageSize"]]}))


def _search_service(name_hits, content_hits, partial_hits=()):
    files = _FakeFiles(name_hits, content_hits, partial_hits)
    service = Mock()
    service.files.return_value = files
    return service, files


def test_search_matches_every_word_in_names_first_then_contents():
    a, b, c = ({"id": key, "name": key} for key in "abc")
    service, files = _search_service([a], [a, b, c])

    hits = google_drive.search_files(service, "Henry's  course worksheets", max_results=2)

    assert [(hit["id"], hit["match"]) for hit in hits] == [("a", "name"), ("b", "content")]
    name_call, any_word_call, content_call = files.calls
    assert any_word_call["q"] == (
        "(name contains 'course' or name contains 'worksheet') and trashed = false"
    )
    assert name_call["q"] == (
        "name contains 'course' and name contains 'worksheet' and trashed = false"
    )
    assert content_call["q"] == (
        "fullText contains 'course' and fullText contains 'worksheets' and trashed = false"
    )
    for call in files.calls:
        assert call["corpora"] == "allDrives" and call["includeItemsFromAllDrives"] is True
        assert "orderBy" not in call


def test_search_skips_the_content_query_when_names_fill_max_results():
    service, files = _search_service([{"id": "a", "name": "a"}], [])

    hits = google_drive.search_files(service, "a", max_results=1)

    assert [hit["id"] for hit in hits] == ["a"]
    assert len(files.calls) == 1


def test_search_ranks_names_holding_most_of_the_words_before_content_hits():
    folder = google_drive.GOOGLE_FOLDER_MIME
    doc = google_drive.GOOGLE_DOC_MIME
    partial = [
        {"id": "one", "name": "Old worksheet", "mimeType": doc, "modifiedTime": "2026-03-01"},
        {"id": "two", "name": "Accelerator worksheet v1", "mimeType": doc, "modifiedTime": "2026-01-01"},
        {"id": "new", "name": "Accelerator worksheet v2", "mimeType": doc, "modifiedTime": "2026-02-01"},
        {"id": "dir", "name": "Stock Investor Accelerator", "mimeType": folder, "modifiedTime": "2025-01-01"},
        {"id": "sia", "name": "stock investor accelerator notes", "mimeType": doc, "modifiedTime": "2026-04-01"},
    ]
    email = {"id": "mail", "name": "Welcome email", "mimeType": doc}
    service, _ = _search_service([], [email], partial)

    hits = google_drive.search_files(service, "Stock Investor Accelerator worksheet")

    assert [(hit["id"], hit["match"]) for hit in hits] == [
        ("dir", "name (3 of 4 words)"),
        ("sia", "name (3 of 4 words)"),
        ("new", "name (2 of 4 words)"),
        ("two", "name (2 of 4 words)"),
        ("mail", "content"),
    ]


def test_two_word_search_offers_only_names_made_of_the_query_words():
    folder = google_drive.GOOGLE_FOLDER_MIME
    partial = [
        {"id": "other", "name": "Louise Henry - YouTube", "mimeType": folder},
        {"id": "x", "name": "YouTube", "mimeType": folder},
    ]
    service, _ = _search_service([], [], partial)

    hits = google_drive.search_files(service, "YouTube production")

    assert [(hit["id"], hit["match"]) for hit in hits] == [("x", "name (1 of 2 words)")]


def test_search_without_a_full_name_match_points_at_the_account_that_has_one():
    services, authenticate = _per_account_services()
    hits = [{"id": "D1", "name": "Notes", "mimeType": google_drive.GOOGLE_DOC_MIME, "match": "content"}]

    with (
        patch.object(server.google_drive, "authenticate", side_effect=authenticate),
        patch.object(server.google_drive, "search_files", return_value=hits),
        patch.object(
            server.google_drive,
            "search_names",
            side_effect=lambda service, *_: [{"id": "x"}] if service is services[OTHER] else [],
        ) as search_names,
    ):
        result = server.gdrive_search("canary doc")

    assert result.splitlines()[-1] == (
        f"No file name here holds all of these words. {OTHER} has 1 file named for them: "
        f'call gdrive_search(query="canary doc", account="{OTHER}").'
    )
    search_names.assert_called_once_with(services[OTHER], "canary doc", 20)


def test_search_with_a_full_name_match_does_not_probe_the_other_account():
    hits = [{"id": "D1", "name": "canary doc", "mimeType": google_drive.GOOGLE_DOC_MIME, "match": "name"}]

    with (
        patch.object(server.google_drive, "authenticate"),
        patch.object(server.google_drive, "search_files", return_value=hits),
        patch.object(server.google_drive, "search_names") as search_names,
    ):
        result = server.gdrive_search("canary doc")

    assert result.splitlines()[-1] == "   Match: name"
    search_names.assert_not_called()


def test_search_with_hits_says_when_onedrive_also_has_matches():
    hits = [{"id": "D1", "name": "book", "mimeType": google_drive.GOOGLE_DOC_MIME, "match": "name"}]

    def search(onedrive_hits):
        with (
            patch.object(server.google_drive, "authenticate"),
            patch.object(server.google_drive, "search_files", return_value=hits),
            patch.object(server.onedrive, "is_signed_in", return_value=True),
            patch.object(server.onedrive, "search_files", return_value=onedrive_hits),
        ):
            return server.gdrive_search("book")

    assert search([{"name": "book v2"}]).endswith('call onedrive_search(query="book").')
    assert "onedrive_search" not in search([])


def test_search_hits_say_how_they_matched_and_how_to_open_a_sheet():
    hits = [
        {"id": "S1", "name": "Course tracker", "mimeType": SHEET, "match": "name"},
        {"id": "D1", "name": "Notes", "mimeType": google_drive.GOOGLE_DOC_MIME, "match": "content"},
    ]

    with (
        patch.object(server.google_drive, "authenticate"),
        patch.object(server.google_drive, "search_files", return_value=hits),
    ):
        result = server.gdrive_search("course")

    assert result.splitlines()[:9] == [
        f"Account: {MAIN}",
        "",
        "Search results for 'course' (2 files):",
        "",
        "📄 Course tracker",
        "   ID: S1",
        "   Match: name",
        '   Sheets: pass spreadsheet="S1" to the gsheets_* tools',
        "📄 Notes",
    ]
    assert result.splitlines()[-1] == "   Match: content"


def test_empty_search_gives_the_call_for_the_other_account_that_has_hits():
    services, authenticate = _per_account_services()

    with (
        patch.object(server.google_drive, "authenticate", side_effect=authenticate),
        patch.object(
            server.google_drive,
            "search_files",
            side_effect=lambda service, *_: [{"id": "x"}, {"id": "y"}] if service is services[OTHER] else [],
        ),
    ):
        result = server.gdrive_search("tax return")

    assert result == (
        f"Account: {MAIN}\n\n"
        f"No files found matching 'tax return' in {MAIN} (file names and contents).\n"
        f'{OTHER} has 2 matching files: call gdrive_search(query="tax return", account="{OTHER}").'
    )


def test_empty_search_in_both_accounts_lists_next_steps():
    _, authenticate = _per_account_services()

    with (
        patch.object(server.google_drive, "authenticate", side_effect=authenticate),
        patch.object(server.google_drive, "search_files", return_value=[]),
        patch.object(server.onedrive, "is_signed_in", return_value=True),
    ):
        result = server.gdrive_search("manuscript")

    assert f"in {MAIN} or {OTHER}" in result
    assert "fewer or different words" in result
    assert "gdrive_list_folder" in result
    assert 'onedrive_search(query="manuscript")' in result


def test_empty_named_folder_points_to_the_other_accounts_full_one():
    services, authenticate = _per_account_services()
    folders = {
        MAIN: {"id": "E", "name": "Courses", "mimeType": google_drive.GOOGLE_FOLDER_MIME},
        OTHER: {"id": "F", "name": "Courses", "mimeType": google_drive.GOOGLE_FOLDER_MIME},
    }
    by_service = {id(services[email]): email for email in services}

    with (
        patch.object(server.google_drive, "authenticate", side_effect=authenticate),
        patch.object(
            server.google_drive,
            "resolve_folder",
            side_effect=lambda service, **_: folders[by_service[id(service)]],
        ),
        patch.object(
            server.google_drive,
            "list_files_in_folder",
            side_effect=lambda service, folder_id: [{"id": "1"}, {"id": "2"}] if folder_id == "F" else [],
        ),
    ):
        result = server.gdrive_list_folder(folder_name="Courses")

    assert result == (
        f"Account: {MAIN}\n\n"
        "Folder 'Courses' is empty.\n"
        f"{OTHER} has a folder 'Courses' with 2 items: "
        f'call gdrive_list_folder(folder_name="Courses", account="{OTHER}").'
    )


@pytest.mark.parametrize(
    ("tool", "arguments", "correction"),
    [
        ("gdrive_read_file", {"path": "x"}, {"path": "Use `file_id`."}),
        ("gdrive_read_file", {"spreadsheet_id": "x"}, {"spreadsheet_id": "Use `file_id`."}),
        ("gdrive_list_folder", {"folder": "x"}, {"folder": "Use `folder_id`."}),
        ("gdrive_search", {"q": "x", "limit": 5}, {"q": "Use `query`.", "limit": "Use `max_results`."}),
        ("gdrive_search", {"query": "x", "user": MAIN}, {"user": "Use `account`."}),
    ],
)
def test_guessed_argument_names_are_refused_with_the_real_name(tool, arguments, correction):
    with pytest.raises(ToolError) as raised:
        asyncio.run(server.mcp.call_tool(tool, arguments))

    error = json.loads(str(raised.value))
    assert error["error_class"] == "UnknownArgument"
    assert error["names_correction"] == correction


def test_tool_called_over_mcp_states_its_account():
    with (
        patch.object(server.google_drive, "authenticate"),
        patch.object(server.google_drive, "search_files", return_value=[{"id": "a", "name": "A"}]),
    ):
        result = asyncio.run(server.mcp.call_tool("gdrive_search", {"query": "a", "account": OTHER}))

    assert f"Account: {OTHER}" in json.dumps(result, default=str)
