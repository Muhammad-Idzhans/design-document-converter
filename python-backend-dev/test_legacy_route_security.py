"""Offline security tests for the Design Document and Azure Resources routes of app_dev.

Task id validation, the trusted caller, task owners and the separation of environments. Synthetic data in temporary directories only: no Cosmos DB,
Blob Storage, Foundry or network. The tests are not part of the Docker image (.dockerignore allow-list).
"""

import test_offline  # noqa: F401  (first: keeps tests offline)
import asyncio
import atexit
import json
import os
import re
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch
from urllib.parse import quote, unquote

_TEMP = tempfile.mkdtemp(prefix="legacy-route-security-")
atexit.register(shutil.rmtree, _TEMP, ignore_errors=True)
SECRET = "synthetic-renderer-secret-0123456789-abcdefghij"  # 47 characters, not a real credential

# Import the application with cloud storage and the AI provider disabled, even when a .env is present. OUTPUT_DIR points
# at a temporary folder for the case that this module is the first to load config; every test also patches UPLOAD_DIR.
with patch.dict("os.environ", {"OUTPUT_DIR": _TEMP, "COSMOS_DB_URI": "", "COSMOS_DB_KEY": "",
                               "AZURE_STORAGE_CONNECTION_STRING": "", "AGENT_OPENAI_ENDPOINT": "",
                               "AGENT_OPENAI_KEY": "", "AGENT_ASSISTANT_ID": "", "ENTRA_RENDER_SECRET": SECRET}):
    import app_dev
import task_manager
from task_manager import ENTRA_DOCUMENT_TYPE

UUID_ID = "0b6e2f1c-3a4d-4e5f-8a9b-c0d1e2f30415"
VALID_IDS = ["abcdef012345", "dev-abcdef012345", "test-abcdef012345", "prod-abcdef012345", UUID_ID, "dev-" + UUID_ID]
# Percent-encoded as they travel on the wire; uvicorn decodes the path once before routing.
BAD_SEGMENTS = [
    "..", "%2e%2e", "%2E%2E", "%252e%252e", "%252e%252e%252f", "%2e%2e%5c%2e%2e", "..%5Csecret", "%5C..%5Csecret",
    "%5C%5Cserver%5Cshare", "C%3A%5CWindows", "%2Fetc%2Fpasswd", "%2e%2e%2fsecret", "dev-abcdef012345%2F..", "%00",
    "abcdef012345%00", "abcdef012345%0A", "abcdef012345%0D%0A", "%20", "%20%20", "%20abcdef012345", "abcdef012345%20",
    "abc%20def", "a%3Ab", "abcdef012345%3Aads", "abcdef012345.", ".abcdef012345", "abcdef01234", "abcdef0123456",
    "ABCDEF012345", "a" * 65, "f" * 200, "dev_abcdef012345", "development-abcdef012345", "DEV-abcdef012345",
    "dev-dev-abcdef012345", "entra-" + "a" * 32, "ENTRA-" + "a" * 32, "Entra-" + "a" * 12, "entra-m365-workspaces",
    quote("０１２３４５６７８９ａｂ"), quote("dev-０１２３４５６７８９ａｂ"), quote("ｅｎｔｒａ-" + "a" * 12),
    quote("abcdef012345\u202e"), "abcdef012345%00.docx", "%ef%bc%8e%ef%bc%8e",
]
THUMB = "secret.jpg"
OWNER, OTHER = "user-a", "user-b"
TRUSTED = [("authorization", "Bearer " + SECRET)]
AUTH = TRUSTED + [("x-entra-owner", OWNER)]
AS_GUEST = TRUSTED + [("x-entra-owner", OTHER)]
AS_OTHER = AS_GUEST + [("x-shared-history", "1")]
AS_LEGACY_READER = AS_OTHER + [("x-legacy-documents", "1")]
# The same cases are checked against the frontend's rules in nextjs-frontend/tests/legacy-api-auth.test.mjs.
ENVIRONMENTS = json.loads((Path(__file__).resolve().parent.parent / "nextjs-frontend" / "tests"
                           / "document-environment-cases.json").read_text(encoding="utf-8"))
JSON = [("content-type", "application/json")]


def asgi(method, raw_path, headers=AUTH, query=b"", body=None):
    """One raw request to the application, the way uvicorn builds it: the path is decoded once, the raw path is kept."""
    scope = {"type": "http", "asgi": {"version": "3.0"}, "http_version": "1.1", "method": method, "scheme": "http",
             "path": unquote(raw_path), "raw_path": raw_path.encode("ascii"), "query_string": query, "root_path": "",
             "headers": [(b"host", b"testserver"), *[(k.lower().encode(), v.encode()) for k, v in headers]],
             "client": ("testclient", 50000), "server": ("testserver", 80)}
    sent, body_sent, answered = [], False, asyncio.Event()

    async def receive():
        nonlocal body_sent
        if not body_sent:
            body_sent = True
            return {"type": "http.request", "body": body if body is not None else b"{}" if method == "POST" else b"", "more_body": False}
        await answered.wait()  # like a browser, which stays connected until the answer is complete
        return {"type": "http.disconnect"}

    async def send(message):
        sent.append(message)
        if message["type"] == "http.response.body" and not message.get("more_body", False):
            answered.set()

    async def run():
        await app_dev.app(scope, receive, send)

    asyncio.run(run())
    status = next(m["status"] for m in sent if m["type"] == "http.response.start")
    body = b"".join(m.get("body", b"") for m in sent if m["type"] == "http.response.body")
    return status, body


def running_as(prefix):
    """The backend as it runs in the environment with this id prefix."""
    return patch.multiple("task_manager", ENV_PREFIX=prefix), patch.object(app_dev, "ENV_PREFIX", prefix)


def snapshot(root):
    """Every file and directory below root, with the file contents."""
    found = {}
    for path in sorted(Path(root).rglob("*")):
        found[str(path)] = path.read_bytes() if path.is_file() else None
    return found


class TaskIdRule(unittest.TestCase):
    def test_every_id_the_app_has_issued_is_accepted(self):
        for task_id in VALID_IDS:
            self.assertIsNotNone(app_dev.TASK_ID_PATTERN.fullmatch(task_id), task_id)

    def test_nothing_else_is_accepted(self):
        for segment in BAD_SEGMENTS:
            task_id = unquote(segment)
            self.assertIsNone(app_dev.TASK_ID_PATTERN.fullmatch(task_id), repr(task_id))
            with self.assertRaises(app_dev.HTTPException) as caught:
                app_dev.task_dir_for(task_id)
            self.assertEqual((caught.exception.status_code, caught.exception.detail), (404, "Task not found"))
        # Ids a router would never pass to a handler (they hold a slash) are refused too when called directly.
        for task_id in ("../x", "/etc/passwd", "..\\x", "a/../b", "dev-abcdef012345/", "", " ", None, 12):
            with self.assertRaises(app_dev.HTTPException):
                app_dev.task_dir_for(task_id)

    def test_a_trailing_newline_is_not_tolerated(self):
        self.assertIsNone(app_dev.TASK_ID_PATTERN.fullmatch("abcdef012345\n"))
        self.assertIsNone(app_dev.TASK_ID_PATTERN.fullmatch("dev-abcdef012345\n"))

    def test_entra_ids_are_refused_by_the_helper_even_in_the_generated_shape(self):
        for task_id in ("entra-abcdef012345", "ENTRA-abcdef012345", "Entra-abcdef012345"):
            with self.assertRaises(app_dev.HTTPException):
                app_dev.task_dir_for(task_id)


class LegacyRouteSecurity(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(dir=_TEMP))
        self.upload = self.tmp / "api_uploads"
        self.upload.mkdir()
        # Files that must always survive: beside the upload folder, a sibling folder with a similar name, and other tasks.
        (self.tmp / THUMB).write_bytes(b"OUTSIDE SECRET")
        (self.tmp / "tasks_db.json").write_text("{}")
        (self.tmp / "api_uploads_evil" / "abcdef012345").mkdir(parents=True)
        (self.tmp / "api_uploads_evil" / "abcdef012345" / "keep.txt").write_text("evil sibling")
        self.records = {}
        self.bystander = self.make_task("bbbbbbbbbbbb")
        self.get_task = MagicMock(side_effect=lambda task_id: self.records.get(task_id))
        self.background = MagicMock()
        self.update_task = MagicMock(side_effect=lambda task_id, changes: self.records.setdefault(task_id, {}).update(changes))
        self.cosmos = MagicMock()
        patchers = [
            patch.object(app_dev, "UPLOAD_DIR", self.upload), patch.object(app_dev, "get_task", self.get_task),
            patch.object(app_dev, "background_processing", self.background),
            patch.object(app_dev, "update_task", self.update_task), *running_as(""),
            patch.object(app_dev, "cosmos_tasks_container", None), patch.object(app_dev, "BlobServiceClient", None),
            patch.dict("os.environ", {"ENTRA_RENDER_SECRET": SECRET, "AZURE_STORAGE_CONNECTION_STRING": ""}),
        ]
        for patcher in patchers:
            patcher.start()
            self.addCleanup(patcher.stop)
        self.assertEqual(app_dev.UPLOAD_DIR, self.upload)  # never operate on the real outputs folder
        self.links = []
        self.addCleanup(self.remove_links)

    def remove_links(self):
        for link in self.links:
            try:
                os.rmdir(link)
            except OSError:
                try:
                    os.unlink(link)
                except OSError:
                    pass
        shutil.rmtree(self.tmp, ignore_errors=True)

    def make_task(self, task_id, **record):
        folder = self.upload / task_id
        folder.mkdir(parents=True, exist_ok=True)
        (folder / "slide_1.jpg").write_bytes(b"thumbnail of " + task_id.encode())
        (folder / "Solution_Design_Document.docx").write_bytes(b"document of " + task_id.encode())
        (folder / "source_x.pptx").write_bytes(b"source")
        prefix = app_dev.TASK_ID_PATTERN.fullmatch(task_id)["prefix"] or ""
        self.records[task_id] = {"status": "completed", "documentType": "Design Document", "filename": "x.pptx",
                                 "owner": OWNER, "environment": prefix.rstrip("-") or "production", **record}
        return folder

    def link(self, name, target):
        """A directory link (symlink, or a junction on Windows); skips the test when the platform refuses both."""
        link = self.upload / name
        try:
            os.symlink(target, link, target_is_directory=True)
        except (OSError, NotImplementedError):
            if os.name != "nt":
                self.skipTest("directory links are not available")
            subprocess.run(["cmd", "/c", "mklink", "/J", str(link), str(target)], capture_output=True, check=False)
            if not link.exists():
                self.skipTest("directory links are not available")
        self.links.append(link)
        return link

    def delete(self, task_id, headers=None, query=b""):
        return self.at_home(task_id, lambda: self.delete_here(task_id, headers, query))

    def at_home(self, task_id, call):
        """call(), in the environment the task belongs to."""
        manager, app = running_as((app_dev.TASK_ID_PATTERN.fullmatch(task_id) or {"prefix": ""})["prefix"] or "")
        with manager, app:
            return call()

    def delete_here(self, task_id, headers=None, query=b""):
        return asgi("DELETE", "/api/tasks/" + quote(task_id, safe="-"), headers if headers is not None else AUTH, query)

    # ----- B1: malformed ids never reach the filesystem, Cosmos DB or Blob Storage ---------------------------------

    def test_malformed_ids_are_rejected_on_every_legacy_route_and_nothing_is_touched(self):
        before = snapshot(self.tmp)
        for segment in BAD_SEGMENTS:
            calls = {
                "thumbnails": asgi("GET", f"/api/thumbnails/{segment}/{THUMB}"),
                "process": asgi("POST", f"/api/process/{segment}", AUTH + JSON),
                "status": asgi("GET", f"/api/status/{segment}"),
                "download": asgi("GET", f"/api/download/{segment}"),
                "delete": asgi("DELETE", f"/api/tasks/{segment}", AUTH),
            }
            for route, (status, body) in calls.items():
                self.assertEqual(status, 404, f"{route} {segment!r}")
                self.assertNotIn(b"OUTSIDE SECRET", body, f"{route} {segment!r}")
                self.assertNotIn(b"evil sibling", body, f"{route} {segment!r}")
        self.get_task.assert_not_called()
        self.background.assert_not_called()
        self.assertEqual(snapshot(self.tmp), before)

    def test_the_dot_dot_thumbnail_request_cannot_read_a_file_beside_the_upload_folder(self):
        status, body = asgi("GET", f"/api/thumbnails/%2e%2e/{THUMB}")
        self.assertEqual(status, 404)
        self.assertNotEqual(body, b"OUTSIDE SECRET")

    def test_dot_dot_delete_cannot_remove_the_parent_of_the_upload_folder(self):
        for segment in ("..", "%2e%2e", ".", "%2e"):
            self.assertEqual(self.delete(unquote(segment))[0], 404)
            self.assertEqual(asgi("DELETE", f"/api/tasks/{segment}", AUTH)[0], 404)
        self.assertTrue((self.tmp / THUMB).exists() and self.upload.exists() and self.bystander.exists())

    def test_real_ids_still_work_on_every_route(self):
        for task_id in VALID_IDS:
            self.at_home(task_id, lambda: self.check_every_route(task_id))
        self.assertEqual((self.tmp / THUMB).read_bytes(), b"OUTSIDE SECRET")

    def check_every_route(self, task_id):
        folder = self.make_task(task_id)
        self.assertEqual(asgi("GET", f"/api/thumbnails/{task_id}/slide_1.jpg"), (200, b"thumbnail of " + task_id.encode()))
        self.assertEqual(asgi("GET", f"/api/thumbnails/{task_id}/missing.jpg")[0], 404)
        status, body = asgi("GET", f"/api/status/{task_id}")
        self.assertEqual(status, 200)
        self.assertIn(b'"status":"completed"', body)
        self.assertEqual(asgi("GET", f"/api/download/{task_id}", query=b"filename=preview"),
                         (200, b"document of " + task_id.encode()))
        self.background.reset_mock()
        self.records[task_id]["status"] = "upload_complete"
        self.assertEqual(asgi("POST", f"/api/process/{task_id}", AUTH + JSON), (200, b'{"status":"processing"}'))
        self.assertEqual(self.background.call_args.args, (task_id,))
        self.assertEqual(self.delete_here(task_id)[0], 200, task_id)
        self.assertFalse(folder.exists(), task_id)
        self.assertTrue(self.bystander.exists())

    def test_an_unknown_but_well_formed_id_is_an_ordinary_404(self):
        for route in (("GET", "/api/status/"), ("GET", "/api/download/"), ("POST", "/api/process/")):
            self.assertEqual(asgi(route[0], route[1] + "ffffffffffff", AUTH + JSON)[0], 404)

    def test_a_task_folder_that_is_a_link_to_somewhere_else_is_refused(self):
        outside = self.tmp / "linked_target"
        outside.mkdir()
        (outside / "keep.txt").write_text("kept")
        self.link("cccccccccccc", outside)
        self.link("dddddddddddd", self.tmp / "api_uploads_evil" / "abcdef012345")
        self.link("eeeeeeeeeeee", self.upload / "bbbbbbbbbbbb")  # another task's folder
        for task_id in ("cccccccccccc", "dddddddddddd", "eeeeeeeeeeee"):
            self.records[task_id] = {"status": "completed", "owner": OWNER, "environment": "production"}
            self.assertEqual(self.delete(task_id)[0], 404, task_id)
            self.assertEqual(asgi("GET", f"/api/thumbnails/{task_id}/keep.txt")[0], 404, task_id)
        self.assertEqual((outside / "keep.txt").read_text(), "kept")
        self.assertEqual((self.tmp / "api_uploads_evil" / "abcdef012345" / "keep.txt").read_text(), "evil sibling")
        self.assertTrue((self.bystander / "slide_1.jpg").exists())

    # ----- The trusted application's bearer ----------------------------------------------------------------------------

    def test_delete_without_the_trusted_bearer_fails_and_deletes_nothing(self):
        folder = self.make_task("dev-abcdef012345")
        before = snapshot(self.tmp)
        cases = {
            "no header": [], "wrong secret": [("authorization", "Bearer " + "x" * len(SECRET))],
            "secret without scheme": [("authorization", SECRET)], "lowercase scheme": [("authorization", "bearer " + SECRET)],
            "basic": [("authorization", "Basic " + SECRET)], "empty token": [("authorization", "Bearer ")],
            "scheme only": [("authorization", "Bearer")], "empty header": [("authorization", "")],
            "trailing space": [("authorization", "Bearer " + SECRET + " ")],
            "prefix of the secret": [("authorization", "Bearer " + SECRET[:-1])],
            "secret plus more": [("authorization", "Bearer " + SECRET + "x")],
            "two wrong headers": [("authorization", "Bearer a"), ("authorization", "Bearer b")],
            "wrong then right": [("authorization", "Bearer wrong"), ("authorization", "Bearer " + SECRET)],
            "other header name": [("x-authorization", "Bearer " + SECRET)],
        }
        for name, headers in cases.items():
            status, _ = self.delete("dev-abcdef012345", headers)
            self.assertEqual(status, 403, name)
        for query in (b"secret=" + SECRET.encode(), b"authorization=Bearer%20" + SECRET.encode(),
                      b"access_token=" + SECRET.encode(), b"ENTRA_RENDER_SECRET=" + SECRET.encode()):
            self.assertEqual(self.delete("dev-abcdef012345", [], query)[0], 403, query)
        self.assertTrue(folder.exists())
        self.assertEqual(snapshot(self.tmp), before)

    def test_delete_fails_closed_when_the_server_secret_is_unset_or_too_short(self):
        folder = self.make_task("dev-abcdef012345")
        for secret in (None, "", "x" * 31, "x" * 5):
            with patch.dict("os.environ"):
                if secret is None:
                    os.environ.pop("ENTRA_RENDER_SECRET", None)
                else:
                    os.environ["ENTRA_RENDER_SECRET"] = secret
                for header in ([], [("authorization", "Bearer " + (secret or ""))], [("authorization", "Bearer " + SECRET)]):
                    self.assertEqual(self.delete("dev-abcdef012345", header)[0], 503, (secret, header))
        self.assertTrue(folder.exists())
        with patch.dict("os.environ", {"ENTRA_RENDER_SECRET": "y" * 32}):  # the boundary: 32 characters is enough
            self.assertEqual(self.delete("dev-abcdef012345", [("authorization", "Bearer " + "y" * 32), AUTH[1]])[0], 200)
        self.assertFalse(folder.exists())

    def test_delete_with_the_trusted_bearer_removes_only_that_task_folder(self):
        folder = self.make_task("dev-abcdef012345")
        other = self.make_task("dev-111111111111")
        before = snapshot(self.tmp)
        status, body = self.delete("dev-abcdef012345")
        self.assertEqual(status, 200)
        self.assertIn(b'"status":"deleted"', body)
        self.assertIn(b'"local_deleted":true', body)
        self.assertFalse(folder.exists())
        # Everything except that task's own folder is exactly as it was.
        expected = {path: data for path, data in before.items()
                    if Path(path) != folder and folder not in Path(path).parents}
        self.assertEqual(snapshot(self.tmp), expected)
        self.assertTrue(other.exists() and self.bystander.exists() and (self.tmp / THUMB).exists())

    def test_the_same_secret_is_accepted_only_in_the_bearer_header(self):
        folder = self.make_task("dev-abcdef012345")
        self.assertEqual(self.delete("dev-abcdef012345", [], b"authorization=Bearer%20" + SECRET.encode())[0], 403)
        self.assertTrue(folder.exists())
        self.assertEqual(self.delete("dev-abcdef012345", TRUSTED)[0], 403)  # trusted, but for no user
        self.assertEqual(self.delete("dev-abcdef012345")[0], 200)

    def test_entra_ids_still_get_404_before_any_storage_work(self):
        cosmos = MagicMock()
        with patch.object(app_dev, "cosmos_tasks_container", cosmos):
            for task_id in ("entra-" + "a" * 32, "ENTRA-" + "a" * 32, "Entra-" + "a" * 12, "entra-m365-workspaces",
                            "entra-history"):
                self.assertEqual(self.delete(task_id)[0], 404, task_id)
        cosmos.read_item.assert_not_called()
        cosmos.upsert_item.assert_not_called()

    def test_a_well_formed_id_whose_record_is_a_microsoft_365_task_is_not_soft_deleted(self):
        folder = self.make_task("dev-abcdef012345")
        cosmos = MagicMock()
        cosmos.read_item.return_value = {"id": "dev-abcdef012345", "documentType": ENTRA_DOCUMENT_TYPE}
        with patch.object(app_dev, "cosmos_tasks_container", cosmos):
            self.assertEqual(self.delete("dev-abcdef012345")[0], 404)
        cosmos.upsert_item.assert_not_called()
        self.assertTrue(folder.exists())

    def test_a_valid_delete_still_soft_deletes_the_cosmos_record(self):
        folder = self.make_task("dev-abcdef012345")
        cosmos = MagicMock()
        stored = {"id": "dev-abcdef012345", "documentType": "Design Document", "blobPath": "x"}
        with patch.object(app_dev, "cosmos_tasks_container", cosmos):
            for other in ({}, {"owner": OTHER}, {"owner": OWNER, "environment": "production"},
                          {"owner": OWNER, "storage": {"container": "somewhere-else"}}):  # the stored record decides too
                cosmos.read_item.return_value = {**stored, **other}
                self.assertEqual(self.delete("dev-abcdef012345")[0], 404)
            cosmos.upsert_item.assert_not_called()
            cosmos.read_item.return_value = {**stored, "owner": OWNER}
            self.assertEqual(self.delete("dev-abcdef012345")[0], 200)
        saved = cosmos.upsert_item.call_args.args[0]
        self.assertEqual((saved["isDeleted"], saved["blobPath"]), (True, None))
        self.assertFalse(folder.exists())

    def test_a_deletion_that_fails_is_reported_and_can_be_repeated(self):
        folder = self.make_task("dev-abcdef012345", storage={"container": "recorded"})
        cosmos, service = MagicMock(), MagicMock()
        cosmos.read_item.side_effect = lambda **_: {"id": "dev-abcdef012345", "owner": OWNER, "blobPath": "x"}
        container = service.from_connection_string.return_value.get_container_client.return_value
        container.list_blobs.side_effect = lambda **_: [MagicMock()]
        with patch.object(app_dev, "cosmos_tasks_container", cosmos), patch.object(app_dev, "BlobServiceClient", service), \
                patch.dict("os.environ", {"AZURE_STORAGE_CONNECTION_STRING": "synthetic", "AZURE_BLOB_CONTAINER_NAME": "recorded"}):
            cosmos.read_item.side_effect, read = OSError("secret detail"), cosmos.read_item.side_effect
            self.assert_not_deleted(folder)
            container.delete_blob.assert_not_called()  # nothing goes while the record cannot be checked
            cosmos.read_item.side_effect = read
            container.delete_blob.side_effect = OSError("secret detail")
            self.assert_not_deleted(folder)
            cosmos.upsert_item.assert_not_called()  # the document still exists, so its record stays
            container.delete_blob.side_effect = None
            cosmos.upsert_item.side_effect = OSError("secret detail")
            self.assert_not_deleted(folder)
            cosmos.upsert_item.side_effect = None
            self.assertEqual(self.delete("dev-abcdef012345")[0], 200)
            # A document that failed before it was recorded has only its local files.
            missing = OSError()
            missing.status_code = 404
            cosmos.read_item.side_effect = missing
            self.make_task("dev-abcdef012345")
            self.assertEqual(self.delete("dev-abcdef012345")[0], 200)
        self.assertFalse(folder.exists())

    def test_a_failed_database_read_is_not_reported_as_a_missing_document(self):
        # A finished document is only in the database: its local copy was removed after it was saved.
        cosmos, missing = MagicMock(), OSError()
        missing.status_code = 404
        with patch.object(app_dev, "cosmos_tasks_container", cosmos), patch.object(app_dev, "get_task", task_manager.get_task), \
                patch.object(task_manager, "cosmos_tasks_container", cosmos), patch.object(task_manager, "load_tasks", dict):
            cosmos.read_item.side_effect = OSError("secret detail")
            status, body = self.delete("dev-abcdef012345")
            self.assertEqual((status, json.loads(body)["detail"]),
                             (503, "The document could not be deleted completely. Try again."))
            cosmos.read_item.side_effect = missing
            self.assertEqual(self.delete("dev-abcdef012345")[0], 404)
            cosmos.read_item.side_effect = lambda **_: {"id": "dev-abcdef012345", "owner": "somebody-else"}
            self.assertEqual(self.delete("dev-abcdef012345")[0], 403)
        cosmos.upsert_item.assert_not_called()

    def assert_not_deleted(self, folder):
        status, body = self.delete("dev-abcdef012345")
        self.assertEqual(status, 503)
        self.assertNotIn(b"secret detail", body)
        self.assertTrue(folder.exists())

    def test_every_route_except_the_health_checks_refuses_an_anonymous_request_before_reading_it(self):
        public = {route.path for route in app_dev.app.routes if route.path in app_dev.PUBLIC_PATHS}
        self.assertEqual(public, {"/", "/api/health"})
        routes = [route for route in app_dev.app.routes if route.path not in public]
        self.assertGreater(len(routes), 12)
        for route in routes:
            path = re.sub(r"\{[^}]+\}", "abcdef012345", route.path)
            for method in route.methods:
                for headers in ([], [("authorization", "Bearer wrong")], [("origin", "http://localhost:3000")],
                                [("x-entra-owner", OWNER)]):
                    self.assertEqual(asgi(method, path, headers + JSON, body=b"not even json")[0], 403, (method, path))
        self.get_task.assert_not_called()
        for path in ("/docs", "/redoc", "/openapi.json", "/api/unknown"):
            self.assertEqual((asgi("GET", path, [])[0], asgi("GET", path)[0]), (403, 404), path)
        self.assertEqual(asgi("GET", "/", [])[0], 200)

    # ----- Owners -----------------------------------------------------------------------------------------------------

    READS = (("GET", "/api/status/{}"), ("GET", "/api/download/{}"))
    CREATOR_ONLY = (("GET", "/api/thumbnails/{}/slide_1.jpg"), ("POST", "/api/process/{}"))
    DELETE = (("DELETE", "/api/tasks/{}"),)
    EVERY = READS + CREATOR_ONLY + DELETE

    def answers(self, requests, headers, task_id="abcdef012345"):
        return [asgi(method, path.format(task_id), headers + JSON)[0] for method, path in requests]

    def test_a_completed_document_is_shared_but_only_its_creator_can_generate_it(self):
        folder = self.make_task("abcdef012345")
        before = snapshot(self.tmp)
        self.assertEqual(self.answers(self.READS, AS_OTHER), [200, 200])
        self.assertEqual(self.answers(self.CREATOR_ONLY, AS_OTHER), [403] * 2)
        for flag in ([], [("x-shared-history", "")], [("x-shared-history", "0")], [("x-shared-history", "true")]):
            self.assertEqual(self.answers(self.EVERY, AS_GUEST + flag), [403] * 5)
        self.assertEqual(self.answers(self.EVERY, TRUSTED), [403] * 5)  # no user named
        self.assertEqual(self.answers(self.EVERY, AS_OTHER, "ffffffffffff"), [404] * 5)
        self.assertEqual(snapshot(self.tmp), before)
        self.assertEqual(self.answers(self.CREATOR_ONLY + self.DELETE, AUTH), [200, 409, 200])
        self.assertFalse(folder.exists())

    def test_everyone_can_delete_a_listed_document_and_only_that_one_goes(self):
        """Design Document and Azure Resources, finished or failed, whoever made it, against a database and a storage in memory."""
        target, near = "dev-abcdef012345", ("dev-abcdef012346", "dev-" + UUID_ID, "dev-bbbbbbbbbbbb")
        kinds = ("Design Document", "Final Configuration Document")
        for kind, status, owner in [(kind, status, owner) for kind in kinds for status in ("completed", "failed")
                                    for owner in (OWNER, OTHER, "visitor-" + UUID_ID, "", None, "missing")]:
            with self.subTest(kind=kind, status=status, owner=owner):
                database, stored = {}, {}
                for task_id in (target, *near):
                    self.make_task(task_id, status=status, documentType=kind, owner=owner)
                    database[task_id] = {"id": task_id, "taskId": task_id, "status": status, "documentType": kind, "owner": owner,
                                         "environment": "dev", "blobPath": task_id + "/x.docx", "cost_summary": {"total_cost_usd": 1.23}}
                    if owner == "missing":
                        del database[task_id]["owner"], self.records[task_id]["owner"]
                    stored.update({task_id + "/x.docx": b"x", task_id + "/slide_1.jpg": b"x"})
                stored["entra-history/entra-" + "a" * 32 + "/x.docx"] = b"x"
                before, files, folders = json.loads(json.dumps(database)), dict(stored), snapshot(self.upload)
                cosmos, service = MagicMock(), MagicMock()
                cosmos.read_item.side_effect = lambda item, partition_key: json.loads(json.dumps(database[item]))
                cosmos.upsert_item.side_effect = lambda record: database.update({record["id"]: record})
                container = service.from_connection_string.return_value.get_container_client.return_value

                def blob(name):
                    found = MagicMock()
                    found.name = name
                    return found

                container.list_blobs.side_effect = lambda name_starts_with: [blob(n) for n in stored if n.startswith(name_starts_with)]
                container.delete_blob.side_effect = stored.pop
                with patch.object(app_dev, "cosmos_tasks_container", cosmos), patch.object(app_dev, "BlobServiceClient", service), \
                        patch.dict("os.environ", {"AZURE_STORAGE_CONNECTION_STRING": "synthetic"}):
                    if owner != OTHER:
                        self.assertEqual(self.delete(target, AS_GUEST)[0], 403)  # without the frontend's mark
                    self.assertEqual((database, stored), (before, files))
                    self.assertEqual(self.delete(target, AS_OTHER)[0], 200)
                gone = database.pop(target)
                self.assertTrue(gone.pop("isDeleted") and gone.pop("deletedAt"))
                self.assertEqual(gone, {**before.pop(target), "blobPath": None})  # creator and cost stay as they were
                self.assertEqual(database, before)
                self.assertEqual(stored, {name: data for name, data in files.items() if not name.startswith(target + "/")})
                inside = str(self.upload / target)
                self.assertEqual(snapshot(self.upload), {path: data for path, data in folders.items()
                                                         if path != inside and not path.startswith(inside + os.sep)})

    def test_the_stored_record_also_has_to_be_finished_before_someone_else_deletes_it(self):
        folder = self.make_task("dev-abcdef012345")
        cosmos = MagicMock()
        stored = {"id": "dev-abcdef012345", "owner": OWNER, "status": "completed"}
        with patch.object(app_dev, "cosmos_tasks_container", cosmos):
            for change in ({"status": "processing"}, {"status": None}, {"environment": "production"},
                           {"storage": {"container": "another"}}, {"documentType": ENTRA_DOCUMENT_TYPE}):
                cosmos.read_item.return_value = {**stored, **change}
                self.assertEqual(self.delete("dev-abcdef012345", AS_OTHER)[0], 404, change)
        cosmos.upsert_item.assert_not_called()
        self.assertTrue(folder.exists())

    def test_an_unfinished_document_is_only_for_its_creator(self):
        self.make_task("abcdef012345")
        for status in ("processing_upload", "upload_complete", "processing", None, ["completed"]):
            self.records["abcdef012345"]["status"] = status
            self.assertEqual(self.answers(self.EVERY, AS_OTHER), [403] * 5, status)
            self.assertEqual(self.answers(self.READS, AUTH), [200, 200], status)
        self.records["abcdef012345"]["status"] = "failed"  # listed for everyone, but there is nothing to open
        self.assertEqual(self.answers(self.READS + self.CREATOR_ONLY, AS_OTHER), [403] * 4)
        self.background.assert_not_called()

    def test_a_document_without_a_creator_opens_only_when_marked_and_nobody_can_generate_it(self):
        folder = self.make_task("abcdef012345", cost_summary={"total_cost_usd": 1.23})
        record, files = self.records["abcdef012345"], snapshot(self.tmp)
        named_guest = AS_GUEST + [("x-legacy-documents", "1")]
        for owner in ("missing", None, ""):
            record["owner"] = owner
            if owner == "missing":
                del record["owner"]
            before = json.dumps(record)
            for headers in (AUTH, AS_GUEST, AS_OTHER, named_guest, AS_OTHER + [("x-legacy-documents", "true")]):
                self.assertEqual(self.answers(self.READS + self.CREATOR_ONLY, headers), [403] * 4, (owner, headers))
            for headers in (AUTH, AS_GUEST, named_guest):
                self.assertIn(b"cannot be changed or deleted", self.delete("abcdef012345", headers)[1])
            self.assertEqual(self.answers(self.EVERY, []), [403] * 5)  # not through the application
            self.assertEqual(self.answers(self.READS, AS_LEGACY_READER), [200, 200], owner)
            self.assertEqual(asgi("GET", "/api/download/abcdef012345", AS_LEGACY_READER)[1], b"document of abcdef012345")
            self.assertEqual(self.answers(self.CREATOR_ONLY, AS_LEGACY_READER), [403] * 2, owner)
            for unfinished in ({"status": "failed"}, {"status": "processing"}, {"isDeleted": True}):
                with patch.dict(record, unfinished):
                    self.assertEqual(self.answers(self.READS, AS_LEGACY_READER), [403, 403], unfinished)
            self.assertEqual(json.dumps(record), before)  # no creator is made up, and the locked cost stays
        self.update_task.assert_not_called()
        self.assertEqual(snapshot(self.tmp), files)
        self.assertTrue(folder.exists())

    def test_a_creator_that_cannot_be_read_opens_for_nobody(self):
        self.make_task("abcdef012345")
        for owner in (0, False, [], [OWNER], {}):
            self.records["abcdef012345"]["owner"] = owner
            for headers in (AUTH, AS_OTHER, AS_LEGACY_READER):
                self.assertEqual(self.answers(self.READS + self.CREATOR_ONLY, headers), [403] * 4, owner)

    def test_a_named_member_gets_no_more_than_others_from_documents_with_a_creator(self):
        self.make_task("abcdef012345")
        self.assertEqual(self.answers(self.READS + self.CREATOR_ONLY, AS_LEGACY_READER), [200, 200, 403, 403])
        self.records["abcdef012345"]["status"] = "processing"
        self.assertEqual(self.answers(self.EVERY, AS_LEGACY_READER), [403] * 5)

    def test_the_health_check_names_the_running_image(self):
        with patch.dict("os.environ", {"APP_VERSION": "abc123"}):
            self.assertEqual(json.loads(asgi("GET", "/api/health", [])[1]), {"status": "ok", "version": "abc123"})
            del os.environ["APP_VERSION"]  # the image sets it, a developer PC does not
            self.assertEqual(json.loads(asgi("GET", "/api/health", [])[1])["version"], "local")

    def test_new_tasks_record_the_owner_and_status_never_returns_it(self):
        def multipart(fields):
            parts = "".join(f'--b\r\nContent-Disposition: form-data; name="{name}"{extra}\r\n\r\n{value}\r\n'
                            for name, extra, value in fields)
            return dict(headers=AUTH + [("content-type", "multipart/form-data; boundary=b")], body=(parts + "--b--\r\n").encode())
        with patch.object(app_dev, "process_initial_upload"), patch.object(app_dev, "background_final_config_processing") as azure:
            upload = asgi("POST", "/api/upload", **multipart([("file", '; filename="../../x.pptx"', "x"),
                                                             ("logo", '; filename="l.p/../../n:g"', "x")]))
            config = asgi("POST", "/api/final-config/generate", **multipart(
                [("projectTitle", "", "p"), ("clientName", "", "c"), ("tenantId", "", "t"), ("armToken", "", "synthetic-arm"),
                 ("checkedKeys", "", "[]")]))
        self.assertEqual((upload[0], config[0]), (200, 200), (upload, config))
        for _, body in (upload, config):
            task_id = json.loads(body)["task_id"]
            self.assertEqual((self.records[task_id]["owner"], self.records[task_id]["environment"]), (OWNER, "production"))
            self.assertNotIn("synthetic-arm", json.dumps(self.records[task_id]))
            status = json.loads(asgi("GET", f"/api/status/{task_id}")[1])
            self.assertFalse({"owner", "file_path", "logo_path"} & set(status))
            self.assertEqual(asgi("GET", f"/api/status/{task_id}", AS_OTHER)[0], 403)
        self.assertEqual(azure.call_args.args[1], "synthetic-arm")
        outside = [p for p in self.tmp.rglob("*") if p.is_file() and p.name.startswith(("source_", "client_logo"))
                   and self.upload not in p.parents]
        self.assertEqual(outside, [])

    def test_a_started_or_finished_document_is_not_generated_again(self):
        self.make_task("abcdef012345", status="upload_complete")
        self.assertEqual(asgi("POST", "/api/process/abcdef012345", AUTH + JSON)[0], 200)
        for status in ("processing", "completed", "failed", None):
            self.records["abcdef012345"]["status"] = status or "processing_upload"
            self.assertEqual(asgi("POST", "/api/process/abcdef012345", AUTH + JSON)[0], 409)
        self.assertEqual(self.background.call_count, 1)

    # ----- Environments and stored files ------------------------------------------------------------------------------

    def test_only_documents_proven_to_belong_here_can_be_used(self):
        """Every shared case, on every route, in both environments, for the creator, a colleague and a named member."""
        for name, here in ENVIRONMENTS["environments"].items():
            manager, app = running_as(here["prefix"])
            with manager, app, patch.dict("os.environ", {"AZURE_BLOB_CONTAINER_NAME": here["container"]}):
                self.assertEqual(json.loads(asgi("GET", "/api/environment")[1]), here)
                for case in ENVIRONMENTS["cases"]:
                    allowed = case[name] == "here"
                    with self.subTest(here=name, case=case["note"]):
                        self.assertEqual(task_manager.in_this_environment(case["id"], case["record"]), allowed)
                        if not app_dev.TASK_ID_PATTERN.fullmatch(case["id"]):
                            continue
                        folder = self.make_task(case["id"])
                        self.records[case["id"]] = {"status": "completed", "owner": OWNER, **case["record"]}
                        for headers in (AUTH, AS_OTHER):
                            self.assertEqual(self.answers(self.READS, headers, case["id"]), [200 if allowed else 404] * 2)
                        self.assertEqual(self.answers(self.CREATOR_ONLY + self.DELETE, AUTH, case["id"]),
                                         [200, 409, 200] if allowed else [404] * 3)
                        self.assertEqual(folder.exists(), not allowed)
                        folder = self.make_task(case["id"])
                        self.records[case["id"]] = {"status": "completed", **case["record"]}
                        self.assertEqual(self.answers(self.EVERY, AS_LEGACY_READER, case["id"]),
                                         [200, 200, 403, 403, 200] if allowed else [404] * 5)
                        self.assertEqual(folder.exists(), not allowed)
        self.background.assert_not_called()

    def test_a_download_reads_only_the_container_of_this_environment(self):
        for exists in (True, False):
            service = MagicMock()
            blob = service.from_connection_string.return_value.get_blob_client
            blob.return_value.exists.return_value = exists
            blob.return_value.download_blob.return_value.readall.return_value = b"stored"
            shutil.rmtree(self.make_task("abcdef012345", storage={"container": "configured"},
                                         blobPath="abcdef012345/Solution_Design_Document.docx"))
            with patch.object(app_dev, "BlobServiceClient", service), patch.dict("os.environ", {
                    "AZURE_STORAGE_CONNECTION_STRING": "synthetic", "AZURE_BLOB_CONTAINER_NAME": "configured"}):
                answer = asgi("GET", "/api/download/abcdef012345", AS_OTHER)
                self.assertEqual(answer if exists else answer[0], (200, b"stored") if exists else 404)
                blob.assert_called_once_with("configured", "abcdef012345/Solution_Design_Document.docx")
                self.records["abcdef012345"]["storage"] = {"container": "other"}
                self.assertEqual(asgi("GET", "/api/download/abcdef012345", AS_OTHER)[0], 404)
                blob.assert_called_once()

    def test_delete_uses_only_the_container_of_this_environment_and_only_its_files(self):
        for storage in ({"container": "configured"}, None):
            self.make_task("dev-abcdef012345", storage=storage)
            service = MagicMock()
            container = service.from_connection_string.return_value.get_container_client
            container.return_value.list_blobs.return_value = [MagicMock()]
            with patch.object(app_dev, "BlobServiceClient", service), patch.dict("os.environ", {
                    "AZURE_STORAGE_CONNECTION_STRING": "synthetic", "AZURE_BLOB_CONTAINER_NAME": "configured"}):
                self.assertEqual(self.delete("dev-abcdef012345")[0], 200)
            container.assert_called_once_with("configured")
            container.return_value.list_blobs.assert_called_once_with(name_starts_with="dev-abcdef012345/")

    def test_a_record_cannot_lead_to_another_file(self):
        service = MagicMock()
        for blob in ("bbbbbbbbbbbb/Solution_Design_Document.docx", "../x.docx", "abcdef012345/../bbbbbbbbbbbb/x.docx",
                     "abcdef012345/tasks_db.json", "entra-history/x.docx", "abcdef012345/a/b.docx"):
            self.make_task("abcdef012345", blobPath=blob)
            with patch.object(app_dev, "BlobServiceClient", service), \
                    patch.dict("os.environ", {"AZURE_STORAGE_CONNECTION_STRING": "synthetic"}):
                self.assertEqual(asgi("GET", "/api/download/abcdef012345")[0], 404, blob)
        service.from_connection_string.assert_not_called()
        self.assertEqual(asgi("GET", "/api/thumbnails/abcdef012345/source_x.pptx")[0], 404)

    # ----- Azure Resources --------------------------------------------------------------------------------------------

    def test_the_azure_token_travels_in_its_own_header_and_the_shared_secret_is_never_sent_to_azure(self):
        with patch.object(app_dev, "get_azure_subscriptions", return_value=[]) as fetch:
            self.assertEqual(asgi("GET", "/api/azure/subscriptions")[0], 401)
            fetch.assert_not_called()
            self.assertEqual(asgi("GET", "/api/azure/subscriptions", AUTH + [("x-azure-authorization", "Bearer synthetic-arm")])[0], 200)
        fetch.assert_called_once_with("Bearer synthetic-arm")

    # ----- Server -----------------------------------------------------------------------------------------------------

    def test_idle_connections_outlive_azures_proxy(self):
        """Otherwise a status check now and then meets a connection that is just closing: error 502 for finished work."""
        dockerfile = Path(__file__).resolve().parent.parent / "python-backend-test" / "Dockerfile"
        command = json.loads(re.search(r"^CMD (\[.*\])$", dockerfile.read_text(encoding="utf-8"), re.M)[1])
        self.assertGreater(int(command[command.index("--timeout-keep-alive") + 1]), 230)


if __name__ == "__main__":
    unittest.main()
