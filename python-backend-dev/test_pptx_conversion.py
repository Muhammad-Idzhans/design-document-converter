"""PPTX-to-PDF conversion timeout and diagnostics (doc_styles.convert_pptx_to_pdf, design_doc_agents.process_initial_upload).

Synthetic fixtures only: no network, no real LibreOffice (a fake Popen stands in), no credentials. One POSIX-only test runs
real throw-away processes to prove a timed-out LibreOffice process tree is fully stopped.
"""
import test_offline  # noqa: F401  (first: keeps tests offline)
import contextlib
import io
import os
import stat
import subprocess
import tempfile
import textwrap
import time
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

ENV = {"COSMOS_DB_URI": "", "COSMOS_DB_KEY": "", "AZURE_STORAGE_CONNECTION_STRING": "",
       "AGENT_OPENAI_ENDPOINT": "", "AGENT_OPENAI_KEY": "", "AGENT_ASSISTANT_ID": "", "ENTRA_RENDER_SECRET": ""}
with patch.dict("os.environ", ENV):
    import design_doc_agents
    import doc_styles

ENV_NAME = doc_styles.PPTX_CONVERSION_TIMEOUT_ENV
SECRET = "s3cr3t-value-0123456789"
CUSTOMER_FILE = "Acme-Confidential-Roadmap.pptx"


def make_popen(communicate, pid=4242):
    """A Popen stand-in. `communicate(proc, timeout)` decides the first outcome; the clean-up call after a kill gets
    empty output. All instances are kept in `.instances` so a test can read the timeout it was given."""
    class FakePopen:
        instances = []

        def __init__(self, cmd, **options):
            self.cmd, self.options, self.pid, self.returncode, self.timeouts = cmd, options, pid, None, []
            FakePopen.instances.append(self)

        def communicate(self, timeout=None):
            self.timeouts.append(timeout)
            if self.returncode == -9:  # reaping call after the kill
                return b"", b""
            return communicate(self, timeout)

        def kill(self):
            self.returncode = -9
    return FakePopen


def finished(exit_code, stderr=b""):
    def run(proc, timeout):
        proc.returncode = exit_code
        return b"", stderr
    return run


def timing_out(proc, timeout):
    raise subprocess.TimeoutExpired(proc.cmd, timeout, stderr=b"")


class Conversion(unittest.TestCase):
    """Runs convert_pptx_to_pdf in a temp folder with a fake soffice process."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.dir = Path(self.tmp.name)
        self.pptx = self.dir / f"source_{CUSTOMER_FILE}"
        self.pptx.write_bytes(b"synthetic")
        self.pdf = self.dir / "temp_thumbnail_source.pdf"
        self.profile = self.dir / "lo_profile_fake"
        self.profile.mkdir()
        self.terminate = Mock(return_value=b"")  # the real one signals a real pid: never let a fake pid reach it
        for patcher in (patch.object(doc_styles, "_get_soffice", return_value="/fake/soffice"),
                        patch.object(doc_styles, "_make_user_profile", return_value=str(self.profile)),
                        patch.object(doc_styles, "_terminate_process_tree", self.terminate)):
            patcher.start()
            self.addCleanup(patcher.stop)

    def convert(self, communicate, timeout_env=None):
        self.profile.mkdir(exist_ok=True)  # every run starts as the real one does: fresh profile, no earlier output
        self.pdf.unlink(missing_ok=True)
        popen = make_popen(communicate)
        env = {ENV_NAME: timeout_env} if timeout_env is not None else {}
        log = io.StringIO()
        with patch.dict("os.environ", env), patch.object(doc_styles.subprocess, "Popen", popen), \
                contextlib.redirect_stdout(log):
            if timeout_env is None:
                os.environ.pop(ENV_NAME, None)
            try:
                doc_styles.convert_pptx_to_pdf(str(self.pptx), str(self.pdf))
                error = None
            except Exception as e:  # the tests inspect the exact exception
                error = e
        return error, log.getvalue(), popen

    def writes_pdf(self, exit_code=0):
        def run(proc, timeout):
            proc.returncode = exit_code
            (self.dir / f"source_{CUSTOMER_FILE[:-5]}.pdf").write_bytes(b"%PDF-synthetic")
            return b"", b""
        return run

    # ------------------------------------------------------------------ timeout value
    def test_default_is_180_when_unset(self):
        error, log, popen = self.convert(self.writes_pdf())
        self.assertIsNone(error)
        self.assertEqual(popen.instances[0].timeouts, [180])
        self.assertIn("start timeout=180s", log)

    def test_default_is_180_when_empty_or_blank(self):
        for value in ("", "   "):
            with self.subTest(value=value):
                error, log, popen = self.convert(self.writes_pdf(), timeout_env=value)
                self.assertEqual(popen.instances[0].timeouts, [180])
                self.assertNotIn("ignoring invalid", log)

    def test_configured_value_is_used(self):
        for raw, seconds in (("600", 600), (" 600 ", 600), ("1", 1), ("3600", 3600), ("0600", 600)):
            with self.subTest(raw=raw):
                error, log, popen = self.convert(self.writes_pdf(), timeout_env=raw)
                self.assertIsNone(error)
                self.assertEqual(popen.instances[0].timeouts, [seconds])
                self.assertIn(f"start timeout={seconds}s", log)

    def test_invalid_values_fall_back_to_180_and_are_not_echoed(self):
        for raw in ("abc", "0", "-5", "12.5", "3601", "1e3", "99999999999999999999", "٦٠٠", "60 0", "inf", "nan"):
            with self.subTest(raw=raw):
                error, log, popen = self.convert(self.writes_pdf(), timeout_env=raw)
                self.assertIsNone(error, "an invalid value must not break the upload")
                self.assertEqual(popen.instances[0].timeouts, [180])
                self.assertIn("ignoring invalid PPTX_CONVERSION_TIMEOUT", log)
                self.assertIn("using the default 180s", log)
                if raw in ("abc", "1e3", "99999999999999999999", "٦٠٠", "inf", "nan"):
                    self.assertNotIn(raw, log, "an invalid value must not be echoed into the log")

    # ------------------------------------------------------------------ outcomes
    def test_success_renames_output_logs_and_removes_profile(self):
        error, log, popen = self.convert(self.writes_pdf(), timeout_env="600")
        self.assertIsNone(error)
        self.assertTrue(self.pdf.exists())
        self.assertFalse(self.profile.exists(), "the throw-away LibreOffice profile must be removed")
        self.assertRegex(log, r"\[pptx_to_pdf\] start timeout=600s input_bytes=9")
        self.assertRegex(log, r"\[pptx_to_pdf\] ok duration=\d+\.\d+s exit_code=0 pdf_bytes=14")
        self.terminate.assert_not_called()
        command = popen.instances[0].cmd
        self.assertEqual(command[0], "/fake/soffice")
        self.assertIn("--convert-to", command)
        self.assertEqual(command[-1], os.path.abspath(str(self.pptx)))
        self.assertTrue(popen.instances[0].options.get("start_new_session") or os.name == "nt")

    def test_timeout_message_shows_the_default_and_the_configured_duration(self):
        for env, expected in ((None, 180), ("600", 600), ("45", 45)):
            with self.subTest(env=env):
                error, log, popen = self.convert(timing_out, timeout_env=env)
                self.assertIsInstance(error, doc_styles.PptxConversionTimeout)
                self.assertIsInstance(error, RuntimeError)
                self.assertEqual(str(error), f"PPTX to PDF conversion timed out ({expected}s).")
                self.assertEqual(popen.instances[0].timeouts, [expected])
                self.assertIn(f"timeout after", log)
                self.assertIn(f"(limit {expected}s)", log)
                self.assertFalse(self.profile.exists())

    def test_timeout_hands_the_process_to_the_tree_cleanup_exactly_once(self):
        error, log, popen = self.convert(timing_out, timeout_env="30")
        self.assertIsInstance(error, doc_styles.PptxConversionTimeout)
        self.terminate.assert_called_once_with(popen.instances[0])

    def test_success_and_failure_do_not_trigger_the_kill(self):
        self.convert(self.writes_pdf())
        self.convert(finished(81))
        self.terminate.assert_not_called()

    def test_nonzero_exit_reports_the_exit_code_and_a_sanitized_reason(self):
        stderr = (f"Error: could not load {self.pptx} for user {self.dir}/x.pdf token={SECRET} "
                  f"Authorization: Bearer {SECRET}\nsecond line").encode()
        error, log, popen = self.convert(finished(81, stderr))
        self.assertIs(type(error), RuntimeError)
        self.assertEqual(str(error), "PPTX to PDF conversion failed: LibreOffice exited with code 81")
        self.assertIn("exit_code=81", log)
        self.assertIn("failed after", log)
        self.assertIn("<path>", log)
        for private in (SECRET, CUSTOMER_FILE, str(self.pptx), str(self.dir)):
            self.assertNotIn(private, log)
        self.assertTrue(all(line.startswith("[pptx_to_pdf] ") for line in log.splitlines()), "one log line per event")
        self.assertFalse(self.profile.exists())
        self.terminate.assert_not_called()

    def test_missing_output_pdf_is_a_failure(self):
        error, log, popen = self.convert(finished(0))
        self.assertEqual(str(error), "PPTX to PDF conversion failed: LibreOffice conversion succeeded but output PDF not found.")
        self.assertIn("failed after", log)
        self.assertFalse(self.profile.exists())

    def test_launch_failure_is_reported_without_paths(self):
        def cannot_start(cmd, **options):
            raise PermissionError(13, f"Permission denied: '{self.pptx}'")
        log = io.StringIO()
        with patch.object(doc_styles.subprocess, "Popen", cannot_start), contextlib.redirect_stdout(log):
            with self.assertRaises(RuntimeError) as caught:
                doc_styles.convert_pptx_to_pdf(str(self.pptx), str(self.pdf))
        self.assertTrue(str(caught.exception).startswith("PPTX to PDF conversion failed:"))
        self.assertIn("PermissionError", log.getvalue())
        self.assertNotIn(CUSTOMER_FILE, log.getvalue())
        self.assertFalse(self.profile.exists())


class Sanitizer(unittest.TestCase):
    def test_known_paths_names_secrets_and_control_characters_are_removed(self):
        text = (f"open C:\\Users\\a\\{CUSTOMER_FILE} and /home/site/{CUSTOMER_FILE}\n\tAccountKey={SECRET};x "
                f"api-key: {SECRET} password={SECRET} Bearer {SECRET}\x00\x1b")
        clean = doc_styles.sanitize_diagnostic(text, f"C:\\Users\\a\\{CUSTOMER_FILE}", f"/home/site/{CUSTOMER_FILE}", CUSTOMER_FILE)
        for private in (SECRET, CUSTOMER_FILE, "C:\\Users", "/home/site", "\n", "\t", "\x00", "\x1b"):
            self.assertNotIn(private, clean)
        self.assertIn("<path>", clean)
        self.assertIn("AccountKey=<redacted>", clean)

    def test_both_slash_styles_of_a_path_are_replaced(self):
        clean = doc_styles.sanitize_diagnostic("a C:/Work/Docs/x.pptx b C:\\Work\\Docs\\x.pptx", "C:\\Work\\Docs\\x.pptx")
        self.assertNotIn("Work", clean)

    def test_text_is_cut_and_bytes_are_accepted(self):
        clean = doc_styles.sanitize_diagnostic(b"x" * 1000, limit=50)
        self.assertEqual(len(clean), 53)
        self.assertTrue(clean.endswith("..."))
        self.assertEqual(doc_styles.sanitize_diagnostic(b"\xff\xfe ok"), "\ufffd\ufffd ok")

    def test_very_short_strings_are_not_used_as_paths(self):
        self.assertEqual(doc_styles.sanitize_diagnostic("a banana", "a"), "a banana")


class UploadFailureLogging(unittest.TestCase):
    def test_failure_log_names_the_task_and_place_but_not_the_file_and_record_is_unchanged(self):
        with tempfile.TemporaryDirectory() as tmp:
            task_dir = Path(tmp) / "dev-abc123"
            file_path = str(task_dir / f"source_{CUSTOMER_FILE}")
            reason = f"PPTX to PDF conversion failed: LibreOffice exited with code 81 for {file_path} token={SECRET}"
            update = Mock()
            log = io.StringIO()
            with patch.object(design_doc_agents, "update_task", update), patch.object(design_doc_agents, "require_pptx"), \
                    patch.object(design_doc_agents, "generate_slide_thumbnails", side_effect=RuntimeError(reason)), \
                    contextlib.redirect_stdout(log):
                design_doc_agents.process_initial_upload("dev-abc123", file_path, None, f"source_{CUSTOMER_FILE}", task_dir)
        out = log.getvalue()
        self.assertIn("[process_initial_upload] FAILED task=dev-abc123 RuntimeError at ", out)
        self.assertIn("LibreOffice exited with code 81", out)
        for private in (SECRET, CUSTOMER_FILE, file_path):
            self.assertNotIn(private, out)
        final = update.call_args_list[-1].args
        self.assertEqual(final[0], "dev-abc123")
        self.assertEqual(final[1], {"status": "failed", "step_name": "Upload Failed", "error": reason})

    def test_success_path_logs_nothing_extra(self):
        with tempfile.TemporaryDirectory() as tmp:
            update = Mock()
            log = io.StringIO()
            with patch.object(design_doc_agents, "update_task", update), patch.object(design_doc_agents, "require_pptx"), \
                    patch.object(design_doc_agents, "generate_slide_thumbnails"), \
                    patch.object(design_doc_agents, "extract_preview", return_value={"slides": []}), \
                    contextlib.redirect_stdout(log):
                design_doc_agents.process_initial_upload("dev-ok", "f.pptx", None, "f.pptx", Path(tmp))
        self.assertEqual(log.getvalue(), "")
        self.assertEqual(update.call_args_list[-1].args[1]["status"], "upload_complete")


@unittest.skipUnless(os.name == "posix" and os.path.isdir("/proc"), "needs POSIX process groups and /proc")
class RealProcessTreeCleanup(unittest.TestCase):
    """A launcher that starts a long-running child, like soffice -> soffice.bin. After the timeout nothing may remain."""

    def alive(self, pid):
        try:
            with open(f"/proc/{pid}/stat") as f:
                return f.read().rsplit(")", 1)[1].split()[0] != "Z"  # a zombie is dead, only not collected yet
        except (FileNotFoundError, ProcessLookupError):
            return False

    def test_timeout_kills_the_launcher_and_its_child(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            pidfile = tmp / "child.pid"
            launcher = tmp / "fake-soffice"
            launcher.write_text(textwrap.dedent(f"""\
                #!/bin/sh
                sleep 300 &
                echo $! > "{pidfile}"
                sleep 300
                """))
            launcher.chmod(launcher.stat().st_mode | stat.S_IEXEC)
            pptx = tmp / "source_x.pptx"
            pptx.write_bytes(b"synthetic")
            started = time.monotonic()
            log = io.StringIO()
            with patch.dict("os.environ", {ENV_NAME: "2"}), patch.object(doc_styles, "_get_soffice", return_value=str(launcher)), \
                    contextlib.redirect_stdout(log):
                with self.assertRaises(doc_styles.PptxConversionTimeout) as caught:
                    doc_styles.convert_pptx_to_pdf(str(pptx), str(tmp / "out.pdf"))
            self.assertEqual(str(caught.exception), "PPTX to PDF conversion timed out (2s).")
            self.assertLess(time.monotonic() - started, 20)
            self.assertIn("exit_code=-9", log.getvalue())
            child = int(pidfile.read_text().strip())
            deadline = time.monotonic() + 5
            while self.alive(child) and time.monotonic() < deadline:
                time.sleep(0.1)
            self.assertFalse(self.alive(child), "the launcher's child process must not survive the timeout")


if __name__ == "__main__":
    unittest.main()
