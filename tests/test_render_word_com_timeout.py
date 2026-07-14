from __future__ import annotations

import json
import subprocess
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from word_diff_tool._word_com_helper import render_with_word
from word_diff_tool.render import RenderError, _render_with_libreoffice, _render_with_word_com


class WordComIsolationTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        folder = Path(self.temporary.name)
        self.source = folder / "source.docx"
        self.pdf = folder / "document.pdf"
        self.source.write_bytes(b"mock docx")

    def tearDown(self) -> None:
        self.temporary.cleanup()

    @staticmethod
    def _process(*, pid: int = 4321, returncode: int | None = 0) -> Mock:
        process = Mock()
        process.pid = pid
        process.returncode = returncode
        process.poll.return_value = returncode
        return process

    @patch("word_diff_tool.render.subprocess.run")
    @patch("word_diff_tool.render.subprocess.Popen")
    def test_timeout_kills_only_helper_tree_and_removes_partial_pdf(
        self,
        popen: Mock,
        run: Mock,
    ) -> None:
        process = self._process(returncode=None)
        calls = 0

        def communicate(**_: object) -> tuple[str, str]:
            nonlocal calls
            calls += 1
            if calls == 1:
                Path(popen.call_args.args[0][-1]).write_text(
                    json.dumps({"pid": 9876, "candidates": [8765, 9876]}),
                    encoding="ascii",
                )
                self.pdf.write_bytes(b"partial")
                raise subprocess.TimeoutExpired(["helper"], 7)
            return "", ""

        process.communicate.side_effect = communicate
        popen.return_value = process
        self.pdf.write_bytes(b"stale-or-partial")

        with patch("word_diff_tool.render.os.name", "nt"), self.assertRaisesRegex(
            RenderError,
            r"Microsoft Word timed out after 7s",
        ):
            _render_with_word_com(self.source, self.pdf, timeout_seconds=7)

        commands = [call.args[0] for call in run.call_args_list]
        self.assertEqual(
            commands,
            [
                ["taskkill", "/PID", "9876", "/T", "/F"],
                ["taskkill", "/PID", "4321", "/T", "/F"],
            ],
        )
        self.assertTrue(all("WINWORD.EXE" not in command for command in commands))
        self.assertTrue(all("8765" not in command for command in commands))
        process.kill.assert_called_once_with()
        self.assertFalse(self.pdf.exists())
        self.assertEqual(list(self.pdf.parent.glob("word-com-*.pid*")), [])

    @patch("word_diff_tool._word_com_helper._load_com_modules")
    def test_helper_disables_ui_macros_and_closes_word(self, load_modules: Mock) -> None:
        pythoncom = Mock()
        client = Mock()
        word = Mock()
        document = Mock()
        existing = Mock(ProcessId=111, CreationDate="20260714090000.000000+480")
        created = Mock(ProcessId=9876, CreationDate="20260714100000.000000+480")
        service = Mock()
        service.ExecQuery.side_effect = [[existing], [existing, created]]
        client.GetObject.return_value = service
        client.DispatchEx.return_value = word
        opened_paths: list[Path] = []

        def open_staged(path: str, **_: object) -> Mock:
            staged = Path(path)
            opened_paths.append(staged)
            self.assertEqual(staged.name, "source.docx")
            self.assertEqual(staged.read_bytes(), self.source.read_bytes())
            self.assertNotEqual(staged, self.source)
            return document

        word.Documents.Open.side_effect = open_staged
        load_modules.return_value = pythoncom, client
        pid_path = self.pdf.with_suffix(".pid")

        with patch("word_diff_tool._word_com_helper.sys.stderr") as stderr:
            render_with_word(self.source, self.pdf, pid_path)

        client.DispatchEx.assert_called_once_with("Word.Application")
        self.assertEqual(json.loads(pid_path.read_text(encoding="ascii"))["pid"], 9876)
        self.assertFalse(word.Visible)
        self.assertEqual(word.DisplayAlerts, 0)
        self.assertEqual(word.AutomationSecurity, 3)
        word.Documents.Open.assert_called_once_with(
            str(opened_paths[0]),
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
            Revert=False,
            NoEncodingDialog=True,
        )
        document.ExportAsFixedFormat.assert_called_once_with(
            OutputFileName=str(self.pdf),
            ExportFormat=17,
            OpenAfterExport=False,
        )
        document.Close.assert_called_once_with(SaveChanges=False)
        word.Quit.assert_called_once_with(SaveChanges=False)
        pythoncom.CoInitialize.assert_called_once_with()
        pythoncom.CoUninitialize.assert_called_once_with()
        self.assertFalse(opened_paths[0].exists())
        log = "".join(str(call.args[0]) for call in stderr.write.call_args_list)
        for stage in (
            "copy-start",
            "copy-done",
            "wmi-before",
            "dispatch-done",
            "pid-write-done",
            "security-done",
            "open-start",
            "open-done",
            "export-start",
            "export-done",
            "close-done",
            "quit-done",
        ):
            self.assertIn(f"word-com stage={stage}", log)
        self.assertNotIn(str(self.source), log)

    @patch("word_diff_tool._word_com_helper._load_com_modules")
    def test_helper_closes_word_when_export_raises(self, load_modules: Mock) -> None:
        pythoncom = Mock()
        client = Mock()
        word = Mock()
        document = Mock()
        document.ExportAsFixedFormat.side_effect = RuntimeError("export broke")
        existing = Mock(ProcessId=111, CreationDate="20260714090000.000000+480")
        created = Mock(ProcessId=9876, CreationDate="20260714100000.000000+480")
        service = Mock()
        service.ExecQuery.side_effect = [[existing], [existing, created]]
        client.GetObject.return_value = service
        client.DispatchEx.return_value = word
        word.Documents.Open.return_value = document
        load_modules.return_value = pythoncom, client

        with self.assertRaisesRegex(RuntimeError, "export broke"):
            render_with_word(self.source, self.pdf, self.pdf.with_suffix(".pid"))

        document.Close.assert_called_once_with(SaveChanges=False)
        word.Quit.assert_called_once_with(SaveChanges=False)
        pythoncom.CoUninitialize.assert_called_once_with()

    @patch("word_diff_tool._word_com_helper._load_com_modules")
    def test_helper_records_conflict_and_selects_unique_newest_word_pid(self, load_modules: Mock) -> None:
        pythoncom = Mock()
        client = Mock()
        word = Mock()
        document = Mock()
        existing = Mock(ProcessId=111, CreationDate="20260714090000.000000+480")
        older = Mock(ProcessId=222, CreationDate="20260714100000.000000+480")
        newest = Mock(ProcessId=333, CreationDate="20260714100001.000000+480")
        service = Mock()
        service.ExecQuery.side_effect = [[existing], [existing, older, newest]]
        client.GetObject.return_value = service
        client.DispatchEx.return_value = word
        word.Documents.Open.return_value = document
        load_modules.return_value = pythoncom, client
        pid_path = self.pdf.with_suffix(".pid")

        with patch("word_diff_tool._word_com_helper.sys.stderr") as stderr:
            render_with_word(self.source, self.pdf, pid_path)

        record = json.loads(pid_path.read_text(encoding="ascii"))
        self.assertEqual(record, {"pid": 333, "candidates": [222, 333]})
        self.assertIn("PID conflict", "".join(str(call.args[0]) for call in stderr.write.call_args_list))

    @patch("word_diff_tool._word_com_helper._load_com_modules")
    def test_helper_does_not_guess_when_new_word_pids_have_tied_dates(self, load_modules: Mock) -> None:
        pythoncom = Mock()
        client = Mock()
        word = Mock()
        same_date = "20260714100000.000000+480"
        first = Mock(ProcessId=222, CreationDate=same_date)
        second = Mock(ProcessId=333, CreationDate=same_date)
        service = Mock()
        service.ExecQuery.side_effect = [[], [first, second]]
        client.GetObject.return_value = service
        client.DispatchEx.return_value = word
        load_modules.return_value = pythoncom, client
        pid_path = self.pdf.with_suffix(".pid")

        with self.assertRaisesRegex(RuntimeError, "same CreationDate"):
            render_with_word(self.source, self.pdf, pid_path)

        word.Documents.Open.assert_not_called()
        word.Quit.assert_called_once_with(SaveChanges=False)
        self.assertFalse(pid_path.exists())

    @patch("word_diff_tool.render.subprocess.run")
    @patch("word_diff_tool.render.subprocess.Popen")
    def test_nonzero_helper_exit_removes_partial_pdf_and_reports_stderr(
        self,
        popen: Mock,
        run: Mock,
    ) -> None:
        process = self._process(returncode=23)

        def finish(**_: object) -> tuple[str, str]:
            Path(popen.call_args.args[0][-1]).write_text("9876", encoding="ascii")
            self.pdf.write_bytes(b"partial")
            return "", "COM export failed"

        process.communicate.side_effect = finish
        popen.return_value = process

        with patch("word_diff_tool.render.os.name", "nt"), self.assertRaisesRegex(
            RenderError,
            r"exit code 23.*COM export failed",
        ):
            _render_with_word_com(self.source, self.pdf, timeout_seconds=9)

        commands = [call.args[0] for call in run.call_args_list]
        self.assertEqual(
            commands,
            [
                ["taskkill", "/PID", "9876", "/T", "/F"],
                ["taskkill", "/PID", "4321", "/T", "/F"],
            ],
        )
        self.assertFalse(self.pdf.exists())
        self.assertEqual(list(self.pdf.parent.glob("word-com-*.pid*")), [])

    @patch("word_diff_tool.render.subprocess.Popen")
    def test_success_uses_hidden_helper_process_and_requires_nonempty_pdf(self, popen: Mock) -> None:
        process = self._process(returncode=0)

        def finish(**_: object) -> tuple[str, str]:
            self.pdf.write_bytes(b"%PDF-mock")
            return "", ""

        process.communicate.side_effect = finish
        popen.return_value = process

        with patch("word_diff_tool.render.os.name", "nt"):
            _render_with_word_com(self.source, self.pdf, timeout_seconds=11)

        self.assertEqual(self.pdf.read_bytes(), b"%PDF-mock")
        kwargs = popen.call_args.kwargs
        self.assertEqual(kwargs["creationflags"], subprocess.CREATE_NO_WINDOW)
        self.assertEqual(kwargs["encoding"], "utf-8")
        self.assertEqual(kwargs["errors"], "replace")
        self.assertIn("word_diff_tool._word_com_helper", popen.call_args.args[0])
        process.communicate.assert_called_once_with(timeout=11)
        self.assertEqual(list(self.pdf.parent.glob("word-com-*.pid*")), [])

    @patch("word_diff_tool.render.subprocess.Popen")
    def test_success_without_pdf_is_an_error_and_stale_pdf_is_not_reused(self, popen: Mock) -> None:
        process = self._process(returncode=0)
        process.communicate.return_value = "", ""
        popen.return_value = process
        self.pdf.write_bytes(b"stale")

        with self.assertRaisesRegex(RenderError, r"did not produce a non-empty PDF"):
            _render_with_word_com(self.source, self.pdf, timeout_seconds=5)

        self.assertFalse(self.pdf.exists())

    @patch("word_diff_tool.render.subprocess.Popen")
    @patch("word_diff_tool.render.subprocess.run")
    @patch("word_diff_tool.render.shutil.which")
    def test_libreoffice_path_remains_independent(
        self,
        which: Mock,
        run: Mock,
        popen: Mock,
    ) -> None:
        which.return_value = "soffice"

        def convert(command: list[str], **_: object) -> Mock:
            output = Path(command[command.index("--outdir") + 1])
            (output / "source.pdf").write_bytes(b"%PDF-libreoffice")
            return Mock(returncode=0, stdout="", stderr="")

        run.side_effect = convert

        _render_with_libreoffice(self.source, self.pdf, timeout_seconds=12)

        self.assertEqual(self.pdf.read_bytes(), b"%PDF-libreoffice")
        popen.assert_not_called()


if __name__ == "__main__":
    unittest.main()
