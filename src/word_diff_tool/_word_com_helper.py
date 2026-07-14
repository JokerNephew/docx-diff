from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
import time
from pathlib import Path
from typing import Any


def _log(stage: str) -> None:
    """Emit path-free progress markers for diagnosing a hung COM call."""

    print(f"word-com stage={stage}", file=sys.stderr, flush=True)


def _load_com_modules() -> tuple[Any, Any]:
    try:
        import pythoncom  # type: ignore[import-not-found]
        import win32com.client  # type: ignore[import-not-found]
    except ImportError as exc:
        raise RuntimeError("Word COM helper requires pywin32 (pythoncom/win32com)") from exc

    return pythoncom, win32com.client


def _write_pid_atomic(pid_path: Path, pid: int, candidates: list[int]) -> None:
    if pid <= 0:
        raise RuntimeError(f"Word returned an invalid process id: {pid}")
    temporary = pid_path.with_suffix(pid_path.suffix + ".tmp")
    try:
        with temporary.open("w", encoding="ascii") as stream:
            json.dump({"pid": pid, "candidates": candidates}, stream, separators=(",", ":"))
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, pid_path)
    finally:
        temporary.unlink(missing_ok=True)


def _word_processes(client: Any) -> dict[int, str]:
    service = client.GetObject("winmgmts:")
    rows = service.ExecQuery(
        "SELECT ProcessId, CreationDate FROM Win32_Process WHERE Name='WINWORD.EXE'"
    )
    return {int(row.ProcessId): str(row.CreationDate or "") for row in rows}


def _new_word_process(
    client: Any,
    before: dict[int, str],
    *,
    timeout_seconds: float = 3.0,
) -> tuple[int, list[int]]:
    deadline = time.monotonic() + timeout_seconds
    added: dict[int, str] = {}
    while time.monotonic() < deadline:
        after = _word_processes(client)
        added = {pid: created for pid, created in after.items() if pid not in before}
        if added:
            break
        time.sleep(0.05)
    if not added:
        raise RuntimeError("Could not identify the Word process created by DispatchEx")
    candidates = sorted(added)
    if len(candidates) == 1:
        return candidates[0], candidates

    if any(not created for created in added.values()):
        raise RuntimeError(f"Multiple new Word processes lack CreationDate: {candidates}")
    newest_date = max(added.values())
    newest = [pid for pid, created in added.items() if created == newest_date]
    if len(newest) != 1:
        raise RuntimeError(f"Multiple new Word processes have the same CreationDate: {candidates}")
    selected = newest[0]
    print(
        f"Word COM PID conflict: candidates={candidates}; selected newest PID={selected}",
        file=sys.stderr,
        flush=True,
    )
    return selected, candidates


def render_with_word(source: Path, pdf_path: Path, pid_path: Path) -> None:
    """Render one document in a disposable process controlled by the parent."""

    pythoncom, client = _load_com_modules()
    # Some sync clients inject shell hooks into files opened from their managed
    # folders.  A private copy avoids those hooks and gives Word a stable name.
    with tempfile.TemporaryDirectory(prefix="word-diff-com-") as temporary:
        staged_source = Path(temporary) / "source.docx"
        _log("copy-start")
        shutil.copy2(source, staged_source)
        _log("copy-done")

        word = None
        document = None
        primary_error: BaseException | None = None
        cleanup_errors: list[str] = []
        pythoncom.CoInitialize()
        try:
            _log("wmi-before")
            before = _word_processes(client)
            _log("dispatch-start")
            word = client.DispatchEx("Word.Application")
            _log("dispatch-done")
            word_pid, candidates = _new_word_process(client, before)
            _log("pid-write-start")
            _write_pid_atomic(pid_path, word_pid, candidates)
            _log("pid-write-done")
            _log("security-start")
            word.Visible = False
            word.DisplayAlerts = 0
            # msoAutomationSecurityForceDisable prevents document macros from running.
            word.AutomationSecurity = 3
            _log("security-done")
            _log("open-start")
            document = word.Documents.Open(
                str(staged_source),
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
                Revert=False,
                NoEncodingDialog=True,
            )
            _log("open-done")
            _log("export-start")
            document.ExportAsFixedFormat(
                OutputFileName=str(pdf_path),
                ExportFormat=17,
                OpenAfterExport=False,
            )
            _log("export-done")
        except BaseException as exc:
            primary_error = exc
            raise
        finally:
            if document is not None:
                try:
                    _log("close-start")
                    document.Close(SaveChanges=False)
                    _log("close-done")
                except Exception as exc:
                    cleanup_errors.append(f"document close failed: {exc}")
            if word is not None:
                try:
                    _log("quit-start")
                    word.Quit(SaveChanges=False)
                    _log("quit-done")
                except Exception as exc:
                    cleanup_errors.append(f"Word quit failed: {exc}")
            pythoncom.CoUninitialize()
            if primary_error is None and cleanup_errors:
                raise RuntimeError("; ".join(cleanup_errors))


def main(argv: list[str] | None = None) -> int:
    # Windows console encodings vary; the parent always decodes helper pipes as UTF-8.
    reconfigure = getattr(sys.stderr, "reconfigure", None)
    if reconfigure is not None:
        reconfigure(encoding="utf-8", errors="backslashreplace")
    arguments = sys.argv[1:] if argv is None else argv
    if len(arguments) != 3:
        print(
            "usage: python -m word_diff_tool._word_com_helper SOURCE.docx OUTPUT.pdf WORD.pid",
            file=sys.stderr,
        )
        return 2
    source = Path(arguments[0]).expanduser().resolve()
    pdf_path = Path(arguments[1]).expanduser().resolve()
    pid_path = Path(arguments[2]).expanduser().resolve()
    try:
        render_with_word(source, pdf_path, pid_path)
    except Exception as exc:
        print(f"Word COM export failed: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
