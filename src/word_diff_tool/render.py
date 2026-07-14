from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import fitz

from .models import RenderedDocument, RenderedPage


class RenderError(RuntimeError):
    pass


def _write_png_atomic(pixmap: fitz.Pixmap, image_path: Path) -> None:
    data = pixmap.tobytes(output="png")
    if len(data) <= 8 or not data.startswith(b"\x89PNG\r\n\x1a\n"):
        raise RenderError(f"PyMuPDF produced invalid PNG data: {image_path}")
    temporary_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="wb",
            prefix=f"{image_path.stem}-",
            suffix=".png.tmp",
            dir=image_path.parent,
            delete=False,
        ) as stream:
            temporary_path = Path(stream.name)
            stream.write(data)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary_path, image_path)
        temporary_path = None
        if image_path.stat().st_size != len(data):
            raise RenderError(f"Rendered PNG size mismatch: {image_path}")
    finally:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)


def _windows_creation_flags() -> int:
    return subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0


def _taskkill_pid(pid: int) -> None:
    if os.name == "nt":
        try:
            subprocess.run(
                ["taskkill", "/PID", str(pid), "/T", "/F"],
                check=False,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=_windows_creation_flags(),
                timeout=10,
            )
        except (OSError, subprocess.TimeoutExpired):
            pass


def _terminate_helper_tree(process: subprocess.Popen[str]) -> None:
    """Terminate only the helper tree created for this render."""

    _taskkill_pid(process.pid)
    if process.poll() is None:
        try:
            process.kill()
        except OSError:
            pass
        try:
            process.communicate(timeout=5)
        except (OSError, subprocess.TimeoutExpired):
            try:
                process.kill()
            except OSError:
                pass


def _output_text(value: str | bytes | None) -> str:
    if isinstance(value, bytes):
        return value.decode("utf-8", errors="replace")
    return value or ""


def _read_word_pid(pid_path: Path) -> tuple[int | None, str]:
    try:
        value = pid_path.read_text(encoding="ascii").strip()
        try:
            pid = int(value)
            candidates = [pid]
        except ValueError:
            record = json.loads(value)
            pid = int(record["pid"])
            candidates = [int(item) for item in record.get("candidates", [pid])]
    except (KeyError, OSError, TypeError, ValueError, json.JSONDecodeError):
        return None, ""
    if pid <= 0:
        return None, ""
    detail = ""
    if len(candidates) > 1:
        detail = f"; new Word PID candidates={candidates}, selected newest PID={pid}"
    return pid, detail


def _cleanup_failed_word_render(process: subprocess.Popen[str], pid_path: Path) -> str:
    # A COM-launched WINWORD is not necessarily a child of the helper process.
    word_pid, detail = _read_word_pid(pid_path)
    if word_pid is not None and word_pid != process.pid:
        _taskkill_pid(word_pid)
    _terminate_helper_tree(process)
    return detail


def _render_with_word_com(source: Path, pdf_path: Path, timeout_seconds: int) -> None:
    """Run Word COM out of process so a hung Office call cannot block the agent."""

    pdf_path.unlink(missing_ok=True)
    pid_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            prefix="word-com-",
            suffix=".pid",
            dir=pdf_path.parent,
            delete=False,
        ) as stream:
            pid_path = Path(stream.name)
        command = [
            sys.executable,
            "-m",
            "word_diff_tool._word_com_helper",
            str(source),
            str(pdf_path),
            str(pid_path),
        ]
        try:
            process = subprocess.Popen(
                command,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                encoding="utf-8",
                errors="replace",
                creationflags=_windows_creation_flags(),
            )
        except OSError as exc:
            raise RenderError(f"Microsoft Word helper could not start for {source}: {exc}") from exc

        try:
            stdout, stderr = process.communicate(timeout=timeout_seconds)
        except subprocess.TimeoutExpired as exc:
            detail = _cleanup_failed_word_render(process, pid_path)
            pdf_path.unlink(missing_ok=True)
            diagnostics = (_output_text(exc.stderr) or _output_text(exc.stdout)).strip()
            suffix = f": {diagnostics}" if diagnostics else ""
            raise RenderError(
                f"Microsoft Word timed out after {timeout_seconds}s{detail}: {source}{suffix}"
            ) from exc

        if process.returncode != 0:
            detail = _cleanup_failed_word_render(process, pid_path)
            pdf_path.unlink(missing_ok=True)
            message = (stderr or stdout or "unknown helper error").strip()
            raise RenderError(
                f"Microsoft Word helper exited with exit code {process.returncode} "
                f"while rendering {source}{detail}: {message}"
            )
        if not pdf_path.is_file() or pdf_path.stat().st_size == 0:
            pdf_path.unlink(missing_ok=True)
            raise RenderError(f"Microsoft Word did not produce a non-empty PDF: {source}")
    finally:
        if pid_path is not None:
            pid_path.unlink(missing_ok=True)
            pid_path.with_suffix(pid_path.suffix + ".tmp").unlink(missing_ok=True)


def _render_with_libreoffice(source: Path, pdf_path: Path, timeout_seconds: int) -> None:
    executable = shutil.which("soffice") or shutil.which("libreoffice")
    if not executable:
        raise RenderError("LibreOffice/soffice was not found")

    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="word-diff-lo-") as temporary:
        temporary_path = Path(temporary)
        profile = temporary_path / "profile"
        converted = temporary_path / "converted"
        home = temporary_path / "home"
        profile.mkdir()
        converted.mkdir()
        home.mkdir()
        command = [
            executable,
            "--headless",
            f"-env:UserInstallation={profile.resolve().as_uri()}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(converted),
            str(source),
        ]
        environment = os.environ.copy()
        environment["HOME"] = str(home)
        try:
            completed = subprocess.run(
                command,
                check=False,
                capture_output=True,
                text=True,
                timeout=timeout_seconds,
                env=environment,
            )
        except subprocess.TimeoutExpired as exc:
            raise RenderError(f"LibreOffice timed out after {timeout_seconds}s: {source}") from exc

        candidates = sorted(converted.glob("*.pdf"))
        if completed.returncode != 0 or not candidates:
            message = (completed.stderr or completed.stdout or "unknown conversion error").strip()
            raise RenderError(f"LibreOffice failed to render {source}: {message}")
        shutil.copy2(candidates[0], pdf_path)


def render_docx(
    source: str | Path,
    output_dir: str | Path,
    *,
    renderer: str = "auto",
    dpi: int = 160,
    render_images: bool = True,
    timeout_seconds: int = 180,
) -> RenderedDocument:
    source_path = Path(source).expanduser().resolve()
    output_path = Path(output_dir).expanduser().resolve()
    output_path.mkdir(parents=True, exist_ok=True)
    pdf_path = output_path / "document.pdf"

    selected_renderer = renderer.lower()
    errors: list[str] = []
    if selected_renderer not in {"auto", "word", "libreoffice"}:
        raise ValueError("renderer must be auto, word, or libreoffice")

    rendered = False
    if selected_renderer in {"auto", "word"} and os.name == "nt":
        try:
            _render_with_word_com(source_path, pdf_path, timeout_seconds)
            selected_renderer = "word"
            rendered = True
        except RenderError as exc:
            errors.append(str(exc))
            if renderer.lower() == "word":
                raise

    if not rendered and selected_renderer in {"auto", "libreoffice"}:
        try:
            _render_with_libreoffice(source_path, pdf_path, timeout_seconds)
            selected_renderer = "libreoffice"
            rendered = True
        except RenderError as exc:
            errors.append(str(exc))
            if renderer.lower() == "libreoffice":
                raise

    if not rendered:
        raise RenderError("; ".join(errors) or "No DOCX renderer is available")

    for stale in output_path.glob("page-*.png"):
        stale.unlink()

    pages: list[RenderedPage] = []
    try:
        pdf = fitz.open(pdf_path)
    except Exception as exc:
        raise RenderError(f"Rendered PDF could not be opened: {pdf_path}") from exc
    try:
        scale = dpi / 72.0
        matrix = fitz.Matrix(scale, scale)
        for page_index, page in enumerate(pdf):
            image_path: Path | None = None
            if render_images:
                pixmap = page.get_pixmap(matrix=matrix, alpha=False)
                image_path = output_path / f"page-{page_index + 1}.png"
                _write_png_atomic(pixmap, image_path)
                width, height = pixmap.width, pixmap.height
            else:
                width = max(1, round(page.rect.width * scale))
                height = max(1, round(page.rect.height * scale))
            pages.append(
                RenderedPage(
                    page_index=page_index,
                    width=width,
                    height=height,
                    pdf_width_pt=float(page.rect.width),
                    pdf_height_pt=float(page.rect.height),
                    image_path=image_path,
                )
            )
    finally:
        pdf.close()

    return RenderedDocument(
        source_path=source_path,
        pdf_path=pdf_path,
        pages=pages,
        renderer=selected_renderer,
    )
