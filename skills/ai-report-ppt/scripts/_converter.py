# -*- coding: utf-8 -*-
"""跨平台 PPTX 转换公共模块（导出 PDF / 渲染逐页 PNG）。

3 级后端自动降级（支持 backend="auto"|"powerpoint"|"wps"|"libreoffice"）：
1. Windows Microsoft PowerPoint COM（PowerPoint.Application）
2. Windows WPS Presentation COM（KWPP.Application / kwpp.Application / wpp.Application；
   若直接导出 PNG 不稳定，自动走 WPS 导临时 PDF + PyMuPDF 渲染 PNG 兜底）
3. 跨平台 LibreOffice（soffice --headless，临时用户配置隔离防进程锁）+ PyMuPDF 渲染 PNG

安全约定：
- 所有外部命令均使用 subprocess.run([...], shell=False) 列表传参，严禁拼接命令字符串。
- PowerShell COM 路径与参数一律通过环境变量传入，绝不插值到脚本中。
- COM 仅在本次启动前无已打开演示文稿且关闭后 Presentations.Count == 0 时调用 Quit()，
  绝不误关用户正在编辑的 PPT。
"""
from __future__ import annotations

import os
from pathlib import Path
import platform
import re
import shutil
import subprocess
import sys
import tempfile

_SLIDE_PNG_RE = re.compile(r"^s\d+\.png$")

VALID_BACKENDS = ("auto", "powerpoint", "wps", "libreoffice")
WPS_PROGIDS = ("KWPP.Application", "kwpp.Application", "wpp.Application")


class ConversionError(RuntimeError):
    """所有可用转换后端均失败时抛出。"""


def configure_stdout() -> None:
    """安全设置标准输出为 UTF-8，避免 Windows 终端乱码。"""
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass


def _find_powershell() -> str | None:
    """查找 Windows 下可用的 PowerShell 可执行文件（优先 Windows PowerShell 5.1）。"""
    for exe in ("powershell.exe", "powershell", "pwsh.exe", "pwsh"):
        found = shutil.which(exe)
        if found:
            return found
    win_ps = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "WindowsPowerShell" / "v1.0" / "powershell.exe"
    if win_ps.is_file():
        return str(win_ps)
    return None


def find_soffice() -> str | None:
    """查找本机 LibreOffice (soffice) 可执行文件路径。"""
    for name in ("soffice", "libreoffice", "soffice.exe"):
        found = shutil.which(name)
        if found:
            return found

    candidates: list[Path] = []
    if sys.platform == "win32":
        for env_key in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
            base = os.environ.get(env_key)
            if base:
                candidates.append(Path(base) / "LibreOffice" / "program" / "soffice.exe")
        candidates.extend([
            Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
            Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
        ])
    elif sys.platform == "darwin":
        candidates.extend([
            Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
            Path.home() / "Applications" / "LibreOffice.app" / "Contents" / "MacOS" / "soffice",
        ])
    else:
        candidates.extend([
            Path("/usr/bin/soffice"),
            Path("/usr/local/bin/soffice"),
            Path("/snap/bin/libreoffice"),
        ])

    for path in candidates:
        if path.is_file():
            return str(path)
    return None


def _replace_slide_pngs(stage_dir: Path, out_dir: Path) -> list[Path]:
    """仅在临时目录渲染成功后，安全替换目标目录中的 s01.png...，不误删无关 PNG。"""
    staged = sorted(
        (p for p in stage_dir.glob("s*.png") if _SLIDE_PNG_RE.match(p.name) and p.is_file() and p.stat().st_size > 0),
        key=lambda p: p.name,
    )
    if not staged:
        raise RuntimeError(f"临时渲染目录中未生成有效幻灯片 PNG: {stage_dir}")

    out_dir.mkdir(parents=True, exist_ok=True)
    for old in out_dir.glob("s*.png"):
        if _SLIDE_PNG_RE.match(old.name) and old.is_file():
            old.unlink()

    moved: list[Path] = []
    for src_png in staged:
        target = out_dir / src_png.name
        shutil.move(str(src_png), str(target))
        moved.append(target)
    return moved


def _render_pdf_with_pymupdf(pdf_path: Path, out_dir: Path, width: int) -> list[Path]:
    """使用 PyMuPDF 将 PDF 每页按目标像素宽度渲染为 s01.png, s02.png..."""
    try:
        import pymupdf as fitz  # type: ignore
    except ImportError:
        try:
            import fitz  # type: ignore
        except ImportError as exc:
            raise RuntimeError("未安装 PyMuPDF，请执行: pip install PyMuPDF") from exc

    with tempfile.TemporaryDirectory(prefix="ai_ppt_pymupdf_") as tmp_dir:
        stage = Path(tmp_dir)
        rendered = 0
        with fitz.open(str(pdf_path)) as doc:
            for idx, page in enumerate(doc, 1):
                rect = page.rect
                scale = float(width) / float(rect.width) if rect.width > 0 else 2.0
                pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                pix.save(str(stage / f"s{idx:02d}.png"))
                rendered += 1

        if rendered == 0:
            raise RuntimeError(f"PDF 中没有可渲染的页面: {pdf_path}")
        return _replace_slide_pngs(stage, out_dir)


def _count_pdf_pages(pdf_path: Path) -> int | None:
    """尝试读取 PDF 页数（若未装 PyMuPDF 则返回 None）。"""
    try:
        import pymupdf as fitz  # type: ignore
    except ImportError:
        try:
            import fitz  # type: ignore
        except ImportError:
            return None
    try:
        with fitz.open(str(pdf_path)) as doc:
            return len(doc)
    except Exception:
        return None


# ---- Windows COM（优先 pywin32，无 pywin32 时通过环境变量安全调 PowerShell）----

_PS_EXPORT_PDF = r"""
$ErrorActionPreference = 'Stop'
$progId = $env:AI_PPT_PROGID
$src = $env:AI_PPT_SRC
$dst = $env:AI_PPT_DST
$app = New-Object -ComObject $progId
$createdFresh = ($app.Presentations.Count -eq 0)
$pres = $null
try {
    $pres = $app.Presentations.Open($src, $true, $false, $false)
    $count = $pres.Slides.Count
    try {
        $pres.SaveAs($dst, 32)
    } catch {
        $pres.ExportAsFixedFormat($dst, 2)
    }
    Write-Output "SLIDES=$count"
} finally {
    if ($null -ne $pres) {
        try { $pres.Close() } catch {}
    }
    if ($createdFresh) {
        try {
            if ($app.Presentations.Count -eq 0) {
                $app.Quit()
            }
        } catch {}
    }
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null } catch {}
}
"""

_PS_RENDER_PNG = r"""
$ErrorActionPreference = 'Stop'
$progId = $env:AI_PPT_PROGID
$src = $env:AI_PPT_SRC
$outdir = $env:AI_PPT_OUTDIR
$width = [int]$env:AI_PPT_WIDTH
$app = New-Object -ComObject $progId
$createdFresh = ($app.Presentations.Count -eq 0)
$pres = $null
try {
    $pres = $app.Presentations.Open($src, $true, $false, $false)
    $count = $pres.Slides.Count
    $h = [int]([Math]::Round($width * $pres.PageSetup.SlideHeight / $pres.PageSetup.SlideWidth))
    $i = 1
    foreach ($s in $pres.Slides) {
        $target = Join-Path $outdir ("s{0:D2}.png" -f $i)
        $s.Export($target, 'PNG', $width, $h)
        $i++
    }
    Write-Output "SLIDES=$count"
} finally {
    if ($null -ne $pres) {
        try { $pres.Close() } catch {}
    }
    if ($createdFresh) {
        try {
            if ($app.Presentations.Count -eq 0) {
                $app.Quit()
            }
        } catch {}
    }
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null } catch {}
}
"""


def _run_ps_com(script: str, extra_env: dict[str, str], timeout: int = 180) -> str:
    ps = _find_powershell()
    if not ps:
        raise RuntimeError("未找到 PowerShell 可执行文件")
    env = os.environ.copy()
    env.update(extra_env)
    proc = subprocess.run(
        [ps, "-NoProfile", "-NonInteractive", "-Command", script],
        env=env,
        shell=False,
        capture_output=True,
        text=True,
        timeout=timeout,
    )
    if proc.returncode != 0:
        err = (proc.stderr or proc.stdout or "").strip()
        raise RuntimeError(err or f"PowerShell COM 执行失败 (exit={proc.returncode})")
    return (proc.stdout or "").strip()


def _parse_slides_output(stdout: str) -> int | None:
    for line in stdout.splitlines():
        if line.startswith("SLIDES="):
            try:
                return int(line.split("=", 1)[1].strip())
            except ValueError:
                return None
    return None


def _com_export_pdf_pywin32(prog_id: str, src: Path, dst: Path) -> int:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    pythoncom.CoInitialize()
    app = None
    pres = None
    created_fresh = False
    try:
        app = win32com.client.Dispatch(prog_id)
        created_fresh = (app.Presentations.Count == 0)
        pres = app.Presentations.Open(str(src), True, False, False)
        count = int(pres.Slides.Count)
        try:
            pres.SaveAs(str(dst), 32)
        except Exception:
            pres.ExportAsFixedFormat(str(dst), 2)
        return count
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if app is not None and created_fresh:
            try:
                if app.Presentations.Count == 0:
                    app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _com_render_png_pywin32(prog_id: str, src: Path, out_dir: Path, width: int) -> int:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    pythoncom.CoInitialize()
    app = None
    pres = None
    created_fresh = False
    try:
        app = win32com.client.Dispatch(prog_id)
        created_fresh = (app.Presentations.Count == 0)
        pres = app.Presentations.Open(str(src), True, False, False)
        count = int(pres.Slides.Count)
        h = int(round(width * pres.PageSetup.SlideHeight / pres.PageSetup.SlideWidth))
        for idx, slide in enumerate(pres.Slides, 1):
            slide.Export(str(out_dir / f"s{idx:02d}.png"), "PNG", width, h)
        return count
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if app is not None and created_fresh:
            try:
                if app.Presentations.Count == 0:
                    app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _has_pywin32() -> bool:
    try:
        import pythoncom  # type: ignore  # noqa: F401
        import win32com.client  # type: ignore  # noqa: F401
        return True
    except ImportError:
        return False


def _com_export_pdf(prog_id: str, src: Path, dst: Path) -> int | None:
    if src.resolve() == dst.resolve():
        raise ValueError(f"输出 PDF 路径不能与输入 PPTX 相同: {src}")
    dst.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="ai_ppt_pdf_", dir=str(dst.parent)) as tmp_dir:
        tmp_pdf = Path(tmp_dir) / "export.pdf"
        if _has_pywin32():
            count = _com_export_pdf_pywin32(prog_id, src, tmp_pdf)
        else:
            stdout = _run_ps_com(
                _PS_EXPORT_PDF,
                {
                    "AI_PPT_PROGID": prog_id,
                    "AI_PPT_SRC": str(src),
                    "AI_PPT_DST": str(tmp_pdf),
                },
            )
            count = _parse_slides_output(stdout)
        if not tmp_pdf.is_file() or tmp_pdf.stat().st_size == 0:
            raise RuntimeError(f"{prog_id} 未生成有效 PDF 文件")
        os.replace(str(tmp_pdf), str(dst))
    return count if count is not None else _count_pdf_pages(dst)


def _com_render_png(prog_id: str, src: Path, out_dir: Path, width: int) -> list[Path]:
    with tempfile.TemporaryDirectory(prefix="ai_ppt_com_png_") as tmp_dir:
        stage = Path(tmp_dir)
        if _has_pywin32():
            expected = _com_render_png_pywin32(prog_id, src, stage, width)
        else:
            stdout = _run_ps_com(
                _PS_RENDER_PNG,
                {
                    "AI_PPT_PROGID": prog_id,
                    "AI_PPT_SRC": str(src),
                    "AI_PPT_OUTDIR": str(stage),
                    "AI_PPT_WIDTH": str(width),
                },
            )
            expected = _parse_slides_output(stdout)

        files = sorted(stage.glob("s*.png"))
        valid = [f for f in files if f.is_file() and f.stat().st_size > 0]
        if not valid or (expected is not None and len(valid) != expected):
            raise RuntimeError(
                f"{prog_id} 导出 PNG 不完整（期望 {expected} 张，实际有效 {len(valid)} 张）"
            )
        return _replace_slide_pngs(stage, out_dir)


def _export_pdf_powerpoint(src: Path, dst: Path) -> dict:
    if sys.platform != "win32":
        raise RuntimeError("Microsoft PowerPoint COM 仅支持 Windows")
    pages = _com_export_pdf("PowerPoint.Application", src, dst)
    return {"backend": "powerpoint", "pdf_path": dst, "pages": pages}


def _render_slides_powerpoint(src: Path, out_dir: Path, width: int) -> dict:
    if sys.platform != "win32":
        raise RuntimeError("Microsoft PowerPoint COM 仅支持 Windows")
    files = _com_render_png("PowerPoint.Application", src, out_dir, width)
    return {"backend": "powerpoint", "out_dir": out_dir, "count": len(files), "files": files}


def _export_pdf_wps(src: Path, dst: Path) -> dict:
    if sys.platform != "win32":
        raise RuntimeError("WPS Presentation COM 仅支持 Windows")
    errors = []
    for prog_id in WPS_PROGIDS:
        try:
            pages = _com_export_pdf(prog_id, src, dst)
            return {"backend": f"wps ({prog_id})", "pdf_path": dst, "pages": pages}
        except Exception as exc:
            errors.append(f"{prog_id}: {exc}")
    raise RuntimeError("; ".join(errors))


def _render_slides_wps(src: Path, out_dir: Path, width: int) -> dict:
    if sys.platform != "win32":
        raise RuntimeError("WPS Presentation COM 仅支持 Windows")
    errors = []
    for prog_id in WPS_PROGIDS:
        try:
            files = _com_render_png(prog_id, src, out_dir, width)
            return {"backend": f"wps ({prog_id})", "out_dir": out_dir, "count": len(files), "files": files}
        except Exception as direct_exc:
            # 若直接导 PNG 不稳定，自动走 WPS 导临时 PDF + PyMuPDF 渲染 PNG 兜底
            try:
                with tempfile.TemporaryDirectory(prefix="wps_pdf_") as tmp_dir:
                    tmp_pdf = Path(tmp_dir) / (src.stem + ".pdf")
                    _com_export_pdf(prog_id, src, tmp_pdf)
                    files = _render_pdf_with_pymupdf(tmp_pdf, out_dir, width)
                return {
                    "backend": f"wps ({prog_id} -> PDF+PyMuPDF)",
                    "out_dir": out_dir,
                    "count": len(files),
                    "files": files,
                }
            except Exception as fallback_exc:
                errors.append(f"{prog_id} 直接导图失败({direct_exc})，PDF兜底失败({fallback_exc})")
    raise RuntimeError("; ".join(errors))


def _export_pdf_libreoffice(src: Path, dst: Path) -> dict:
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError("未在 PATH 或常见安装目录中找到 LibreOffice (soffice)")

    dst.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="lo_profile_") as profile_dir, \
            tempfile.TemporaryDirectory(prefix="lo_out_") as out_tmp:
        profile_uri = Path(profile_dir).resolve().as_uri()
        cmd = [
            soffice,
            f"-env:UserInstallation={profile_uri}",
            "--headless",
            "--nologo",
            "--nofirststartwizard",
            "--convert-to",
            "pdf",
            "--outdir",
            str(Path(out_tmp).resolve()),
            str(src),
        ]
        proc = subprocess.run(
            cmd,
            shell=False,
            capture_output=True,
            text=True,
            timeout=240,
        )
        if proc.returncode != 0:
            err = (proc.stderr or proc.stdout or "").strip()
            raise RuntimeError(err or f"LibreOffice 转换失败 (exit={proc.returncode})")

        generated = Path(out_tmp) / (src.stem + ".pdf")
        if not generated.is_file():
            pdfs = list(Path(out_tmp).glob("*.pdf"))
            if not pdfs:
                raise RuntimeError("LibreOffice 未产出 PDF 文件")
            generated = pdfs[0]
        shutil.copy2(generated, dst)

    pages = _count_pdf_pages(dst)
    return {"backend": "libreoffice", "pdf_path": dst, "pages": pages}


def _render_slides_libreoffice(src: Path, out_dir: Path, width: int) -> dict:
    with tempfile.TemporaryDirectory(prefix="lo_render_") as tmp_dir:
        tmp_pdf = Path(tmp_dir) / (src.stem + ".pdf")
        _export_pdf_libreoffice(src, tmp_pdf)
        files = _render_pdf_with_pymupdf(tmp_pdf, out_dir, width)
    return {"backend": "libreoffice+pymupdf", "out_dir": out_dir, "count": len(files), "files": files}


def _install_hint() -> str:
    sys_name = platform.system()
    if sys_name == "Windows":
        return (
            "建议方案（任选其一）：\n"
            "  1. 安装 Microsoft PowerPoint 或 WPS Office（推荐，中文字体与版式还原最准确）；\n"
            "  2. 安装 LibreOffice（winget install TheDocumentFoundation.LibreOffice）"
            "并安装 PyMuPDF（pip install PyMuPDF）。"
        )
    if sys_name == "Darwin":
        return (
            "建议方案：\n"
            "  安装 LibreOffice 与 PyMuPDF：\n"
            "    brew install --cask libreoffice\n"
            "    pip install PyMuPDF"
        )
    return (
        "建议方案：\n"
        "  安装 LibreOffice 与 PyMuPDF：\n"
        "    sudo apt install libreoffice  # 或对应发行版包管理器\n"
        "    pip install PyMuPDF"
    )


def _resolve_order(backend: str) -> list[str]:
    if backend not in VALID_BACKENDS:
        raise ValueError(f"不支持的 backend: {backend}，可选: {', '.join(VALID_BACKENDS)}")
    if backend == "auto":
        return ["powerpoint", "wps", "libreoffice"] if sys.platform == "win32" else ["libreoffice"]
    return [backend]


def export_pdf(pptx_path: str | Path, pdf_path: str | Path | None = None, backend: str = "auto") -> dict:
    """将 PPTX 导出为 PDF。"""
    src = Path(pptx_path).resolve()
    if not src.is_file():
        raise FileNotFoundError(f"找不到输入 PPTX 文件: {src}")
    dst = Path(pdf_path).resolve() if pdf_path is not None else src.with_suffix(".pdf")
    if src == dst:
        raise ValueError(f"输出 PDF 路径不能与输入 PPTX 相同: {src}")

    runners = {
        "powerpoint": _export_pdf_powerpoint,
        "wps": _export_pdf_wps,
        "libreoffice": _export_pdf_libreoffice,
    }
    errors: list[str] = []
    for name in _resolve_order(backend):
        try:
            return runners[name](src, dst)
        except Exception as exc:
            errors.append(f"[{name}] {exc}")

    detail = "\n".join(f"  - {e}" for e in errors)
    raise ConversionError(f"导出 PDF 失败，所有后端均不可用：\n{detail}\n\n{_install_hint()}")


def render_slides(
    pptx_path: str | Path,
    out_dir: str | Path,
    width: int = 1600,
    backend: str = "auto",
) -> dict:
    """将 PPTX 逐页渲染为 s01.png, s02.png..."""
    src = Path(pptx_path).resolve()
    if not src.is_file():
        raise FileNotFoundError(f"找不到输入 PPTX 文件: {src}")
    if width <= 0:
        raise ValueError(f"输出宽度必须为正整数，当前为: {width}")
    out = Path(out_dir).resolve()

    runners = {
        "powerpoint": _render_slides_powerpoint,
        "wps": _render_slides_wps,
        "libreoffice": _render_slides_libreoffice,
    }
    errors: list[str] = []
    for name in _resolve_order(backend):
        try:
            return runners[name](src, out, width)
        except Exception as exc:
            errors.append(f"[{name}] {exc}")

    detail = "\n".join(f"  - {e}" for e in errors)
    raise ConversionError(f"渲染逐页 PNG 失败，所有后端均不可用：\n{detail}\n\n{_install_hint()}")
