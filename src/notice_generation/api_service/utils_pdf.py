import os, subprocess, shutil, sys

# def convert_docx_to_pdf(input_docx: str, output_pdf: str):
#     """
#     Cross-platform DOCX -> PDF.
#     - On Linux: uses LibreOffice headless (soffice)
#     - Elsewhere: uses docx2pdf if available; falls back to LibreOffice if present
#     """

#     print("[debug convert_docx_to_pdf] input:", input_docx)
#     print("[debug convert_docx_to_pdf] output:", output_pdf)
#     print("[debug convert_docx_to_pdf] cwd:", os.getcwd())
#     print("[debug convert_docx_to_pdf] soffice:", shutil.which("soffice"), "SOFFICE_PATH:", os.getenv("SOFFICE_PATH"))
    
#     is_linux = sys.platform.startswith("linux")

#     if is_linux:
#         _libreoffice_convert(input_docx, output_pdf)
#         return

#     # Non-Linux: try docx2pdf first
#     try:
#         from docx2pdf import convert as _docx2pdf_convert
#         _docx2pdf_convert(input_docx, output_pdf)
#         return
#     except Exception:
#         # fallback to LibreOffice if installed locally
#         _libreoffice_convert(input_docx, output_pdf)

def _libreoffice_convert(input_docx: str, output_pdf: str):
    out_dir = os.path.dirname(os.path.abspath(output_pdf)) or "."
    cmd = [
        "soffice", "--headless",
        "--convert-to", "pdf",
        "--outdir", out_dir,
        input_docx,
    ]
    subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    produced = os.path.join(out_dir, os.path.splitext(os.path.basename(input_docx))[0] + ".pdf")
    if produced != output_pdf and os.path.exists(produced):
        shutil.move(produced, output_pdf)


# utils_pdf.py
import os
import shutil
import subprocess
from pathlib import Path
from typing import Union

PathLike = Union[str, Path]

def _ensure_parent(path: PathLike) -> None:
    Path(path).parent.mkdir(parents=True, exist_ok=True)

# def _try_docx2pdf(src: PathLike, dst: PathLike) -> bool:
#     try:
#         from docx2pdf import convert as d2p  # needs MS Word (Win/macOS)
#     except Exception as e:
#         print(f"[pdf] docx2pdf not available: {e}", flush=True)
#         return False
#     try:
#         _ensure_parent(dst)
#         d2p(str(src), str(dst))
#         ok = Path(dst).exists()
#         print(f"[pdf] docx2pdf {'OK' if ok else 'no output'} -> {dst}", flush=True)
#         return ok
#     except Exception as e:
#         print(f"[pdf] docx2pdf failed: {e}", flush=True)
#         return False


def _try_docx2pdf(src: PathLike, dst: PathLike) -> bool:
    try:
        from docx2pdf import convert as d2p
    except Exception as e:
        print(f"[pdf] docx2pdf not available: {e}", flush=True)
        return False
    try:
        _ensure_parent(dst)
        print(f"[pdf] docx2pdf attempting: {src} -> {dst}", flush=True)
        print(f"[pdf] src exists: {os.path.exists(str(src))}", flush=True)
        print(f"[pdf] src size: {os.path.getsize(str(src)) if os.path.exists(str(src)) else 'N/A'}", flush=True)
        
        d2p(str(src), str(dst))
        
        ok = Path(dst).exists()
        if ok:
            print(f"[pdf] docx2pdf SUCCESS -> {dst} ({os.path.getsize(str(dst))} bytes)", flush=True)
        else:
            print(f"[pdf] docx2pdf no output file created: {dst}", flush=True)
        return ok
    except Exception as e:
        print(f"[pdf] docx2pdf failed: {type(e).__name__}: {e}", flush=True)
        return False
    

def _try_soffice(src: PathLike, dst: PathLike) -> bool:
    soffice = os.getenv("SOFFICE_PATH") or shutil.which("soffice") or shutil.which("libreoffice")

    if not soffice:
        print("[pdf] soffice/libreoffice not found on PATH and SOFFICE_PATH not set", flush=True)
        return False

    src = Path(src).resolve()
    outdir = Path(dst).resolve().parent
    _ensure_parent(outdir)

    cmd = [
        soffice, "--headless", "--norestore",
        "--convert-to", "pdf",
        "--outdir", str(outdir),
        str(src),
    ]
    
    try:
        print(f"[pdf] running: {' '.join(cmd)}", flush=True)
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
        if res.returncode != 0:
            print(f"[pdf] soffice failed rc={res.returncode}", flush=True)
            print(f"[pdf] stdout: {res.stdout[:300]}", flush=True)
            print(f"[pdf] stderr: {res.stderr[:300]}", flush=True)
            return False
    except Exception as e:
        print(f"[pdf] soffice exec error: {e}", flush=True)
        return False

    produced = outdir / (src.stem + ".pdf")
    if not produced.exists():
        print(f"[pdf] soffice produced no file: {produced}", flush=True)
        return False

    if produced != Path(dst):
        try:
            if Path(dst).exists():
                Path(dst).unlink()
            produced.replace(Path(dst))
        except Exception as e:
            print(f"[pdf] rename to dst failed: {e}", flush=True)
            return False

    print(f"[pdf] soffice OK -> {dst}", flush=True)
    return True

def convert_docx_to_pdf(src_docx: PathLike, dst_pdf: PathLike) -> None:
    """
    Cross‑platform DOCX -> PDF:
      1) Try docx2pdf (MS Word) on Windows/macOS.
      2) Fallback to LibreOffice (soffice) anywhere it exists (Linux/AWS/Win/macOS).
    Raises RuntimeError if neither path works.
    """
    src_docx = str(src_docx)
    dst_pdf = str(dst_pdf)

    # Try Word via docx2pdf first
    if _try_docx2pdf(src_docx, dst_pdf):
        return

    # Fallback to LibreOffice
    if _try_soffice(src_docx, dst_pdf):
        return

    raise RuntimeError(
        "PDF conversion unavailable. Install Microsoft Word (for docx2pdf) "
        "or LibreOffice and expose 'soffice' on PATH or set SOFFICE_PATH."
    )
