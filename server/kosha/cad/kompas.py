# SPDX-License-Identifier: AGPL-3.0-or-later
"""Render KOMPAS-3D parts and assemblies through its native Automation/KsAPI."""
from __future__ import annotations

import io
import importlib
import logging
import os
import sys
import tempfile
import threading
from pathlib import Path

_LOCK = threading.Lock()
log = logging.getLogger("kosha.cad.kompas")
MAX_PIXELS = 50_000_000
THUMBNAIL_SIZE = (1600, 1600)


def render_preview(filename: str, data: bytes) -> tuple[bytes | None, str | None]:
    """Return a browser-ready PNG and an explanatory note if rendering is unavailable."""
    with _LOCK:
        if os.name == "nt":
            try:
                import pythoncom
                from win32com.client import DispatchEx
            except ImportError:
                return None, "KOMPAS-3D preview generation needs pywin32 installed on the Windows server."
            pythoncom.CoInitialize()
            try:
                return _render_with_kompas(filename, data, DispatchEx)
            except Exception as e:
                log.exception("KOMPAS Windows Automation failed for %s", filename)
                return None, f"KOMPAS-3D preview failed ({e.__class__.__name__}). See the server log for details."
            finally:
                pythoncom.CoUninitialize()
        return _render_with_ksapi(filename, data)


def _render_with_kompas(filename: str, data: bytes, dispatch_ex) -> tuple[bytes | None, str | None]:
    app = doc = None
    with tempfile.TemporaryDirectory(prefix="kosha-kompas-") as work:
        ext = Path(filename).suffix.lower()
        source = os.path.join(work, "source" + ext)
        target = os.path.join(work, "preview.png")
        with open(source, "wb") as f:
            f.write(data)

        # This renderer uses the API 5 KompasObject interface (Document3D,
        # RasterFormatParam). API 7 has a different IApplication object model.
        for prog_id in ("KOMPAS.Application.5",):
            try:
                app = dispatch_ex(prog_id)
                break
            except Exception:
                continue
        if app is None:
            return None, "KOMPAS-3D API 5 Automation is unavailable. Check that KOMPAS-3D is installed on the server."

        try:
            app.Visible = False
            doc = app.Document3D()
            if not doc or not doc.Open(source, True):
                return None, "KOMPAS-3D could not open this model for preview."

            # Fit the whole part or assembly, then export it using KOMPAS itself.
            doc.ZoomPrevNextOrAll(2)
            raster = doc.RasterFormatParam()
            raster.Init()
            raster.format = 3       # PNG
            raster.colorBPP = 24
            raster.colorType = 3    # colors set on model objects
            raster.extResolution = 96
            raster.extScale = 0.25
            raster.greyScale = False
            raster.onlyThinLine = False
            if not doc.SaveAsToRasterFormat(target, raster) or not os.path.isfile(target):
                return None, "KOMPAS-3D could not export a preview image for this model."
            with open(target, "rb") as f:
                png = f.read()
            thumbnail = _thumbnail_png(png)
            if not thumbnail:
                return None, "KOMPAS-3D exported an invalid or oversized preview image."
            return thumbnail, None
        finally:
            if doc is not None:
                try:
                    doc.Close()
                except Exception:
                    pass
            try:
                app.Quit()
            except Exception:
                pass


def _render_with_ksapi(filename: str, data: bytes) -> tuple[bytes | None, str | None]:
    """Use the native KsAPI shipped with KOMPAS-3D v24+ on Linux."""
    bin_dirs = _ksapi_bin_dirs()
    sdk_dir = next((p for p in bin_dirs if (p / "ksapi.py").is_file()), None)
    if sdk_dir is None:
        return None, "KOMPAS-3D for Linux (v24+) and its KsAPI are required for model previews."

    sdk_path = str(sdk_dir)
    if sdk_path not in sys.path:
        sys.path.insert(0, sdk_path)
    try:
        ksapi = importlib.import_module("ksapi")
        constants = importlib.import_module("constants")
    except Exception:
        return None, "Could not load KsAPI from KOMPAS-3D. Set KOSHA_KOMPAS_BIN to its Bin directory."

    try:
        app = ksapi.GetKompas()
    except Exception:
        app = None
    if app is None:
        return None, "Start KOMPAS-3D v24+ in the server user's graphical session before using previews."

    doc = None
    temp_root = os.environ.get("KOSHA_KOMPAS_TMP")
    if temp_root:
        Path(temp_root).expanduser().mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="kosha-kompas-", dir=temp_root) as work:
        source = os.path.join(work, "source" + Path(filename).suffix.lower())
        with open(source, "wb") as f:
            f.write(data)
        try:
            doc = app.GetDocuments().Open(source, False, True)
            if doc is None:
                return None, "KOMPAS-3D could not open this model for preview."

            # KsAPI type 10130 is ksObjectRasterConvertParameters; format 3 is PNG.
            raster = doc.GetInterface(10130)
            if raster is None:
                return None, "KOMPAS-3D did not provide raster export settings for this model."
            raster.SetRasterFormat(getattr(constants, "ksRasterFormatPNG", 3))
            raster.SetColorBPP(24)
            raster.SetGreyScale(False)
            raster.SetResolution(96)
            raster.SetScale(0.25)
            # Keep the result in memory. The systemd service uses PrivateTmp, so
            # a PNG written under /tmp would be invisible to a separate KOMPAS
            # process running in the user's graphical session.
            raster.SetReturnResultAsArrayBytes(True)
            if not doc.SaveAsToRasterFormat("", raster):
                return None, "KOMPAS-3D could not export a preview image for this model."
            png = bytes(raster.GetResultArrayBytes())
            thumbnail = _thumbnail_png(png)
            if not thumbnail:
                return None, "KOMPAS-3D exported an invalid or oversized preview image."
            return thumbnail, None
        except Exception as e:
            log.exception("KOMPAS Linux KsAPI failed for %s", filename)
            return None, f"KOMPAS-3D preview failed ({e.__class__.__name__}). See the server log for details."
        finally:
            if "raster" in locals():
                try:
                    raster.ClearResultArray()
                except Exception:
                    pass
            if doc is not None:
                try:
                    doc.Close(getattr(constants, "kdDoNotSaveChanges", 0))
                except Exception:
                    pass


def _ksapi_bin_dirs() -> list[Path]:
    configured = os.environ.get("KOSHA_KOMPAS_BIN", "").strip()
    if configured:
        return [Path(configured).expanduser()]
    root = Path("/opt/ascon")
    return sorted(root.glob("kompas3d-v*/Bin"), reverse=True)


def _thumbnail_png(data: bytes) -> bytes | None:
    """Validate KOMPAS output and limit stored viewer images to a reasonable size."""
    try:
        from PIL import Image, ImageOps

        with Image.open(io.BytesIO(data)) as image:
            if image.format != "PNG" or image.width < 8 or image.height < 8:
                return None
            if image.width * image.height > MAX_PIXELS:
                return None
            image.load()
            image.thumbnail(THUMBNAIL_SIZE, Image.Resampling.LANCZOS)
            image = ImageOps.exif_transpose(image)
            if image.mode not in ("RGB", "RGBA"):
                image = image.convert("RGBA" if "transparency" in image.info else "RGB")
            out = io.BytesIO()
            image.save(out, format="PNG")
            return out.getvalue()
    except Exception:
        return None

