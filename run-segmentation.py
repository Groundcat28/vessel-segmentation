#!/usr/bin/env python3
"""Build one editable Photoshop PSD per grayscale PNG frame.

Run on Windows with Adobe Photoshop installed::

    py -m pip install pywin32 pillow
    py create_coronary_segmentation_psds.py
    py create_coronary_segmentation_psds.py "D:\\my_project" --overwrite

PSD layer order: Drawing (empty), segmentation (white pixels on transparent
background), Background (original frame). The segmentation layer is active.
Color Range is run inside Photoshop at zero fuzziness to remove black pixels.
Photoshop's Pencil tool always makes hard-edged strokes (100% hardness).
"""

from __future__ import annotations

import argparse
import os
import sys
import tempfile
from pathlib import Path
from typing import Any


TOP_LEVEL_NAMES = ("shiyuan", "amirah")
PS_PLACE_AT_BEGINNING = 1
PS_DO_NOT_SAVE_CHANGES = 2
PS_RGB_MODE = 2


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "root", nargs="?", type=Path, default=Path(__file__).resolve().parent,
        help="Directory containing shiyuan/ and amirah/ (default: script directory).",
    )
    parser.add_argument(
        "--overwrite", action="store_true", help="Replace existing PSDs.",
    )
    return parser.parse_args()


def connect_to_photoshop() -> Any:
    try:
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("Install pywin32 with: py -m pip install pywin32") from exc

    try:
        app = win32com.client.gencache.EnsureDispatch("Photoshop.Application")
    except Exception as ensure_exc:
        # Some Photoshop installations start successfully but cannot generate
        # the pywin32 type wrapper. Attach without generating it in that case.
        try:
            app = win32com.client.Dispatch("Photoshop.Application")
        except Exception as dispatch_exc:
            raise RuntimeError(
                "Could not connect to Adobe Photoshop through Windows COM. "
                f"EnsureDispatch: {ensure_exc!r}; Dispatch: {dispatch_exc!r}"
            ) from dispatch_exc

    try:
        app.Visible = True
    except Exception:
        pass  # An existing, hidden Photoshop session still supports automation.
    return app


def check_pngs(frame_path: Path, mask_path: Path) -> bool:
    """Check equal canvas sizes and whether the mask contains exact black."""
    from PIL import Image

    with Image.open(frame_path) as frame, Image.open(mask_path) as mask:
        if frame.size != mask.size:
            raise ValueError(
                f"Image size mismatch: frame {frame.size}, segmentation {mask.size}"
            )
        # The input mask is specified as black/white grayscale. If all pixels
        # are white, Photoshop's Color Range would have an empty selection.
        return mask.convert("L").histogram()[0] > 0


def prepare_photoshop_document(
    app: Any, document: Any, mask_path: Path, has_black: bool
) -> None:
    """Import the mask, remove black with Color Range, and ready the PSD."""
    app.ActiveDocument = document
    if int(document.Mode) != PS_RGB_MODE:
        document.ChangeMode(PS_RGB_MODE)
    document.ActiveLayer.Name = "Background"

    mask_document = None
    try:
        mask_document = app.Open(str(mask_path.resolve()))
        imported = mask_document.ActiveLayer.Duplicate(
            document, PS_PLACE_AT_BEGINNING
        )
    finally:
        if mask_document is not None:
            mask_document.Close(PS_DO_NOT_SAVE_CHANGES)
        app.ActiveDocument = document

    imported.Name = "segmentation"
    imported.Visible = True
    imported.Opacity = 100
    document.ActiveLayer = imported

    # PNGs opened as pixel layers are already rasterized. If Photoshop returns
    # another layer kind in a particular version, rasterize before deletion.
    # ExtendScript is invoked through the same COM session as the working v3.
    javascript = r"""
        (function () {
            var doc = app.activeDocument;
            var seg = doc.activeLayer;
            var c = charIDToTypeID;
            var s = stringIDToTypeID;

            if (seg.kind !== LayerKind.NORMAL) {
                var raster = new ActionDescriptor();
                var rasterRef = new ActionReference();
                rasterRef.putEnumerated(c('Lyr '), c('Ordn'), c('Trgt'));
                raster.putReference(c('null'), rasterRef);
                executeAction(s('rasterizeLayer'), raster, DialogModes.NO);
                seg = doc.activeLayer;
            }

            if (HAS_BLACK) {
                var black = new ActionDescriptor();
                black.putDouble(c('Rd  '), 0);
                black.putDouble(c('Grn '), 0);
                black.putDouble(c('Bl  '), 0);
                var range = new ActionDescriptor();
                range.putInteger(c('Fzns'), 0);
                range.putObject(c('Mnm '), c('RGBC'), black);
                range.putObject(c('Mxm '), c('RGBC'), black);
                executeAction(c('ClrR'), range, DialogModes.NO);
                doc.selection.clear();
                doc.selection.deselect();
            }

            var drawing = doc.artLayers.add();
            drawing.name = 'Drawing';
            drawing.visible = true;
            doc.activeLayer = seg;

            var white = new SolidColor();
            white.rgb.red = 255; white.rgb.green = 255; white.rgb.blue = 255;
            var blackColor = new SolidColor();
            blackColor.rgb.red = 0;
            blackColor.rgb.green = 0;
            blackColor.rgb.blue = 0;
            app.foregroundColor = white;
            app.backgroundColor = blackColor;

            var selectPencil = new ActionDescriptor();
            var pencilRef = new ActionReference();
            pencilRef.putClass(s('pencilTool'));
            selectPencil.putReference(c('null'), pencilRef);
            executeAction(c('slct'), selectPencil, DialogModes.NO);
            doc.activeLayer = seg;
        }());
    """.replace("HAS_BLACK", "true" if has_black else "false")
    app.DoJavaScript(javascript)


def save_as_psd(app: Any, document: Any, destination: Path) -> None:
    try:
        options = app.Application.PhotoshopSaveOptions()
    except Exception:
        import win32com.client

        options = win32com.client.Dispatch("Photoshop.PhotoshopSaveOptions")
    options.Layers = True
    document.SaveAs(str(destination.resolve()), options, True)


def create_one_psd(
    app: Any, frame_path: Path, mask_path: Path, destination: Path
) -> None:
    has_black = check_pngs(frame_path, mask_path)
    document = None
    temporary_path = None
    try:
        try:
            document = app.Open(str(frame_path.resolve()))
            prepare_photoshop_document(app, document, mask_path, has_black)

            # Save to a temporary PSD first: a failed export must not destroy
            # a previously completed PSD when --overwrite is used.
            with tempfile.NamedTemporaryFile(
                prefix="_building_", suffix=".psd", dir=destination.parent,
                delete=False,
            ) as temporary:
                temporary_path = Path(temporary.name)
            temporary_path.unlink()
            save_as_psd(app, document, temporary_path)
        finally:
            if document is not None:
                document.Close(PS_DO_NOT_SAVE_CHANGES)

        if temporary_path is None or not temporary_path.is_file():
            raise RuntimeError("Photoshop did not create the temporary PSD")
        os.replace(temporary_path, destination)
    finally:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)


def find_cases(root: Path) -> list[Path]:
    cases: list[Path] = []
    for top_name in TOP_LEVEL_NAMES:
        top = root / top_name
        if not top.is_dir():
            print(f"WARNING: Top-level folder not found: {top}", file=sys.stderr)
            continue
        cases.extend(
            sorted((p for p in top.iterdir() if p.is_dir()),
                   key=lambda p: p.name.casefold())
        )
    return cases


def main() -> int:
    args = parse_args()
    root = args.root.expanduser().resolve()
    if not root.is_dir():
        print(f"ERROR: Root directory not found: {root}", file=sys.stderr)
        return 2

    cases = find_cases(root)
    if not cases:
        print("ERROR: No case folders found under shiyuan/ or amirah/.", file=sys.stderr)
        return 2

    jobs: list[tuple[Path, list[Path]]] = []
    for case in cases:
        frames_dir = case / "frames"
        if not frames_dir.is_dir():
            print(f"WARNING: Missing frames folder: {frames_dir}", file=sys.stderr)
            continue
        frames = sorted(
            (p for p in frames_dir.iterdir()
             if p.is_file() and p.suffix.lower() == ".png"),
            key=lambda p: p.name.casefold(),
        )
        if frames:
            jobs.append((case, frames))

    if not jobs:
        print("ERROR: No PNG frames found.", file=sys.stderr)
        return 2

    try:
        import PIL  # noqa: F401
        app = connect_to_photoshop()
    except (ImportError, RuntimeError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    total_created = total_skipped = total_missing = total_errors = 0
    for case, frames in jobs:
        output = case / "photoshop"
        output.mkdir(exist_ok=True)
        report: list[str] = []
        print(f"\n{case} ({len(frames)} PNG frames)", flush=True)

        for number, frame in enumerate(frames, 1):
            mask = case / "segmentation" / frame.name
            target = output / (frame.stem + ".psd")
            label = f"[{number}/{len(frames)}] {frame.name}"

            if not mask.is_file():
                total_missing += 1
                report.append(f"MISSING SEGMENTATION: {frame.name}")
                print(f"  {label}: missing segmentation; skipped", flush=True)
                continue
            if target.exists() and not args.overwrite:
                total_skipped += 1
                print(f"  {label}: PSD exists; skipped", flush=True)
                continue

            try:
                create_one_psd(app, frame, mask, target)
                total_created += 1
                print(f"  {label}: saved {target.name}", flush=True)
            except Exception as exc:
                total_errors += 1
                report.append(f"ERROR: {frame.name}: {exc}")
                print(f"  {label}: ERROR: {exc}", file=sys.stderr, flush=True)

        (output / "error.txt").write_text(
            "\n".join(report) + "\n" if report else "No missing masks or errors.\n",
            encoding="utf-8",
        )

    print(
        f"\nDone: {total_created} created, {total_skipped} already existed, "
        f"{total_missing} missing masks, {total_errors} errors."
    )
    return 1 if total_errors or total_missing else 0


if __name__ == "__main__":
    raise SystemExit(main())
