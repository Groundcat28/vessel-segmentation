"""Windows/Photoshop coronary centerline labeller v6.
Run: python centerline_labeller_v6.py
Dependencies: numpy Pillow scipy scikit-image psd-tools pywin32
Progress saves only on Home and completed-file save, using unique recovery
snapshots (three retained). PSD export uses direct Windows COM, with no Fill command.
Existing v1 .npz and leftover .npz.tmp progress files can be resumed.
"""
from __future__ import annotations

import hashlib
import json
import os
import ntpath
from pathlib import Path
import queue
import shutil
import sys
import tempfile
import threading
import time
import zipfile
import traceback
import uuid
from collections import deque
from dataclasses import dataclass

import numpy as np
from PIL import Image, ImageTk
from psd_tools import PSDImage
from scipy import ndimage as ndi
from scipy.spatial import cKDTree
from skimage.draw import line
from skimage.morphology import skeletonize

# Editable settings. Distances are in original image pixels, not screen pixels.
LABELS = ("LM", "LAD", "LCX", "OM", "D", "septal", "ramus", "Remove")
RED_MIN, GREEN_MAX, BLUE_MAX = 240, 30, 30
GAP_MAX_DISTANCE = 2.0  # Inclusive Euclidean distance between pixel centres.
CLICK_RADIUS = 8.0
PROGRESS_FOLDER = "photoshop_labelling_progress"
SNAPSHOTS_TO_KEEP = 3
ALLOW_BACKGROUND_EDITS = True  # Reuse labels after file edits if centerline pixels still match.
SCHEMA = 1
COLORS = {"LM": (255, 200, 50), "LAD": (50, 200, 255),
          "LCX": (190, 100, 255), "OM": (80, 230, 160),
          "D": (255, 150, 60), "septal": (240, 120, 200),
          "ramus": (180, 220, 80), "Remove": (100, 100, 100)}


def fingerprint(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def rgba_canvas(layer, size):
    """Read actual stored pixels, independent of layer visibility/opacity."""
    result = Image.new("RGBA", size)
    image = layer.topil(apply_icc=False)
    if image is not None:
        result.paste(image.convert("RGBA"), (layer.left, layer.top))
    return result


def red_mask(image):
    a = np.asarray(image.convert("RGBA"))
    return ((a[..., 0] >= RED_MIN) & (a[..., 1] <= GREEN_MAX)
            & (a[..., 2] <= BLUE_MAX) & (a[..., 3] > 0))


def read_psd(path):
    psd = PSDImage.open(path)
    if psd.depth != 8 or int(psd.color_mode) != 3:
        raise ValueError("This version requires an 8-bit RGB PSD. Convert a copy in Photoshop first.")
    leaves = [l for l in psd.descendants() if not l.is_group()]
    protected = {}
    for name in ("background", "segmentation"):
        found = [l for l in leaves if l.name.strip().lower() == name]
        if len(found) != 1:
            raise ValueError(f"Expected exactly one {name!r} layer; found {len(found)}.")
        protected[name] = found[0]
    bg = rgba_canvas(protected["background"], psd.size).convert("RGB")
    masks = []
    notes = []
    # Normalize the in-memory working copy before extracting centerlines.
    for layer in psd.descendants():
        if layer.name.strip().lower() not in ("background", "segmentation"):
            layer.opacity = 255
    for layer in leaves:
        if layer in protected.values():
            continue
        if layer.kind != "pixel":
            raise ValueError(f"Unsupported centerline layer {layer.name!r}: {layer.kind}. Rasterize a copy first.")
        if layer.has_mask() or layer.has_vector_mask():
            raise ValueError(f"Centerline layer {layer.name!r} has a layer/vector mask. Apply its mask in a copy first.")
        mask = red_mask(rgba_canvas(layer, psd.size))
        if mask.any():
            masks.append((layer.name, mask))
        else:
            notes.append(f"Ignored layer without red pixels: {layer.name}")
    return psd, bg, masks, notes


def graph_from_skeleton(skeleton):
    """8-connectivity without redundant diagonal triangle edges at elbows."""
    nodes = set(map(tuple, np.argwhere(skeleton)))
    graph = {p: set() for p in nodes}
    for y, x in nodes:
        for dy, dx in ((0, 1), (1, 0), (1, 1), (1, -1)):
            q = (y + dy, x + dx)
            if q not in nodes:
                continue
            if dy and dx and ((y + dy, x) in nodes or (y, x + dx) in nodes):
                continue
            graph[(y, x)].add(q)
            graph[q].add((y, x))
    return graph


def components(graph, excluded=frozenset()):
    remaining = set(graph) - set(excluded)
    result = []
    while remaining:
        seed = min(remaining)
        remaining.remove(seed)
        comp, todo = [seed], [seed]
        while todo:
            p = todo.pop()
            for q in sorted(graph[p]):
                if q in remaining:
                    remaining.remove(q)
                    todo.append(q)
                    comp.append(q)
        result.append(comp)
    return result


def bridge_gaps(mask, max_distance=GAP_MAX_DISTANCE):
    """Connect nearby disconnected skeletons; require at least one endpoint.

    Only mutual-free endpoints are used once, and the closest candidate wins.
    Endpoint-to-interior connections are allowed (a small gap at a T junction).
    """
    mask = mask.copy()
    sk = skeletonize(mask)
    graph = graph_from_skeleton(sk)
    if not graph or max_distance <= 0:
        return mask, []
    pts = np.array(sorted(graph))
    tree = cKDTree(pts)
    comp = {}
    for i, cc in enumerate(components(graph)):
        for p in cc:
            comp[p] = i
    candidates = []
    for p in sorted(graph):
        if len(graph[p]) > 1:
            continue
        for j in tree.query_ball_point(p, max_distance):
            q = tuple(pts[j])
            distance = float(np.linalg.norm(np.array(p) - pts[j]))
            if comp[p] != comp[q] and 0 < distance <= max_distance:
                candidates.append((distance, p, q))
    used = set()
    parent = list(range(max(comp.values()) + 1))
    def root(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i
    added = []
    for _, p, q in sorted(candidates):
        if p in used or (len(graph[q]) <= 1 and q in used):
            continue
        a, b = root(comp[p]), root(comp[q])
        if a == b:
            continue
        rr, cc = line(*p, *q)
        mask[rr, cc] = True
        parent[a] = b
        used.add(p)
        if len(graph[q]) <= 1:
            used.add(q)
        added.append((p, q))
    return mask, added


@dataclass
class Segment:
    points: np.ndarray  # N x 2 integer (y, x), original thickness retained.
    label: str | None = None


def assign_pixels(mask, seed_components):
    """Partition all source pixels by nearest branch; no source pixel is lost."""
    if not seed_components:
        return []
    seeds = np.concatenate([np.asarray(c, dtype=np.int32) for c in seed_components])
    owners = np.concatenate([np.full(len(c), i, dtype=np.int32)
                             for i, c in enumerate(seed_components)])
    pixels = np.argwhere(mask).astype(np.int32)
    _, indices = cKDTree(seeds).query(pixels)
    assignments = owners[indices]
    return [pixels[assignments == i] for i in range(len(seed_components))
            if np.any(assignments == i)]


def automatic_segments(mask):
    if not mask.any():
        return []
    graph = graph_from_skeleton(skeletonize(mask))
    junctions = {p for p in graph if len(graph[p]) > 2}
    paths = components(graph, junctions)
    # Pathological all-junction clusters are retained, never silently discarded.
    for cc in components(graph):
        if all(p in junctions for p in cc):
            paths.append(cc)
    if not paths:
        paths = [list(graph)]
    segments = [Segment(p) for p in assign_pixels(mask, paths)]
    segments.sort(key=lambda s: (-len(s.points), tuple(s.points[0])))
    return segments


def split_segment(segment, shape, y, x):
    mask = np.zeros(shape, bool)
    mask[tuple(segment.points.T)] = True
    graph = graph_from_skeleton(skeletonize(mask))
    if not graph:
        raise ValueError("This segment has no centreline pixels.")
    p = min(graph, key=lambda q: (q[0] - y) ** 2 + (q[1] - x) ** 2)
    if np.hypot(p[0] - y, p[1] - x) > CLICK_RADIUS:
        raise ValueError("Click closer to the active red segment.")
    before = components(graph)
    after = components(graph, {p})
    if len(before) != 1 or len(after) != 2:
        raise ValueError("Choose an internal point on a simple open segment, away from endpoints. "
                         "A closed loop cannot be divided by one cut.")
    # Only the graph is cut. All original pixels, including the cut point,
    # are assigned to one side, keeping the saved union continuous.
    return [Segment(points, segment.label) for points in assign_pixels(mask, after)]


def build_segments(masks, shape, review=False):
    union = np.zeros(shape, bool)
    for _, mask in masks:
        union |= mask
    bridges = []
    if not review:
        union, bridges = bridge_gaps(union)
    segments = automatic_segments(union)
    if review:
        # Seed from saved layer identities; mixed-label automatic branches are
        # partitioned by their exact saved masks so existing labels never vanish.
        preserved = []
        for name, mask in masks:
            label = next((s for s in LABELS[:-1] if s.lower() == name.lower()), None)
            for seg in automatic_segments(mask):
                seg.label = label
                preserved.append(seg)
        segments = preserved
    return segments, bridges


def save_session(path, source, source_hash, segments, current, undo):
    arrays = {}
    def encode(items, prefix):
        labels = []
        for i, seg in enumerate(items):
            arrays[f"{prefix}{i}"] = seg.points.astype(np.int32)
            labels.append(seg.label)
        return labels
    metadata = {"schema": SCHEMA, "source": str(Path(source).resolve()),
                "sha256": source_hash, "current": current,
                "labels": encode(segments, "s"), "undo": []}
    for i, (items, index) in enumerate(undo):
        metadata["undo"].append({"labels": encode(items, f"u{i}_"), "current": index})
    arrays["metadata"] = np.array(json.dumps(metadata))
    path = Path(path)
    folder = snapshot_folder(path)
    folder.mkdir(parents=True, exist_ok=True)
    # No overwrite or rename: Dropbox can keep any older file open without
    # blocking a new checkpoint. Incomplete ZIPs are ignored on resume.
    destination = folder / f"s_{time.time_ns():x}_{uuid.uuid4().hex[:6]}.npz"
    with destination.open("xb") as f:
        np.savez_compressed(f, **arrays)
        f.flush()
        os.fsync(f.fileno())
    # Keep recent recovery copies. Locked older copies can remain harmlessly.
    for old in sorted(folder.glob("s_*.npz"), reverse=True)[SNAPSHOTS_TO_KEEP:]:
        try:
            old.unlink()
        except OSError:
            pass


def windows_extended_path(path):
    """Use Windows extended-length paths for Python file I/O, including UNC."""
    text = os.fspath(path)
    if text.startswith("\\\\?\\"):
        return text
    text = ntpath.abspath(text)
    if text.startswith("\\\\"):
        return "\\\\?\\UNC\\" + text[2:]
    return "\\\\?\\" + text


def progress_io_path(path):
    return Path(windows_extended_path(path)) if sys.platform == "win32" else Path(path)


def snapshot_folder(path):
    path = progress_io_path(path)
    # Avoid repeating the long PSD filename inside the progress path.
    key = hashlib.sha256(path.name.encode("utf-8")).hexdigest()[:12]
    return path.parent / ("p_" + key)


def legacy_snapshot_folder(path):
    path = progress_io_path(path)
    return path.with_name(path.name + ".snapshots")


def progress_candidates(path):
    path = progress_io_path(path)
    candidates = []
    for folder, pattern in ((snapshot_folder(path), "s_*.npz"),
                            (legacy_snapshot_folder(path), "session_*.npz")):
        if folder.exists():
            candidates.extend(folder.glob(pattern))
    # Resume v1, v2 and v3 saves, including a v1 rename interrupted by a lock.
    candidates.extend(p for p in (path, path.with_name(path.name + ".tmp")) if p.is_file())
    stamped = []
    for candidate in candidates:
        try:
            stamped.append((candidate.stat().st_mtime_ns, candidate.name, candidate))
        except OSError:
            continue
    return [p for _, _, p in sorted(stamped, reverse=True)]


def has_progress(path):
    return bool(progress_candidates(path))


def clear_progress(path):
    errors = []
    for candidate in progress_candidates(path):
        try:
            candidate.unlink(missing_ok=True)
        except OSError as e:
            errors.append(str(e))
    for folder in (snapshot_folder(path), legacy_snapshot_folder(path)):
        try:
            folder.rmdir()
        except OSError:
            pass
    if errors:
        raise OSError("; ".join(errors))


def load_session(path, source, source_hash, allow_changed_source=False):
    failures = []
    mismatch = False
    for candidate in progress_candidates(path):
        try:
            with np.load(candidate, allow_pickle=False) as z:
                meta = json.loads(str(z["metadata"]))
                if (meta["schema"] != SCHEMA
                        or (not allow_changed_source and meta["sha256"] != source_hash)
                        or meta["source"] != str(Path(source).resolve())):
                    mismatch = True
                    continue
                def decode(labels, prefix):
                    return [Segment(z[f"{prefix}{i}"].copy(), label) for i, label in enumerate(labels)]
                segments = decode(meta["labels"], "s")
                undo = [(decode(item["labels"], f"u{i}_"), item["current"])
                        for i, item in enumerate(meta.get("undo", []))]
                return segments, min(meta["current"], max(0, len(segments) - 1)), undo
        except (OSError, ValueError, KeyError, EOFError, zipfile.BadZipFile) as e:
            failures.append(f"{candidate.name}: {e}")
    if mismatch:
        raise ValueError("Saved progress belongs to a different version of this PSD. "
                         "Move its progress checkpoints aside before starting over.")
    raise ValueError("No readable progress snapshot was found. " + "; ".join(failures))


def validate_progress_geometry(segments, masks, shape, review=False):
    """Background edits are allowed; retained segment coordinates must still fit."""
    expected = np.zeros(shape, bool)
    for _, mask in masks:
        expected |= mask
    if not review:
        expected, _ = bridge_gaps(expected)
    restored = np.zeros(shape, bool)
    for seg in segments:
        points = seg.points
        if (points.ndim != 2 or points.shape[1] != 2
                or not np.issubdtype(points.dtype, np.integer)
                or np.any(points < 0) or np.any(points[:, 0] >= shape[0])
                or np.any(points[:, 1] >= shape[1])):
            raise ValueError("Saved segment coordinates do not fit this PSD. Progress has been left untouched.")
        restored[tuple(points.T)] = True
    if not np.array_equal(restored, expected):
        raise ValueError("The centerline pixels changed in this PSD. Background edits can be bypassed, "
                         "but these labels no longer match the centerlines. Existing progress has been left untouched.")


def export_masks(segments, shape):
    if any(seg.label not in LABELS for seg in segments):
        raise ValueError("Label every segment before saving the completed PSD.")
    masks = {}
    for seg in segments:
        if seg.label == "Remove":
            continue
        masks.setdefault(seg.label, np.zeros(shape, bool))[tuple(seg.points.T)] = True
    return masks


def verify_output(source, output, expected):
    old = PSDImage.open(source)
    new = PSDImage.open(output)
    if old.size != new.size:
        raise ValueError("Saved PSD dimensions changed.")
    def protected(psd):
        return {l.name.strip().lower(): l for l in psd.descendants()
                if not l.is_group() and l.name.strip().lower() in ("background", "segmentation")}
    a, b = protected(old), protected(new)
    if a.keys() != b.keys():
        raise ValueError("Protected layers missing from the saved PSD.")
    for name in a:
        if (not np.array_equal(np.asarray(rgba_canvas(a[name], old.size)),
                               np.asarray(rgba_canvas(b[name], new.size)))
                or a[name].opacity != b[name].opacity):
            raise ValueError(f"Saved {name} layer differs from the source.")
    found = {}
    for layer in new.descendants():
        if layer.is_group() or layer.name.strip().lower() in a:
            continue
        if layer.name not in expected or layer.name in found:
            raise ValueError(f"Unexpected or duplicate output layer: {layer.name}")
        im = np.asarray(rgba_canvas(layer, new.size))
        active = im[..., 3] > 0
        if (layer.opacity != 255 or np.any(im[active] != np.array([255, 0, 0, 255]))
                or not np.array_equal(active, expected[layer.name])):
            raise ValueError(f"Saved pixels/opacity differ in layer {layer.name}.")
        found[layer.name] = True
    if set(found) != set(expected):
        raise ValueError("One or more output label layers are missing.")


def copy_psd_without_centerlines(source, destination, expected_hash):
    """Complete a no-centerline PSD byte-for-byte, without launching Photoshop."""
    source = progress_io_path(source)
    destination = progress_io_path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    if destination.exists():
        raise FileExistsError(f"A completed output already exists: {destination}")
    candidate = destination.parent / ("labeller_tmp_" + uuid.uuid4().hex[:12] + ".partial")
    try:
        shutil.copyfile(source, candidate)
        if fingerprint(candidate) != expected_hash or fingerprint(source) != expected_hash:
            raise RuntimeError("PSD changed while copying. It has not been marked complete; reopen it and retry.")
        for attempt, delay in enumerate((.25, .5, 1, 2, 4, 0)):
            try:
                os.replace(candidate, destination)
                break
            except PermissionError:
                if attempt == 5:
                    raise
                time.sleep(delay)
    finally:
        try:
            candidate.unlink(missing_ok=True)
        except OSError:
            pass


def connect_to_photoshop():
    import win32com.client
    try:
        app = win32com.client.gencache.EnsureDispatch("Photoshop.Application")
    except Exception:
        app = win32com.client.Dispatch("Photoshop.Application")
    return app


def com_items(collection):
    # Photoshop COM collections are 1-indexed. Materialize before mutations.
    return [collection.Item(i) for i in range(1, int(collection.Count) + 1)]


def prepare_photoshop_document(document):
    """Retain protected raster layers and their grouping; remove other layers."""
    def visit(parent):
        for layer in com_items(parent.ArtLayers):
            if str(layer.Name).strip().lower() in ("background", "segmentation"):
                continue
            layer.AllLocked = False
            layer.Opacity = 100
            layer.Delete()
        for group in com_items(parent.LayerSets):
            group.AllLocked = False
            group.Opacity = 100
            visit(group)
            if int(group.Layers.Count) == 0:
                group.Delete()
    visit(document)


def wait_for_import(document, name, previous_count):
    deadline = time.monotonic() + 15
    observation = "unavailable"
    while True:
        try:
            names = [str(layer.Name) for layer in com_items(document.ArtLayers)]
            observation = repr(names)
            if len(names) == previous_count + 1 and name in names:
                return
        except Exception as e:
            observation = str(e)
        if time.monotonic() >= deadline:
            raise RuntimeError(f"Photoshop did not confirm imported layer {name!r}: {observation}")
        time.sleep(.2)


def import_label_layer(app, document, png, label, left, top):
    annotation = None
    try:
        previous_count = int(document.ArtLayers.Count)
        annotation = app.Open(str(Path(png).absolute()))
        layer = annotation.ActiveLayer.Duplicate(document, 1)  # psPlaceAtBeginning
        app.ActiveDocument = document
        document.ActiveLayer = layer
        layer.Name = label
        layer.Opacity = 100
        layer.FillOpacity = 100
        layer.Visible = True
        layer.BlendMode = 2  # psNormalBlend
        bounds = layer.Bounds
        def pixels(value):
            return float(value.Value) if hasattr(value, "Value") else float(value)
        dx, dy = left - pixels(bounds[0]), top - pixels(bounds[1])
        if abs(dx) > .001 or abs(dy) > .001:
            layer.Translate(dx, dy)
        wait_for_import(document, label, previous_count)
    finally:
        if annotation is not None:
            try:
                annotation.Close(2)  # psDoNotSaveChanges
            except Exception:
                pass
        try:
            app.ActiveDocument = document
        except Exception:
            pass


def save_as_psd(app, document, destination):
    # Same SaveOptions/SaveAs forms as the user's working Photoshop script.
    try:
        options = app.Application.PhotoshopSaveOptions()
    except Exception:
        import win32com.client
        options = win32com.client.Dispatch("Photoshop.PhotoshopSaveOptions")
    options.Layers = True
    document.SaveAs(str(Path(destination).absolute()), options, True)


def photoshop_save(source, destination, segments, shape):
    """Save through direct COM; no JavaScript or Photoshop Fill command."""
    if sys.platform != "win32":
        raise RuntimeError("PSD saving requires Windows and installed Photoshop.")
    import pythoncom
    masks = export_masks(segments, shape)
    destination = Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    # Photoshop operates entirely in the local Windows temp folder. Dropbox
    # only sees the final validated bytes, never Photoshop working directories.
    with tempfile.TemporaryDirectory(prefix="centerline_labeller_", ignore_cleanup_errors=True) as local:
        local = Path(local)
        staged = local / "labelled.psd"
        work = local / "working.psd"
        shutil.copy2(source, work)
        app = document = previous_document = None
        previous_units = previous_dialogs = None
        pythoncom.CoInitialize()
        stage = "connecting to Photoshop"
        try:
            app = connect_to_photoshop()
            if int(app.Documents.Count):
                previous_document = app.ActiveDocument
            previous_dialogs = app.DisplayDialogs
            previous_units = app.Preferences.RulerUnits
            app.DisplayDialogs = 3  # psDisplayNoDialogs
            app.Preferences.RulerUnits = 1  # psPixels
            stage = "opening the working PSD"
            document = app.Open(str(work.absolute()))
            stage = "preparing the protected layers"
            prepare_photoshop_document(document)
            for label in reversed(LABELS[:-1]):
                if label not in masks:
                    continue
                stage = f"importing {label}"
                mask = masks[label]
                rgba = np.zeros((*shape, 4), np.uint8)
                rgba[mask] = (255, 0, 0, 255)
                png = local / f"{label}.png"
                Image.fromarray(rgba).save(png)
                yy, xx = np.where(mask)
                import_label_layer(app, document, png, label, int(xx.min()), int(yy.min()))
            stage = "saving the staged PSD"
            save_as_psd(app, document, staged)
            if not staged.is_file() or staged.stat().st_size == 0:
                raise RuntimeError("Photoshop did not create a nonempty PSD.")
            document.Close(2)
            document = None
        except Exception as exc:
            raise RuntimeError(f"Photoshop failed while {stage}: {exc}") from exc
        finally:
            if document is not None:
                try:
                    document.Close(2)
                except Exception:
                    pass
            if app is not None:
                # Cleanup must never replace the original error with a
                # secondary 'document no longer valid' COM exception.
                try:
                    if previous_units is not None:
                        app.Preferences.RulerUnits = previous_units
                except Exception:
                    pass
                try:
                    if previous_dialogs is not None:
                        app.DisplayDialogs = previous_dialogs
                except Exception:
                    pass
                try:
                    if previous_document is not None:
                        app.ActiveDocument = previous_document
                except Exception:
                    pass
            pythoncom.CoUninitialize()
        verify_output(source, staged, masks)
        candidate = destination.parent / ("labeller_tmp_" + uuid.uuid4().hex + ".partial")
        try:
            shutil.copyfile(staged, candidate)
            # Check the copied bytes too before replacing a completed output.
            verify_output(source, candidate, masks)
            for attempt, delay in enumerate((.25, .5, 1, 2, 4, 0)):
                try:
                    os.replace(candidate, destination)
                    break
                except PermissionError:
                    if attempt == 5:
                        raise
                    time.sleep(delay)
        finally:
            try:
                candidate.unlink(missing_ok=True)
            except OSError:
                pass

# GUI is imported lazily so core image processing can be tested without a display.
def run_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    class Viewer(tk.Canvas):
        def __init__(self, parent, select, split):
            super().__init__(parent, background="#15181d", highlightthickness=0)
            self.select_callback, self.split_callback = select, split
            self.image = None
            self.scale = 1.
            self.offset = (0., 0.)
            self.fitted = False
            self.bind("<Configure>", self.resize)
            self.bind("<MouseWheel>", self.zoom)
            self.bind("<Button-4>", lambda e: self.zoom(e, 1))
            self.bind("<Button-5>", lambda e: self.zoom(e, -1))
            self.bind("<Button-2>", self.pan_start)
            self.bind("<B2-Motion>", self.pan_move)
            self.bind("<Button-3>", self.pan_start)
            self.bind("<B3-Motion>", self.pan_move)
            self.bind("<Button-1>", self.click)
            self.bind("<Double-Button-1>", lambda e: self.fit())
        def set_image(self, im, reset=False):
            self.image = im
            if reset or not self.fitted:
                self.fit()
            else:
                self.draw()
        def resize(self, e):
            if self.image is not None:
                self.fit()
        def fit(self):
            if self.image is None:
                return
            w, h = max(1, self.winfo_width()), max(1, self.winfo_height())
            self.scale = min(w / self.image.width, h / self.image.height) * .97
            self.offset = ((w - self.image.width * self.scale) / 2,
                           (h - self.image.height * self.scale) / 2)
            self.fitted = True
            self.draw()
        def draw(self):
            self.delete("all")
            if self.image is None:
                return
            # Render only viewport, keeping memory bounded even at high zoom.
            w, h = max(1, self.winfo_width()), max(1, self.winfo_height())
            ox, oy = self.offset
            crop = self.image.transform((w, h), Image.Transform.AFFINE,
                (1 / self.scale, 0, -ox / self.scale, 0, 1 / self.scale, -oy / self.scale),
                resample=Image.Resampling.NEAREST, fillcolor=(21, 24, 29))
            self.photo = ImageTk.PhotoImage(crop)
            self.create_image(0, 0, image=self.photo, anchor="nw")
        def zoom(self, e, direction=None):
            if self.image is None:
                return
            direction = direction if direction is not None else (1 if e.delta > 0 else -1)
            factor = 1.25 if direction > 0 else .8
            new = min(40., max(.1, self.scale * factor))
            ox, oy = self.offset
            self.offset = (e.x - (e.x - ox) * new / self.scale,
                           e.y - (e.y - oy) * new / self.scale)
            self.scale = new
            self.draw()
        def pan_start(self, e):
            self.pan_anchor = (e.x, e.y, self.offset)
        def pan_move(self, e):
            x, y, (ox, oy) = self.pan_anchor
            self.offset = (ox + e.x - x, oy + e.y - y)
            self.draw()
        def click(self, e):
            if self.image is None:
                return
            x = (e.x - self.offset[0]) / self.scale
            y = (e.y - self.offset[1]) / self.scale
            self.select_callback(y, x)

    class App(tk.Tk):
        def __init__(self):
            super().__init__()
            self.title("Coronary centerline labeller v6")
            self.geometry("1440x900")
            self.minsize(1050, 680)
            self.root_folder = None
            self.source = self.progress = None
            self.bg = None
            self.segments, self.undo = [], []
            self.current, self.busy = 0, False
            self.dirty = False
            self.split_mode = tk.BooleanVar(value=False)
            self.context = tk.BooleanVar(value=False)
            self.events = queue.Queue()
            self.protocol("WM_DELETE_WINDOW", self.close_app)
            self.home = ttk.Frame(self, padding=14)
            self.editor = ttk.Frame(self, padding=8)
            self.home.pack(fill="both", expand=True)
            bar = ttk.Frame(self.home); bar.pack(fill="x")
            ttk.Button(bar, text="Choose parent folder…", command=self.choose_folder).pack(side="left")
            self.path_label = ttk.Label(bar, text="Select the folder containing photoshop")
            self.path_label.pack(side="left", padx=12)
            action = ttk.Frame(self.home); action.pack(fill="x", pady=12)
            ttk.Button(action, text="Continue next unfinished PSD", command=self.next_file).pack(side="left")
            ttk.Button(action, text="Open / review selected", command=self.open_selected).pack(side="left", padx=8)
            ttk.Button(action, text="Refresh", command=self.refresh_home).pack(side="left")
            self.files = ttk.Treeview(self.home, columns=("state",), show="tree headings", selectmode="browse")
            self.files.heading("#0", text="PSD filename"); self.files.heading("state", text="Status")
            self.files.column("state", width=220, stretch=False)
            scroll = ttk.Scrollbar(self.home, orient="vertical", command=self.files.yview)
            self.files.configure(yscrollcommand=scroll.set)
            scroll.pack(side="right", fill="y"); self.files.pack(fill="both", expand=True)
            self.files.bind("<Double-1>", lambda e: self.open_selected())
            self.home_info = ttk.Label(self.home, text="", wraplength=1100)
            self.home_info.pack(fill="x", pady=12)
            top = ttk.Frame(self.editor); top.pack(fill="x")
            ttk.Button(top, text="← Home / save progress", command=self.go_home).pack(side="left")
            self.title_label = ttk.Label(top, font=("Segoe UI", 11, "bold"))
            self.title_label.pack(side="left", padx=15)
            self.save_button = ttk.Button(top, text="Save completed PSD + next", command=self.save_complete)
            self.save_button.pack(side="right")
            middle = ttk.Panedwindow(self.editor, orient="horizontal"); middle.pack(fill="both", expand=True, pady=8)
            panels = ttk.Panedwindow(middle, orient="horizontal")
            middle.add(panels, weight=6)
            left_frame, right_frame = ttk.Frame(panels), ttk.Frame(panels)
            panels.add(left_frame, weight=1); panels.add(right_frame, weight=1)
            ttk.Label(left_frame, text="Original frame").pack()
            ttk.Label(right_frame, text="Active segment in red").pack()
            self.left = Viewer(left_frame, lambda y, x: None, None); self.left.pack(fill="both", expand=True)
            self.right = Viewer(right_frame, self.image_click, None); self.right.pack(fill="both", expand=True)
            sidebar = ttk.Frame(middle, width=180); middle.add(sidebar, weight=1)
            ttk.Label(sidebar, text="Segments").pack()
            self.segment_list = tk.Listbox(sidebar, width=24, exportselection=False)
            sb = ttk.Scrollbar(sidebar, command=self.segment_list.yview)
            self.segment_list.configure(yscrollcommand=sb.set)
            sb.pack(side="right", fill="y"); self.segment_list.pack(fill="both", expand=True)
            self.segment_list.bind("<<ListboxSelect>>", self.list_selected)
            controls = ttk.Frame(self.editor); controls.pack(fill="x")
            for i, label in enumerate(LABELS, 1):
                ttk.Button(controls, text=f"{i}: {label}", command=lambda s=label: self.label(s)).pack(side="left", padx=3)
                self.bind(str(i), lambda e, s=label: self.label(s))
            nav = ttk.Frame(self.editor); nav.pack(fill="x", pady=8)
            ttk.Button(nav, text="Previous", command=lambda: self.move(-1)).pack(side="left")
            ttk.Button(nav, text="Next", command=lambda: self.move(1)).pack(side="left", padx=4)
            ttk.Button(nav, text="Next unlabelled", command=self.next_unlabelled).pack(side="left", padx=4)
            ttk.Checkbutton(nav, text="Split mode (click active segment)", variable=self.split_mode,
                            command=self.update_status).pack(side="left", padx=12)
            ttk.Button(nav, text="Undo split", command=self.undo_split).pack(side="left")
            ttk.Checkbutton(nav, text="Show other segments", variable=self.context,
                            command=self.redraw).pack(side="left", padx=12)
            ttk.Button(nav, text="Fit both views", command=self.fit_views).pack(side="right")
            self.status = ttk.Label(self.editor, wraplength=1200); self.status.pack(fill="x")
            self.progress_status = ttk.Label(self.editor, text="Progress saves on Home or completed PSD save.", wraplength=1200)
            self.progress_status.pack(fill="x")
            ttk.Label(self.editor, text="Wheel: zoom • Right/middle drag: pan • Click a visible segment: select • "
                      "1–8: label • Left/Right arrows: navigate • Ctrl+Z: undo split").pack(fill="x", pady=5)
            self.bind("<Left>", lambda e: self.move(-1))
            self.bind("<Right>", lambda e: self.move(1))
            self.bind("<Control-z>", lambda e: self.undo_split())
            self.after(100, self.poll)
        def active(self):
            return bool(self.segments) and self.editor.winfo_ismapped() and not self.busy
        def start_job(self, function, callback):
            if self.busy:
                return
            self.busy = True
            self.configure(cursor="watch")
            def worker():
                try:
                    self.events.put((callback, function(), None))
                except Exception:
                    self.events.put((callback, None, traceback.format_exc()))
            threading.Thread(target=worker, daemon=True).start()
        def poll(self):
            try:
                callback, result, error = self.events.get_nowait()
                self.busy = False
                self.configure(cursor="")
                if error:
                    messagebox.showerror("Operation failed", error)
                    self.update_status()
                else:
                    callback(result)
            except queue.Empty:
                pass
            self.after(100, self.poll)
        def choose_folder(self):
            if self.busy:
                return
            folder = filedialog.askdirectory(title="Choose parent folder containing photoshop")
            if not folder:
                return
            root = Path(folder)
            if not (root / "photoshop").is_dir():
                messagebox.showerror("Folder not found", "The selected folder must contain a photoshop subfolder.")
                return
            try:
                (root / "photoshop_labelled").mkdir(exist_ok=True)
                (root / PROGRESS_FOLDER).mkdir(exist_ok=True)
            except OSError as e:
                messagebox.showerror("Cannot create output folders", str(e)); return
            self.root_folder = root
            self.path_label.configure(text=str(root))
            self.refresh_home()
        def progress_path(self, name):
            return self.root_folder / PROGRESS_FOLDER / (name + ".progress.npz")
        def refresh_home(self):
            if not self.root_folder or self.busy:
                return
            self.files.delete(*self.files.get_children())
            source = {p.name: p for p in (self.root_folder / "photoshop").iterdir() if p.suffix.lower() == ".psd"}
            output = {p.name: p for p in (self.root_folder / "photoshop_labelled").iterdir() if p.suffix.lower() == ".psd"}
            self.entries = {name: (source.get(name), output.get(name)) for name in sorted(source.keys() | output.keys(), key=str.casefold)}
            done = 0
            for name, (original, labelled) in self.entries.items():
                state = "Complete — click to review" if labelled else "Not started"
                done += bool(labelled)
                if has_progress(self.progress_path(name)):
                    state = "Complete — review in progress" if labelled else "In progress — resume"
                self.files.insert("", "end", iid=name, text=name, values=(state,))
            self.home_info.configure(text=f"{len(self.entries)} PSDs • {done} complete. "
                f"Progress: {self.root_folder / PROGRESS_FOLDER}. Completed files are skipped automatically.")
        def next_file(self):
            if self.busy or not self.root_folder:
                return
            self.refresh_home()
            for name, (original, labelled) in self.entries.items():
                if original and not labelled:
                    self.open_file(name); return
            messagebox.showinfo("Up to date", "All PSDs have completed outputs. Select any file to review it.")
        def open_selected(self):
            if self.busy or not self.root_folder:
                return
            selection = self.files.selection()
            if selection:
                self.open_file(selection[0])
        def open_file(self, name):
            original, labelled = self.entries[name]
            source = labelled or original
            progress = self.progress_path(name)
            self.home_info.configure(text=f"Loading {name}…")
            def load():
                psd, bg, masks, notes = read_psd(source)
                digest = fingerprint(source)
                if not masks and not labelled:
                    copy_psd_without_centerlines(source, self.root_folder / "photoshop_labelled" / name, digest)
                    try:
                        clear_progress(progress)
                    except OSError:
                        pass
                    return {"auto_completed": name}
                if has_progress(progress):
                    segments, current, undo = load_session(progress, source, digest,
                                                           allow_changed_source=ALLOW_BACKGROUND_EDITS)
                    if ALLOW_BACKGROUND_EDITS:
                        validate_progress_geometry(segments, masks, (psd.height, psd.width), review=bool(labelled))
                    bridges = []
                else:
                    segments, bridges = build_segments(masks, (psd.height, psd.width), review=bool(labelled))
                    current, undo = 0, []
                return bg, segments, current, undo, digest, bridges, notes
            def loaded(result):
                if isinstance(result, dict) and result.get("auto_completed"):
                    self.source = self.progress = None
                    self.segments, self.undo = [], []
                    self.dirty = False
                    self.editor.pack_forget()
                    self.home.pack(fill="both", expand=True)
                    self.refresh_home()
                    self.home_info.configure(text=f"Copied {name} unchanged: no red centerlines. Marked complete.")
                    self.after(0, self.next_file)
                    return
                self.bg, self.segments, self.current, self.undo, self.digest, bridges, notes = result
                self.source, self.progress = source, progress
                self.dirty = False
                self.progress_status.configure(text="Progress saves on Home or completed PSD save.")
                self.name = name
                self.bridges = len(bridges)
                self.split_mode.set(False)
                self.title_label.configure(text=name + (" — reviewing completed PSD" if labelled else ""))
                self.home.pack_forget(); self.editor.pack(fill="both", expand=True)
                self.left.set_image(self.bg, True)
                self.render(True)
                if notes:
                    self.status.configure(text=self.status.cget("text") + " • " + "; ".join(notes))
            self.start_job(load, loaded)
        def persist(self, force=False, report=True):
            if not self.source:
                return True
            if not force:
                self.dirty = True
                self.progress_status.configure(text="Unsaved changes — use Home or Save completed PSD to save.")
                return True
            if not self.dirty and has_progress(self.progress):
                return True
            try:
                save_session(self.progress, self.source, self.digest, self.segments, self.current, self.undo)
                self.dirty = False
                self.progress_status.configure(text="Progress saved at " + time.strftime("%H:%M:%S") + ".")
                return True
            except Exception as e:
                self.progress_status.configure(text="Progress save failed; changes remain in memory. " + str(e))
                if report:
                    messagebox.showerror("Progress could not be saved", str(e) + "\nChanges remain in memory; retry before closing.")
                return False
        def render(self, reset=False):
            self.segment_list.delete(0, "end")
            for i, seg in enumerate(self.segments):
                self.segment_list.insert("end", f"{i + 1:03d}  {seg.label or '— unlabelled'}  ({len(seg.points)} px)")
            self.segment_list.selection_clear(0, "end")
            if self.segments:
                self.segment_list.selection_set(self.current)
                self.segment_list.see(self.current)
            self.redraw(reset)
            self.update_status()
        def redraw(self, reset=False):
            if self.bg is None:
                return
            if not self.segments:
                self.right.set_image(self.bg, reset)
                return
            pixels = np.array(self.bg)
            if self.context.get():
                for i, seg in enumerate(self.segments):
                    if i != self.current:
                        pixels[tuple(seg.points.T)] = COLORS.get(seg.label, (80, 130, 140))
            pixels[tuple(self.segments[self.current].points.T)] = (255, 0, 0)
            self.right.set_image(Image.fromarray(pixels), reset)
        def update_status(self):
            if not self.segments:
                self.status.configure(text="Completed PSD contains no retained centerlines. Return Home to select another file.")
                self.save_button.configure(state="disabled")
                return
            n = sum(s.label is not None for s in self.segments)
            mode = "SPLIT MODE: click inside the active red segment" if self.split_mode.get() else "Select a label for the active red segment"
            self.status.configure(text=f"Segment {self.current + 1}/{len(self.segments)} • "
                f"Current label: {self.segments[self.current].label or 'unlabelled'} • "
                f"{n}/{len(self.segments)} labelled • {mode}" + (f" • {self.bridges} tiny gaps bridged" if self.bridges else ""))
            self.save_button.configure(state="normal" if n == len(self.segments) and not self.busy else "disabled")
        def label(self, label):
            if not self.active():
                return
            self.segments[self.current].label = label
            for k in range(1, len(self.segments) + 1):
                j = (self.current + k) % len(self.segments)
                if self.segments[j].label is None:
                    self.current = j; break
            self.persist(); self.render()
        def move(self, direction):
            if self.active():
                self.current = (self.current + direction) % len(self.segments)
                self.persist(); self.render()
        def next_unlabelled(self):
            if not self.active():
                return
            for k in range(1, len(self.segments) + 1):
                j = (self.current + k) % len(self.segments)
                if self.segments[j].label is None:
                    self.current = j; self.persist(); self.render(); return
        def list_selected(self, e):
            if not self.active():
                return
            selected = self.segment_list.curselection()
            if selected and self.current != selected[0]:
                self.current = selected[0]; self.persist(); self.render()
        def image_click(self, y, x):
            if not self.active():
                return
            if self.split_mode.get():
                try:
                    new = split_segment(self.segments[self.current], (self.bg.height, self.bg.width), y, x)
                except ValueError as e:
                    messagebox.showinfo("Choose another cut point", str(e)); return
                snapshot = [Segment(s.points.copy(), s.label) for s in self.segments]
                self.undo.append((snapshot, self.current))
                self.segments[self.current:self.current + 1] = new
                self.split_mode.set(False)
                self.persist(); self.render()
            elif self.context.get():
                distances = [float(np.min(np.sum((s.points - (y, x)) ** 2, axis=1))) for s in self.segments]
                j = int(np.argmin(distances))
                if distances[j] <= CLICK_RADIUS ** 2:
                    self.current = j; self.persist(); self.render()
        def undo_split(self):
            if not self.active() or not self.undo:
                return
            # Preserve label edits on unaffected segments made since the cut.
            prior, index = self.undo.pop()
            current_labels = {s.points.tobytes(): s.label for s in self.segments}
            for seg in prior:
                if seg.points.tobytes() in current_labels:
                    seg.label = current_labels[seg.points.tobytes()]
            self.segments, self.current = prior, index
            self.persist(); self.render()
        def fit_views(self):
            self.left.fit(); self.right.fit()
        def go_home(self):
            if self.busy:
                return
            if self.persist(force=True):
                self.editor.pack_forget(); self.home.pack(fill="both", expand=True)
                self.refresh_home()
        def save_complete(self):
            if not self.active() or any(s.label is None for s in self.segments):
                return
            if fingerprint(self.source) != self.digest:
                if not ALLOW_BACKGROUND_EDITS:
                    messagebox.showerror("PSD changed", "The PSD changed on disk. Your progress has been kept.")
                    return
                try:
                    psd, updated_bg, masks, _ = read_psd(self.source)
                    validate_progress_geometry(self.segments, masks, (psd.height, psd.width),
                                               review=self.source.parent.name.casefold() == "photoshop_labelled")
                    self.bg = updated_bg
                    self.digest = fingerprint(self.source)
                    self.dirty = True
                    self.left.set_image(self.bg, True)
                    self.redraw(True)
                except Exception as exc:
                    messagebox.showerror("Could not reuse labels", str(exc))
                    return
            if not self.persist(force=True):
                return
            dest = self.root_folder / "photoshop_labelled" / self.name
            self.status.configure(text="Saving through Photoshop and checking output pixels…")
            def save():
                photoshop_save(self.source, dest, self.segments, (self.bg.height, self.bg.width))
                # Mark PSD complete first; stale cleanup must not trigger a retry overwrite.
                try:
                    clear_progress(self.progress)
                    cleanup = None
                except OSError as e:
                    cleanup = str(e)
                return cleanup
            def saved(cleanup):
                self.source = self.progress = None
                self.segments = []
                self.editor.pack_forget(); self.home.pack(fill="both", expand=True)
                self.refresh_home()
                if cleanup:
                    messagebox.showwarning("PSD saved; progress cleanup failed", cleanup)
                self.next_file()
            self.start_job(save, saved)
        def close_app(self):
            if self.busy:
                messagebox.showinfo("Operation in progress", "Wait for loading or Photoshop saving to finish before closing.")
                return
            if self.source and self.dirty:
                messagebox.showinfo("Unsaved changes", "Return Home to save progress before closing. Progress saves only on Home or completion.")
                return
            self.destroy()
    App().mainloop()


if __name__ == "__main__":
    run_gui()
