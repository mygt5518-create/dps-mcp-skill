"""COM access, ownership and safe outputs. Kept independent of MCP transport."""
from __future__ import annotations

import ctypes
import math
import os
import re
import threading
import time
from contextlib import contextmanager
from pathlib import Path
from typing import Iterator, Sequence

from .models import EntityProperty, Point, Status, Vec, finite

VERSION = "25.1"
PROGID = f"AutoCAD.Application.{VERSION}"
REGISTRY_PATH = r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\acad.exe"
SPACE_NAMES = {"model": "ModelSpace", "paper": "PaperSpace"}
LAYER_RE = re.compile(r"^[^<>=/\\\":;?*|,`]+$")
HANDLE_RE = re.compile(r"^[A-Fa-f0-9]+$")
PROPERTY_RE = re.compile(r"^[A-Za-z][A-Za-z0-9_]*$")
UNSUPPORTED_PROPERTIES = {
    "objectid", "objectname", "handle", "ownerid", "application", "document",
    "acadobject", "acadentity", "entitytransparency", "entitytype",
}


class CadError(Exception):
    """An AutoCAD or validation failure suitable for an actionable MCP error."""


def check_layer(name: str) -> str:
    if not LAYER_RE.fullmatch(name) or len(name) > 255 or name != name.strip():
        raise CadError("Invalid layer name: avoid whitespace padding, wildcards and AutoCAD reserved characters.")
    return name


def dot(a: Vec, b: Vec) -> float:
    return a.x * b.x + a.y * b.y + a.z * b.z


def add(a: Point, b: Vec) -> Point:
    return Point(x=a.x + b.x, y=a.y + b.y, z=a.z + b.z)


def obj_list(collection, *args) -> list:
    # AutoCAD COM collections implement Item(index), not Python iteration.
    return [collection.Item(i, *args) for i in range(collection.Count)]


def vec_tuple(v: Vec) -> tuple[float, float, float]:
    return (v.x, v.y, v.z)


def point_tuple(p: Point) -> tuple[float, float, float]:
    return (p.x, p.y, p.z)


def com_point(xyz: Sequence[float]):
    # AutoCAD 2026 expects VT_ARRAY | VT_R8 (8197) for WCS coordinates. A
    # plain Python tuple is accepted for doubles but not for the point
    # arrays of some entities and dimension constructors.
    import win32com.client as wc

    return wc.VARIANT(8197, tuple(float(v) for v in xyz))


def com_doubles(values: Sequence[float]):
    import win32com.client as wc

    return wc.VARIANT(8197, tuple(float(v) for v in values))


def point_dict(point: Sequence[float]) -> dict:
    return {"x": finite(point[0]), "y": finite(point[1]), "z": finite(point[2])}


def registry_path() -> Path | None:
    import winreg

    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, REGISTRY_PATH) as key:
            value, kind = winreg.QueryValueEx(key, "")
            if kind != winreg.REG_SZ:
                return None
            return Path(value).resolve()
    except (FileNotFoundError, OSError):
        return None


def current_process_id() -> int:
    return ctypes.windll.kernel32.GetCurrentProcessId()


class CadSession:
    """Attach on demand on the MCP event-loop thread. Never quit existing AutoCAD."""

    def __init__(self) -> None:
        self._acad = None
        self.owned_pid: int | None = None
        self.registry_error: str | None = None
        # COM calls must be serialized on a single thread, and FastMCP executes
        # sync tools in worker threads. Create a dedicated STA worker so every
        # COM object is created and used in the same COM apartment.
        import queue

        self._work: queue.Queue = queue.Queue()
        self._worker = threading.Thread(target=self._run_worker, name="autocad-com", daemon=True)
        self._worker.start()

    def _run_worker(self) -> None:
        import pythoncom

        pythoncom.CoInitialize()
        try:
            while True:
                item = self._work.get()
                if item is None:
                    return
                fn, args, result, event = item
                try:
                    result["value"] = fn(*args)
                except BaseException as exc:
                    result["error"] = exc
                finally:
                    event.set()
        finally:
            self._acad = None
            pythoncom.CoUninitialize()

    def _run(self, fn, *args):
        if threading.current_thread() is self._worker:
            return fn(*args)
        import queue

        result: dict = {}
        event = threading.Event()
        self._work.put((fn, args, result, event))
        event.wait()
        if "error" in result:
            raise result["error"]
        return result.get("value")

    def _com(self):
        import win32com.client as wc

        if self._acad is None:
            try:
                self._acad = wc.GetActiveObject(PROGID)
            except Exception as exc:
                raise CadError("AutoCAD 2026 is not running. Call autocad_status with connect=true and launch=true, or open AutoCAD 2026 first.") from exc
            self._acad = wc.dynamic.Dispatch(self._acad._oleobj_, clsctx=1)
            try:
                version = str(self._acad.Version)
            except Exception as exc:
                self._acad = None
                raise CadError("The running instance is unavailable or busy. Finish any AutoCAD modal dialog and retry.") from exc
            if not version.startswith(VERSION):
                self._acad = None
                raise CadError(f"Connected AutoCAD is {version}; this server is for {VERSION}. Open the AutoCAD 2026 instance and retry.")
        return self._acad

    def _attach(self):
        return self._run(self._com)

    def _locked(self, fn, *args):
        """Serialize one public operation on the STA worker."""
        return self._run(fn, args)

    def _op(self, fn):
        """Run a complete COM operation (including sub-calls) on the STA worker."""
        return self._run(fn)

    def launch(self, visible: bool = True) -> dict:
        acad = self._com()
        if self.owned_pid is None:
            raise CadError("The attached AutoCAD instance was already running before the server started; refusing to hide it.")
        import win32com.client as wc

        acad.Visible = int(visible)
        return {"pid": self.owned_pid, "visible": visible}

    def start_if_needed(self, visible: bool = True) -> dict:
        if self._acad is not None:
            return {"pid": self.owned_pid, "launched": False}
        try:
            self._attach()
            return {"pid": self.owned_pid, "launched": False}
        except CadError:
            pass
        exe = registry_path()
        if exe is None or not exe.is_file():
            # Some per-user AutoCAD installations omit the machine-wide app
            # path entry. Fall back to its documented default install location.
            candidate = Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Autodesk" / "AutoCAD 2026" / "acad.exe"
            exe = candidate if candidate.is_file() else None
        if exe is None:
            raise CadError("AutoCAD 2026 executable was not found. Open AutoCAD 2026 manually, then retry.")
        import subprocess

        proc = subprocess.Popen([str(exe)], cwd=str(exe.parent))
        self.owned_pid = proc.pid
        return {"pid": proc.pid, "launched": True}

    def close_owned(self) -> None:
        """On server shutdown only detach; never terminate a user's AutoCAD instance."""
        self._acad = None

    def doc(self, name: str | None = None):
        acad = self._attach()
        docs = acad.Documents
        if name is None:
            try:
                active = acad.ActiveDocument
                return self._find_doc(acad, active.Name)
            except Exception as exc:
                raise CadError("No active AutoCAD drawing. Open a drawing with autocad_open_drawing or start a new one.") from exc
        return self._find_doc(acad, name)

    def _find_doc(self, acad, name: str):
        # AutoCAD 2026 may expose an automation-only instance whose Documents
        # collection is empty until a document is opened. Do not use
        # ActiveDocument in that state; it raises an OLE error.
        requested = Path(name).expanduser()
        import win32com.client as wc

        docs = wc.gencache.EnsureDispatch(acad.Documents)
        for doc in obj_list(docs):
            if requested.is_absolute():
                try:
                    if Path(doc.FullName).resolve() == requested.resolve():
                        return doc
                except (OSError, AttributeError):
                    pass
            if doc.Name.casefold() == requested.name.casefold():
                return doc
        raise CadError(f"Drawing '{name}' is not open. Check autocad_list_drawings and pass the exact name or full path.")

    def _space(self, doc, space: str = "model"):
        import win32com.client as wc

        if space == "paper":
            return wc.gencache.EnsureDispatch(doc.PaperSpace)
        return wc.gencache.EnsureDispatch(doc.ModelSpace)

    def _entity(self, doc, handle: str):
        if not HANDLE_RE.fullmatch(handle):
            raise CadError(f"Invalid AutoCAD handle '{handle}'. Use the hex handle returned by autocad_list_entities or a creation tool.")
        try:
            import win32com.client as wc

            return wc.gencache.EnsureDispatch(doc.HandleToObject(handle.upper()))
        except Exception as exc:
            raise CadError(f"No object with handle '{handle}' in '{doc.Name}'. Refresh handles with autocad_list_entities; handles are drawing-specific.") from exc

    def _entities(self, doc, handles: Sequence[str]):
        return [self._entity(doc, h) for h in dict.fromkeys(h.upper() for h in handles)]

    def _doc_info(self, doc) -> dict:
        # Some properties are fetched separately to avoid over-querying the
        # AutoCAD automation object while it is completing a document open.
        return {
            "name": doc.Name,
            "path": doc.FullName,
            "saved": bool(doc.Saved),
            "read_only": bool(doc.ReadOnly),
            "units": int(doc.GetVariable("INSUNITS")),
            "model_entities": int(doc.ModelSpace.Count),
        }

    def _typed_entity(self, entity, property_name: str):
        # AutoCAD's typelib is generated locally by win32com on demand. This
        # exposes type-specific members such as TextString and Length instead
        # of only the common IAcadEntity properties.
        import win32com.client as wc

        try:
            return wc.gencache.EnsureDispatch(entity)
        except Exception as exc:
            raise CadError(f"Property '{property_name}' is not exposed on {entity.EntityName}. Use its type-specific AutoCAD property name.") from exc

    def _layer_check(self, doc, name: str | None):
        if name is None:
            return
        check_layer(name)
        try:
            layer = doc.Layers.Item(name)
            if not layer.LayerOn:
                raise CadError(f"Layer '{name}' is off; turn it on in AutoCAD before drawing on it.")
            if layer.Freeze:
                raise CadError(f"Layer '{name}' is frozen; thaw it before drawing on it.")
            if layer.Lock:
                raise CadError(f"Layer '{name}' is locked; unlock it before drawing on it.")
        except CadError:
            raise
        except Exception as exc:
            raise CadError(f"Layer '{name}' does not exist. Call autocad_create_layer or use the current layer.") from exc

    def _assign(self, doc, obj, layer: str | None):
        self._layer_check(doc, layer)
        if layer is not None:
            # Load typed wrappers for AutoCAD's dynamic IAcadEntity interface.
            import win32com.client as wc

            typed = wc.gencache.EnsureDispatch(obj)
            typed.Layer = layer
            return typed
        return obj

    def _append(self, doc, collection, entity):
        try:
            if hasattr(collection, "AppendEntity"):
                collection.AppendEntity(entity)
        except Exception:
            try:
                entity.Delete()
            except Exception:
                pass
            raise
        import win32com.client as wc

        entity = wc.gencache.EnsureDispatch(entity)
        return {"handle": str(entity.Handle), "type": str(entity.EntityName), "layer": str(entity.Layer), "document": doc.Name}

    def _summary(self, entity, space: str = "model") -> dict:
        return {"handle": str(entity.Handle), "type": str(entity.EntityName), "layer": str(entity.Layer), "space": space}

    def _export_path(self, path: str, fmt: str, doc=None, *, overwrite: bool = False, dxf_version: str = "2018") -> Path:
        destination = Path(path)
        if not destination.is_absolute():
            raise CadError("Export path must be absolute. Pass a Windows path such as C:\\exports\\drawing." + fmt)
        if destination.suffix.lower() != "." + fmt:
            raise CadError(f"Export path must end in .{fmt}")
        destination = destination.resolve()
        if not destination.parent.is_dir():
            raise CadError("Export directory does not exist. Create it first; do not use a directory as the filename.")
        if not overwrite and destination.exists():
            raise CadError(f"Output '{destination}' already exists. Choose a new filename; exports never overwrite existing files.")
        if doc is not None and doc.FullName and destination == Path(doc.FullName).resolve() and doc.Saved:
            raise CadError("The output already contains the current saved drawing. Choose a different filename.")
        if fmt == "dxf":
            import win32com.client as wc

            c = wc.constants
            return destination, {c.ac2018_dxf: 65, c.ac2013_dxf: 61, c.ac2010_dxf: 49, c.ac2007_dxf: 37, c.ac2004_dxf: 29}[dxf_version]
        return destination

    @contextmanager
    def _com_error(self) -> Iterator[None]:
        import pywintypes

        try:
            yield
        except CadError:
            raise
        except pywintypes.com_error as exc:
            hint = "AutoCAD rejected the operation. Check locks, read-only mode, active command/modal dialog and drawing validity, then retry."
            if exc.args and isinstance(exc.args[2], tuple) and len(exc.args[2]) > 2:
                hint = str(exc.args[2][2]).strip() or hint
            raise CadError(f"AutoCAD COM error: {hint}") from exc

    def status(self, connect: bool, launch: bool) -> dict:
        exe = registry_path()
        candidate = Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Autodesk" / "AutoCAD 2026" / "acad.exe"
        installed = exe is not None and exe.is_file() and exe.name.lower() == "acad.exe" and "autocad 2026" in str(exe).lower()
        if not installed and candidate.is_file():
            exe, installed = candidate, True
        result = {"autocad_2026_executable": str(exe) if installed else None, "connected": False, "transport": "stdio"}
        if connect:
            if self._acad is None and installed and launch:
                result.update(self.start_if_needed())
            with self._com_error():
                def info():
                    acad = self._attach()
                    r = dict(connected=True, version=str(acad.Version), documents=int(acad.Documents.Count), owned_pid=self.owned_pid)
                    if acad.Documents.Count:
                        r["active_document"] = self._doc_info(self.doc())
                    return r
                result.update(self._run(info))
        return result

    def list_documents(self) -> dict:
        with self._com_error():
            def operation():
                import win32com.client as wc

                acad = self._attach()
                # Refresh a stable typed Documents collection; Document.Add
                # returns a transient COM wrapper on AutoCAD 2026.
                docs = wc.gencache.EnsureDispatch(acad.Documents)
                items = [self._doc_info(doc) for doc in obj_list(docs)]
                return {"items": items, "total_count": len(items)}
            return self._run(operation)

    def _open_drawing(self, path: str, read_only: bool = True) -> dict:
        requested = Path(path)
        if not requested.is_absolute() or requested.suffix.lower() not in (".dwg", ".dxf") or not requested.is_file():
            raise CadError("Supply an existing absolute .dwg or .dxf file. Keep input drawings and exported outputs in separate files.")
        with self._com_error():
            doc = self.doc(document)
            if not doc.Saved and doc.FullName and Path(doc.FullName).is_file():
                raise CadError("Current drawing has unsaved changes. Save it first, then open a new scratch drawing to avoid overlapping the automation session.")
            doc = self._attach().Documents.Open(str(requested), bool(read_only))
            return self._doc_info(doc)

    def _activate_drawing(self, document: str) -> dict:
        with self._com_error():
            doc = self.doc(document)
            doc.Activate()
            return self._doc_info(doc)

    def _close_drawing(self, document: str | None, save: bool) -> dict:
        with self._com_error():
            doc = self.doc(document)
            name = doc.Name
            if save:
                if doc.FullName and doc.Saved:
                    doc.Close(True)
                    return {"name": name, "saved": True}
                if doc.ReadOnly or not doc.FullName:
                    raise CadError("This drawing is read-only or unnamed. Use autocad_save_drawing to a new path before closing.")
                doc.Close(True)
                return {"name": name, "saved": True}
            # A freshly created drawing may have no persisted DWG path until
            # SaveAs. FullName can be empty; callers must handle that state.
            if not save and doc.ReadOnly:
                raise CadError("Cannot discard changes to a read-only drawing; close it with save=true instead.")
            doc.Close(bool(save))
            return {"name": name, "saved": False}

    def _save_drawing(self, document: str | None, path: str | None) -> dict:
        with self._com_error():
            doc = self.doc(document)
            if doc.ReadOnly:
                raise CadError("Drawing is read-only. Save it with autocad_export to a new DWG path instead.")
            if path is not None:
                dest = Path(path)
                if not dest.is_absolute() or dest.suffix.lower() != ".dwg":
                    raise CadError("Save path must be an absolute .dwg path.")
                dest = dest.resolve()
                if not dest.parent.is_dir():
                    raise CadError("The destination directory does not exist.")
                if dest.exists():
                    raise CadError("Save destination already exists. Choose a new path instead of overwriting a drawing.")
                doc.SaveAs(str(dest))
            else:
                if not doc.FullName:
                    raise CadError("This is a new unnamed drawing. Provide an absolute output path for the first save.")
                doc.Save()
            return self._doc_info(doc)

    def _list_layers(self, document: str | None, offset: int, limit: int) -> dict:
        with self._com_error():
            doc = self.doc(document)
            layers = obj_list(doc.Layers)
            page = layers[offset:offset + limit]
            return {"items": [{"name": layer.Name, "color": layer.color, "linetype": layer.Linetype, "lineweight": layer.Lineweight, "locked": bool(layer.Lock), "frozen": bool(layer.Freeze), "on": bool(layer.LayerOn)} for layer in page], "total_count": len(layers), "count": len(page), "offset": offset, "has_more": offset + len(page) < len(layers), "next_offset": offset + len(page) if offset + len(page) < len(layers) else None, "document": doc.Name}

    def _create_layer(self, document: str | None, name: str, color: int, linetype: str, lineweight: int) -> dict:
        check_layer(name)
        if lineweight not in {-3, -2, -1} and not 0 <= lineweight <= 211:
            raise CadError("Lineweight must be -3/-2/-1 or between 0 and 211 (hundredths of mm).")
        with self._com_error():
            doc = self.doc(document)
            try:
                doc.Layers.Item(name)
            except Exception:
                pass
            else:
                raise CadError(f"Layer '{name}' already exists. Use autocad_update_layer instead of creating it again.")
            if linetype.casefold() != "continuous":
                try:
                    doc.Linetypes.Item(linetype)
                except Exception as exc:
                    raise CadError(f"Linetype '{linetype}' is not loaded. Load it in AutoCAD or use Continuous.") from exc
            layer = doc.Layers.Add(name)
            try:
                layer.color, layer.Linetype, layer.Lineweight = color, linetype, lineweight
            except Exception:
                try:
                    layer.Delete()
                except Exception:
                    pass
                raise
            return {"name": layer.Name, "document": doc.Name}

    def _update_layer(self, document: str | None, name: str, color: int | None, linetype: str | None, lineweight: int | None, locked: bool | None, frozen: bool | None) -> dict:
        check_layer(name)
        if name.casefold() in {"0", "defpoints"}:
            raise CadError("Layer 0 and Defpoints cannot be changed through this tool.")
        if lineweight is not None and lineweight not in {-3, -2, -1} and not 0 <= lineweight <= 211:
            raise CadError("Lineweight must be -3/-2/-1 or between 0 and 211 (hundredths of mm).")
        changes = {k: v for k, v in {"color": color, "Linetype": linetype, "Lineweight": lineweight, "Lock": locked, "Freeze": frozen}.items() if v is not None}
        if not changes:
            raise CadError("Specify at least one layer property to update.")
        with self._com_error():
            doc = self.doc(document)
            layer = doc.Layers.Item(name)
            previous = {k: getattr(layer, k) for k in changes}
            try:
                if linetype is not None:
                    doc.Linetypes.Item(linetype)
                for key, value in changes.items():
                    setattr(layer, key, value)
            except Exception:
                for key, value in previous.items():
                    try:
                        setattr(layer, key, value)
                    except Exception:
                        pass
                raise
            return {"name": name, "document": doc.Name, "updated": list(changes)}

    def _list_entities(self, document: str | None, space: str, layer: str | None, entity_type: str | None, offset: int, limit: int) -> dict:
        with self._com_error():
            doc = self.doc(document)
            items = obj_list(self._space(doc, space))
            if layer is not None:
                items = [e for e in items if str(e.Layer).casefold() == layer.casefold()]
            if entity_type:
                items = [e for e in items if str(e.EntityName).casefold() == entity_type.casefold()]
            total = len(items)
            # Fetch only page data; do not serialize every object in large CAD files.
            page = items[offset:offset + limit]
            return {"items": [self._summary(e, space) for e in page], "total_count": total, "count": len(page), "offset": offset, "has_more": offset + len(page) < total, "next_offset": offset + len(page) if offset + len(page) < total else None, "document": doc.Name}

    def _get_entity(self, document: str | None, handle: str) -> dict:
        with self._com_error():
            doc = self.doc(document)
            entity = self._entity(doc, handle)
            data = self._summary(entity)
            entity_type = data["type"]
            if entity_type == "AcDbLine":
                data.update(start=point_dict(entity.StartPoint), end=point_dict(entity.EndPoint), length=finite(entity.Length), angle=finite(entity.Angle) * 180 / math.pi)
            elif entity_type == "AcDbPolyline":
                coords = entity.Coordinates
                if callable(coords):
                    coords = coords()
                elevation = finite(getattr(entity, "Elevation", 0.0))
                points = [(finite(coords[i]), finite(coords[i + 1]), elevation) for i in range(0, len(coords) - 1, 2)]
                data.update(closed=bool(entity.Closed), points=[point_dict(p) for p in points], length=finite(entity.Length))
            elif entity_type == "AcDbCircle":
                data.update(center=point_dict(entity.Center), radius=finite(entity.Radius), area=finite(entity.Area))
            elif entity_type == "AcDbArc":
                data.update(center=point_dict(entity.Center), radius=finite(entity.Radius), start_angle=finite(entity.StartAngle) * 180 / math.pi, end_angle=finite(entity.EndAngle) * 180 / math.pi, length=finite(entity.ArcLength))
            elif entity_type in ("AcDbText", "AcDbMText"):
                data.update(text=str(entity.TextString), position=point_dict(entity.InsertionPoint))
                if entity_type == "AcDbText":
                    data.update(height=finite(entity.Height), rotation=finite(entity.Rotation) * 180 / math.pi)
            elif entity_type.endswith("Dimension"):
                data.update(measurement=finite(getattr(entity, "Measurement", 0.0)), text=str(getattr(entity, "TextOverride", "")))
            else:
                try:
                    minp, maxp = entity.GetBoundingBox()
                    data.update(bounds_min=point_dict(minp), bounds_max=point_dict(maxp))
                except Exception:
                    data["bounds_available"] = False
            return data

    def _update_entities(self, document: str | None, updates: list[EntityProperty]) -> dict:
        # Validate the full batch before changing any entity.
        for update in updates:
            if not HANDLE_RE.fullmatch(update.handle) or not PROPERTY_RE.fullmatch(update.property):
                raise CadError("Each update requires a hex handle and a valid property name.")
            if update.property.casefold() in UNSUPPORTED_PROPERTIES:
                raise CadError(f"Property '{update.property}' is read-only or not exposed. Use geometry and layer tools instead.")
        with self._com_error():
            doc = self.doc(document)
            resolved = []
            for update in updates:
                entity = self._entity(doc, update.handle)
                candidates = [update.property]
                if update.property == "Color":
                    candidates = ["color", "Color"]
                for name in candidates:
                    if hasattr(entity, name):
                        resolved.append((entity, name, getattr(entity, name), update.value))
                        break
                else:
                    typed = self._typed_entity(entity, update.property)
                    for name in candidates:
                        if hasattr(typed, name):
                            value = getattr(typed, name)
                            resolved.append((typed, name, value, update.value))
                            break
                    else:
                        raise CadError(f"Property '{update.property}' is not exposed on {entity.EntityName}.")
            for entity, prop, value, new_value in resolved:
                if prop.casefold() == "layer":
                    self._layer_check(doc, str(new_value))
                setattr(entity, prop, new_value)
            return {"updated": [{"handle": update.handle, "property": update.property} for update in updates], "document": doc.Name}

    def _add_line(self, document: str | None, start: Point, end: Point, layer: str | None = None) -> dict:
        with self._com_error():
            doc = self.doc(document)
            self._layer_check(doc, layer)
            space = self._space(doc)
            entity = space.AddLine(com_point(point_tuple(start)), com_point(point_tuple(end)))
            entity = self._assign(doc, entity, layer)
            return self._append(doc, space, entity)

    def _add_polyline(self, document: str | None, points: list[Point], closed: bool, layer: str | None) -> dict:
        if len(points) == 2 and points[0] == points[1]:
            raise CadError("A two-point polyline needs distinct vertices.")
        with self._com_error():
            doc = self.doc(document)
            self._layer_check(doc, layer)
            space = self._space(doc)
            entity = space.AddLightWeightPolyline(com_doubles([n for p in points for n in (p.x, p.y)]))
            try:
                if any(p.z != 0 for p in points):
                    entity.Elevation = points[0].z
                entity.Closed = closed
                entity = self._assign(doc, entity, layer)
            except Exception:
                entity.Delete()
                raise
            return self._append(doc, space, entity)

    def _add_circle(self, document: str | None, center: Point, radius: float, layer: str | None = None) -> dict:
        with self._com_error():
            doc = self.doc(document)
            self._layer_check(doc, layer)
            space = self._space(doc)
            entity = space.AddCircle(com_point(point_tuple(center)), float(radius))
            entity = self._assign(doc, entity, layer)
            return self._append(doc, space, entity)

    def _add_arc(self, document: str | None, center: Point, radius: float, start: float, end: float, layer: str | None = None) -> dict:
        if math.isclose((end - start) % 360, 0.0, abs_tol=1e-9):
            raise CadError("Arc start and end angles must differ.")
        with self._com_error():
            doc = self.doc(document)
            self._layer_check(doc, layer)
            space = self._space(doc)
            entity = space.AddArc(com_point(point_tuple(center)), float(radius), math.radians(start), math.radians(end))
            entity = self._assign(doc, entity, layer)
            return self._append(doc, space, entity)

    def _add_text(self, document: str | None, text: str, position: Point, height: float, rotation: float, layer: str | None = None) -> dict:
        if "\x00" in text:
            raise CadError("Text must not contain a NUL character.")
        with self._com_error():
            doc = self.doc(document)
            self._layer_check(doc, layer)
            space = self._space(doc)
            entity = space.AddText(text, com_point(point_tuple(position)), float(height))
            try:
                entity.Rotation = math.radians(rotation)
                entity = self._assign(doc, entity, layer)
            except Exception:
                entity.Delete()
                raise
            return self._append(doc, space, entity)

    def _add_dimension(self, document: str | None, first: Point, second: Point, location: Point, horizontal: bool) -> dict:
        if first == second:
            raise CadError("Dimension definition points must differ.")
        with self._com_error():
            doc = self.doc(document)
            space = self._space(doc)
            points = [com_point(point_tuple(p)) for p in (first, second, location)]
            if horizontal:
                entity = space.AddDimRotated(*points, 0.0)
            else:
                entity = space.AddDimAligned(*points)
            return self._append(doc, space, entity)

    def _transform(self, document: str | None, handles: list[str], operation: str, displacement: Vec | None, base: Point | None, angle: float | None, factor: float | None, axis: Vec | None, erase_source: bool) -> dict:
        with self._com_error():
            doc = self.doc(document)
            entities = self._entities(doc, handles)
            for entity in entities:
                if entity.Layer.casefold() in {"0", "defpoints"} and operation in ("move", "rotate", "scale"):
                    raise CadError(f"Cannot transform {entity.EntityName} on layer {entity.Layer}. Use geometry-specific tools or a user-editable layer.")
            if operation in ("copy", "mirror"):
                output = [self._append(doc, self._space(doc), entity.Copy()) for entity in entities]
                # Transform ONLY the new copies; originals stay untouched.
                clones = self._entities(doc, [item["handle"] for item in output])
                if operation == "copy":
                    for clone in clones:
                        clone.Move(com_point(vec_tuple(displacement)))
                else:
                    # Mirror in the WCS XY plane about the line through base
                    # in the relative axis direction (cross product with Z).
                    normal = (axis.y, -axis.x, 0.0)
                    for clone in clones:
                        clone.Mirror3D(com_point(point_tuple(base)), com_point(normal))
                if erase_source:
                    for entity in entities:
                        entity.Delete()
                return {"operation": operation, "handles": [item["handle"] for item in output], "count": len(output), "erased_source": erase_source, "document": doc.Name}
            for entity in entities:
                if operation == "move":
                    entity.Move(com_point(vec_tuple(displacement)))
                elif operation == "rotate":
                    entity.Rotate(com_point(point_tuple(base)), math.radians(angle))
                elif operation == "scale":
                    entity.ScaleEntity(com_point(point_tuple(base)), float(factor))
            return {"operation": operation, "handles": [str(e.Handle) for e in entities], "count": len(entities), "erased_source": False, "document": doc.Name}

    def _delete(self, document: str | None, handles: list[str], confirm: bool) -> tuple[Status, dict]:
        with self._com_error():
            doc = self.doc(document)
            if doc.ReadOnly:
                raise CadError("Drawing is read-only. Save a copy with autocad_export before deleting entities.")
            if doc.Saved:
                raise CadError("Save the current drawing before deleting entities. The server will not discard unsaved work.")
            entities = self._entities(doc, handles)
            if not confirm:
                return Status.DRY_RUN, {"handles": [str(e.Handle) for e in entities], "count": len(entities), "document": doc.Name}
            removed, failed = [], []
            for entity in entities:
                try:
                    h = str(entity.Handle)
                    entity.Delete()
                    removed.append(h)
                except Exception as exc:
                    failed.append({"handle": h, "error": str(exc)})
            return (Status.PARTIAL if failed else Status.OK), {"deleted": removed, "failed": failed, "document": doc.Name}

    def _export(self, document: str | None, fmt: str, path: str, model: bool, raster_size: str, dxf_version: str, plot_style: str) -> dict:
        with self._com_error():
            doc = self.doc(document)
            if fmt == "dwg" and doc.ReadOnly:
                raise CadError("Source is read-only; use autocad_export with format=dwg to save a new DWG copy.")
            if fmt == "svg":
                raise CadError("SVG export is not available through native COM plotting. Export PDF or PNG, or convert the PDF separately.")
            if fmt in ("pdf", "png") and doc.ReadOnly:
                raise CadError("Plotting requires a writable document. Open a separate copy to plot read-only input drawings.")
            dest = self._export_path(path, fmt, doc, dxf_version=dxf_version)
            if fmt in ("dwg", "dxf"):
                target, version = dest if fmt == "dxf" else (dest, None)
                if fmt == "dwg":
                    doc.SaveAs(str(target))
                else:
                    doc.SaveAs(str(target), version)
                return {"path": str(target), "format": fmt, "bytes": target.stat().st_size, "document": doc.Name}
            ac = self._attach()
            layout = doc.ModelSpace if model else doc.ActiveLayout
            cfg = doc.PlotConfiguration if model else doc.PlotConfiguration
            # Explicitly configure a local plot device and plot style; do not
            # silently choose an unavailable printer or alter saved page setup.
            cfg.ConfigName = "DWG To PDF.pc3" if fmt == "pdf" else "PublishToWeb PNG.pc3"
            cfg.CanonicalMediaName = "ISO_full_bleed_A3_(297.00_x_420.00_MM)" if fmt == "pdf" else raster_size
            if fmt == "png":
                cfg.CanonicalMediaName = raster_size
            if fmt == "pdf":
                cfg.UseStandardScale = True
                cfg.StandardScale = 16
            cfg.PlotWithPlotStyles = True
            cfg.StyleSheet = plot_style
            cfg.PlotWithLineweights = True
            cfg.CenterPlot = True
            layout.RefreshPlotDeviceInfo()
            doc.Plot.PlotToFile(str(dest), cfg.ConfigName)
            return {"path": str(dest), "format": fmt, "bytes": dest.stat().st_size, "document": doc.Name}


    def open_drawing(self, *args):
        return self._run(lambda: self._open_drawing(*args))

    def activate_drawing(self, *args):
        return self._run(lambda: self._activate_drawing(*args))

    def close_drawing(self, *args):
        return self._run(lambda: self._close_drawing(*args))

    def save_drawing(self, *args):
        return self._run(lambda: self._save_drawing(*args))

    def list_layers(self, *args):
        return self._run(lambda: self._list_layers(*args))

    def create_layer(self, *args):
        return self._run(lambda: self._create_layer(*args))

    def update_layer(self, *args):
        return self._run(lambda: self._update_layer(*args))

    def list_entities(self, *args):
        return self._run(lambda: self._list_entities(*args))

    def get_entity(self, *args):
        return self._run(lambda: self._get_entity(*args))

    def update_entities(self, *args):
        return self._run(lambda: self._update_entities(*args))

    def add_line(self, *args):
        return self._run(lambda: self._add_line(*args))

    def add_polyline(self, *args):
        return self._run(lambda: self._add_polyline(*args))

    def add_circle(self, *args):
        return self._run(lambda: self._add_circle(*args))

    def add_arc(self, *args):
        return self._run(lambda: self._add_arc(*args))

    def add_text(self, *args):
        return self._run(lambda: self._add_text(*args))

    def add_dimension(self, *args):
        return self._run(lambda: self._add_dimension(*args))

    def transform(self, *args):
        return self._run(lambda: self._transform(*args))

    def delete(self, *args):
        return self._run(lambda: self._delete(*args))

    def export(self, *args):
        return self._run(lambda: self._export(*args))

    def _run(self, fn, *args):
        if threading.current_thread() is self._worker:
            return fn(*args)
        import queue

        result: dict = {}
        event = threading.Event()
        self._work.put((fn, args, result, event))
        event.wait()
        if "error" in result:
            raise result["error"]
        return result.get("value")

    def _raw_query(self, document: str | None, expression: str) -> str:
        # Deliberately NOT an arbitrary AutoLISP evaluator: AutoCAD's native
        # COM tools cover all mutations. Only query forms are accepted.
        if "\n" in expression or "\r" in expression or not expression.startswith("(") or not expression.endswith(")"):
            raise CadError("Provide one parenthesized read-only query expression, e.g. (getvar \"DWGNAME\").")
        stripped = expression[1:-1].strip()
        if stripped.startswith("getvar "):
            variable = stripped[7:].strip().strip('"').upper()
            if not re.fullmatch(r"[A-Z][A-Z0-9_]{0,40}", variable):
                raise CadError("Provide one AutoCAD system variable name, e.g. (getvar \"INSUNITS\").")
            if variable in {"FILEDIA", "CMDDIA", "SECURELOAD", "TRUSTEDPATHS", "ACADPREFIX", "ACADVER"}:
                raise CadError("This variable is outside the read-only query allowlist.")
            with self._com_error():
                return str(self.doc(document).GetVariable(variable))
        raise CadError("Raw queries support only (getvar \"VARIABLE\"). Use entity/geometry/layer tools for drawing data.")
    def raw_query(self, document: str | None, expression: str) -> str:
        return self._run(lambda: self._raw_query(document, expression))
