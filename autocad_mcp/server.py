"""AutoCAD 2026 FastMCP server: local desktop automation through COM."""
from __future__ import annotations

import json
import logging
import sys
from collections.abc import Callable

from mcp.server.fastmcp import FastMCP
from mcp.types import CallToolResult, TextContent, ToolAnnotations

from .cad import CadError, CadSession
from .models import (
    ActivateInput, ArcInput, CircleInput, CloseInput, DeleteInput, DimensionInput,
    EmptyInput, EntityListInput, EntityPropertiesInput, EntityQuery,
    ExportInput, HealthInput, LayerCreateInput, LayerListInput,
    LayerUpdateInput, LineInput, OpenInput, PolylineInput, RawQueryInput, Result, SaveInput,
    StartInput, Status, TextInput, TransformInput,
)

logging.basicConfig(stream=sys.stderr, level=logging.WARNING, format="%(levelname)s %(name)s: %(message)s")
log = logging.getLogger("autocad_mcp")

INSTRUCTIONS = (
    "Use autocad_status to inspect connectivity; connect=true, launch=true starts AutoCAD 2026 when needed. "
    "Omit document to target the active drawing; use full paths or exact names to address other open drawings. "
    "Entity handles are per-document hex identifiers. All coordinates are WCS model units; angles are counterclockwise degrees. "
    "Inspect layers before drawing on them. File writes never overwrite outputs. "
    "Save or export edits deliberately, and ask the user before destructive operations. "
    "SVG and raw AutoLISP evaluation are intentionally unsupported."
)
session = CadSession()
mcp = FastMCP("autocad_mcp", instructions=INSTRUCTIONS)


def register_tools(server: FastMCP, cad: CadSession) -> None:
    """Register tools on the provided instance. Split out so transport tests need no CAD."""

    def invoke(operation: Callable[[], object], *, success: str = "Operation completed.") -> CallToolResult:
        try:
            data = operation()
            if isinstance(data, tuple):
                status, details = data
                return Result(status=status, data=details)
            return Result(status=Status.OK, data={"result": data}, message=success)
        except CadError as exc:
            return Result(status=Status.ERROR, message=str(exc))
        except Exception:
            # Do not leak COM internals, absolute user paths, or exception payloads
            # over the model-facing interface; retain diagnostics in stderr.
            log.exception("Unexpected AutoCAD MCP operation failure")
            return Result(status=Status.ERROR, message="Unexpected AutoCAD operation failure. Check AutoCAD responsiveness and whether the input document/entity is valid.")

    def call(operation: Callable[[], object], *, success: str = "Operation completed.") -> CallToolResult:
        # FastMCP 1.x invokes synchronous tools in a worker thread. COM objects
        # must stay on one apartment thread: never create them on the event
        # loop or across an await; all CAD access is local to the worker.
        result = invoke(operation, success=success)
        return CallToolResult(
            content=[TextContent(type="text", text=result.model_dump_json())],
            structuredContent=result.model_dump(mode="json"),
            isError=result.status == Status.ERROR,
        )

    def tool(name: str, *, read: bool = False, destructive: bool = False, idempotent: bool = False, title: str | None = None):
        from typing import Annotated
        from pydantic import BaseModel, WithJsonSchema

        class OutputSchema(BaseModel):
            status: Status
            data: dict
            message: str | None = None

        def decorate(fn):
            # Preserve FastMCP's argument validation and schema derivation, while
            # giving the schema generator a concrete Pydantic output annotation.
            # The call still returns a CallToolResult with isError on failure.
            fn.__annotations__["return"] = Annotated[OutputSchema, WithJsonSchema(OutputSchema.model_json_schema())]
            return server.tool(
                name=name, title=title, annotations=ToolAnnotations(
                    title=title or name, readOnlyHint=read,
                    destructiveHint=destructive, idempotentHint=idempotent, openWorldHint=False,
                ),
            )(fn)
        return decorate

    @tool("autocad_status", read=True, idempotent=True, title="Inspect AutoCAD 2026 connectivity")
    def status(params: HealthInput) -> CallToolResult:
        """Check the registered AutoCAD 2026 executable. Set connect=true to attach to an open drawing; launch=true starts AutoCAD only when it is not running. launch=false only checks an existing instance. This tool does not edit or save drawing data."""
        return call(lambda: cad.status(params.connect, params.launch))

    @tool("autocad_start", idempotent=True, title="Launch or show AutoCAD 2026")
    def start(params: StartInput = StartInput()) -> CallToolResult:
        """Attach to a running AutoCAD 2026, or start it when not running. visible controls a newly launched window; does not close, hide, or quit existing instances."""
        def operation():
            launched = cad.start_if_needed(params.visible)
            return {"pid": launched["pid"], "launched": launched["launched"], "visible": params.visible if launched["launched"] else None}
        return call(operation)

    @tool("autocad_list_drawings", read=True, idempotent=True, title="List open drawings")
    def list_drawings(params: EmptyInput = EmptyInput()) -> CallToolResult:
        """List the names, paths, unit codes and saved status of drawings open in AutoCAD 2026. Call after connecting to choose a document."""
        return call(cad.list_documents)

    @tool("autocad_open_drawing", title="Open a DWG or DXF drawing")
    def open_drawing(params: OpenInput) -> CallToolResult:
        """Open an existing absolute .dwg/.dxf path in AutoCAD 2026. Defaults to read-only and does not save or replace other drawings. Set read_only=false only if editing this drawing is intended."""
        return call(lambda: cad.open_drawing(params.path, params.read_only))

    @tool("autocad_activate_drawing", title="Activate an open drawing")
    def activate_drawing(params: ActivateInput) -> CallToolResult:
        """Make a drawing active by its exact open name or absolute path. Use before running AutoCAD commands that depend on the active document."""
        return call(lambda: cad.activate_drawing(params.document))

    @tool("autocad_close_drawing", destructive=True, title="Close an open drawing")
    def close_drawing(params: CloseInput) -> CallToolResult:
        """Close a specified open drawing. save=true saves dirty writable named drawings; save=false DISCARDS unsaved changes. Obtain user confirmation before closing dirty drawings with save=false."""
        return call(lambda: cad.close_drawing(params.document, params.save))

    @tool("autocad_save_drawing", title="Save the drawing")
    def save_drawing(params: SaveInput) -> CallToolResult:
        """Save an existing named drawing in place, or write an unnamed/new destination using an absolute .dwg path. Never overwrites an existing output. Cannot save read-only drawings; export a separate DWG instead."""
        return call(lambda: cad.save_drawing(params.document, params.path))

    @tool("autocad_list_layers", read=True, idempotent=True, title="Inspect drawing layers")
    def list_layers(params: LayerListInput) -> CallToolResult:
        """List paginated AutoCAD layers with color, linetype, lineweight, lock, frozen and on states. Use limit/offset for large layer tables."""
        return call(lambda: cad.list_layers(params.document, params.offset, params.limit))

    @tool("autocad_create_layer", title="Create a drawing layer")
    def create_layer(params: LayerCreateInput) -> CallToolResult:
        """Create a named layer on one drawing. Color is ACI 1-255, linetype must already be loaded, and lineweight is hundredths of mm (default -3). Does not replace an existing layer."""
        return call(lambda: cad.create_layer(params.document, params.name, params.color, params.linetype, params.lineweight))

    @tool("autocad_update_layer", title="Update drawing layer properties")
    def update_layer(params: LayerUpdateInput) -> CallToolResult:
        """Change a layer's color, linetype, lineweight, locked or frozen state. Requires at least one change; layer 0 and Defpoints cannot be modified with this tool."""
        return call(lambda: cad.update_layer(params.document, params.name, params.color, params.linetype, params.lineweight, params.locked, params.frozen))

    @tool("autocad_list_entities", read=True, idempotent=True, title="List entities with pagination")
    def list_entities(params: EntityListInput) -> CallToolResult:
        """List handles, classes, layers and spaces in model or paper space. Optionally filter by exact layer or entity class (LINE, CIRCLE, LWPOLYLINE, TEXT, etc.). Paginate with offset/limit; use autocad_get_entity for detailed geometry."""
        return call(lambda: cad.list_entities(params.document, params.space, params.layer, params.type, params.offset, params.limit))

    @tool("autocad_get_entity", read=True, idempotent=True, title="Inspect geometry by handle")
    def get_entity(params: EntityQuery) -> CallToolResult:
        """Read a drawing entity by its hex handle: line endpoints/length, polyline vertices/closure, circle/arc geometry, text and dimension values, or a bounding box for other entities."""
        return call(lambda: cad.get_entity(params.document, params.handle))

    @tool("autocad_update_entities", title="Update entity properties")
    def update_entities(params: EntityPropertiesInput) -> CallToolResult:
        """Apply validated property/value pairs to entities by handle, e.g. Layer or Color. Validates the whole batch before updating. Cannot change handle/identity properties or geometry; use dedicated geometry or transform tools."""
        return call(lambda: cad.update_entities(params.document, params.updates))

    @tool("autocad_add_line", title="Draw a line")
    def add_line(params: LineInput) -> CallToolResult:
        """Append one LINE to model space from start to end (WCS XYZ coordinates). Optionally assign an existing unlocked, on, thawed layer. Returns the new handle."""
        return call(lambda: cad.add_line(params.document, params.start, params.end, params.layer))

    @tool("autocad_add_polyline", title="Draw a lightweight polyline")
    def add_polyline(params: PolylineInput) -> CallToolResult:
        """Append one LWPOLYLINE in model space using 2D WCS XY vertices. The elevation is the first vertex's Z (all vertices share it). Set closed=true to join the ends. Optional layer."""
        return call(lambda: cad.add_polyline(params.document, params.points, params.closed, params.layer))

    @tool("autocad_add_circle", title="Draw a circle")
    def add_circle(params: CircleInput) -> CallToolResult:
        """Append a CIRCLE to model space with center in WCS and a positive radius in drawing units. Optional existing layer."""
        return call(lambda: cad.add_circle(params.document, params.center, params.radius, params.layer))

    @tool("autocad_add_arc", title="Draw an arc")
    def add_arc(params: ArcInput) -> CallToolResult:
        """Append a counterclockwise ARC in model space. Start/end angles are in degrees relative to +X; end wraps through 360 if needed. Optional layer."""
        return call(lambda: cad.add_arc(params.document, params.center, params.radius, params.start_angle, params.end_angle, params.layer))

    @tool("autocad_add_text", title="Place single-line text")
    def add_text(params: TextInput) -> CallToolResult:
        """Append single-line TEXT to model space at WCS insertion position with drawing-unit height and counterclockwise rotation in degrees. Set an appropriate AutoCAD text style/font for CJK; optional layer."""
        return call(lambda: cad.add_text(params.document, params.text, params.position, params.height, params.rotation, params.layer))

    @tool("autocad_add_dimension", title="Add a linear dimension")
    def add_dimension(params: DimensionInput) -> CallToolResult:
        """Create a true associative-style drawing dimension (AcDbDimension object) between two model-space definition points. location positions the dimension line; horizontal=true selects rotated horizontal instead of aligned. Check dimension style scale for the drawing."""
        return call(lambda: cad.add_dimension(params.document, params.first, params.second, params.location, params.horizontal))

    @tool("autocad_transform_entities", title="Move, copy, rotate, scale or mirror")
    def transform_entities(params: TransformInput) -> CallToolResult:
        """Transform existing model entities. move/copy need displacement; rotate needs base+angle (degrees); scale needs base+positive factor; mirror needs base plus relative axis vector. Copy/mirror return new handles and can optionally erase sources only after cloning. Does not move dimensions or edit external references."""
        return call(lambda: cad.transform(params.document, params.handles, params.operation, params.displacement, params.base, params.angle, params.factor, params.axis, params.erase_source))

    @tool("autocad_delete_entities", destructive=True, title="Delete selected entities")
    def delete_entities(params: DeleteInput) -> CallToolResult:
        """Irreversibly delete entities by handle. Requires a saved, writable drawing. confirm=false returns a dry run; confirm=true performs deletion. If any item fails, returns partial status with per-handle results. Obtain user confirmation first."""
        return call(lambda: cad.delete(params.document, params.handles, params.confirm))

    @tool("autocad_export", title="Export DWG, DXF, PDF or PNG")
    def export_drawing(params: ExportInput) -> CallToolResult:
        """Export to a NEW absolute path: dwg, dxf (2018/2013/2010/2007/2004), pdf or png. PDF uses A3 and a local AutoCAD PDF device; PNG uses raster_size with PublishToWeb PNG. Never overwrites existing files. DWG/DXF export saves a file copy; PDF/PNG require a writable drawing and may change page setup. SVG is not supported."""
        return call(lambda: cad.export(params.document, params.format, params.path, params.model, params.raster_size, params.dxf_version, params.plot_style))

    @tool("autocad_get_variable", read=True, idempotent=True, title="Read an AutoCAD system variable")
    def get_variable(params: RawQueryInput) -> CallToolResult:
        """Read one whitelisted AutoCAD variable via a single read-only query, for example (getvar "INSUNITS") or (getvar "DIMSCALE"). Only the parenthesized getvar form is accepted; arbitrary AutoLISP code is NOT executed."""
        return call(lambda: {"value": cad.raw_query(params.document, params.expression)})


register_tools(mcp, session)


def main() -> None:
    # FastMCP STDIO owns stdout. Keep all diagnostics off the protocol stream.
    try:
        mcp.run(transport="stdio")
    finally:
        session.close_owned()


if __name__ == "__main__":
    main()
