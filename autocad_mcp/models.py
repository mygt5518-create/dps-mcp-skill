"""Validated inputs, geometry serialization, and bounded results for AutoCAD MCP."""
from __future__ import annotations

import math
from enum import Enum
from typing import Annotated, Literal

from pydantic import BaseModel, ConfigDict, Field, model_validator

Number = Annotated[float, Field(allow_inf_nan=False, ge=-1e9, le=1e9)]
Positive = Annotated[float, Field(allow_inf_nan=False, gt=0, le=1e9)]
Degree = Annotated[float, Field(allow_inf_nan=False, ge=-360, le=360)]
Byte = Annotated[int, Field(ge=0, le=255)]


class StrictModel(BaseModel):
    model_config = ConfigDict(extra="forbid", validate_assignment=True)


class Point(StrictModel):
    x: Number
    y: Number
    z: Number = 0.0


class Vec(StrictModel):
    x: Number = 0.0
    y: Number = 0.0
    z: Number = 0.0


class Limits(StrictModel):
    limit: int = Field(default=100, ge=1, le=500, description="Maximum number of items to return")
    offset: int = Field(default=0, ge=0, description="Zero-based offset for the next page")


class DocumentId(StrictModel):
    document: str | None = Field(default=None, min_length=1, max_length=512, description="Open drawing name or full path; omit for the active document")


class EmptyInput(StrictModel):
    pass


class HealthInput(StrictModel):
    connect: bool = Field(default=False, description="Attach to an open instance or launch AutoCAD if none is open. Never changes drawing data.")
    launch: bool = Field(default=True, description="When connect=True, allow starting AutoCAD 2026 if not running")


class StartInput(StrictModel):
    visible: bool = Field(default=True, description="Show the AutoCAD window when a new instance is launched")


class OpenInput(StrictModel):
    path: str = Field(min_length=1, max_length=4096, description="Absolute Windows path to an existing .dwg/.dxf drawing; does not save or replace the current drawing")
    read_only: bool = Field(default=True, description="Open read-only; set False only when you intend to edit and save")


class ActivateInput(StrictModel):
    document: str = Field(min_length=1, max_length=512, description="Open drawing name or full path")


class CloseInput(StrictModel):
    document: str | None = Field(default=None, min_length=1, max_length=512, description="Drawing to close; omit for the active drawing")
    save: bool = Field(default=False, description="Save changes before closing. Unsaved changes are discarded when False; use save=False only with user approval if dirty")


class SaveInput(StrictModel):
    document: str | None = Field(default=None, min_length=1, max_length=512, description="Open drawing to save; omit for active")
    path: str | None = Field(default=None, min_length=1, max_length=4096, description="New absolute output path; must differ from an existing drawing or belong to this document")


class LayerListInput(Limits):
    document: str | None = None


class LayerInput(StrictModel):
    name: str = Field(min_length=1, max_length=255, description="Layer name, no AutoCAD wildcard characters")
    document: str | None = None


class LayerCreateInput(LayerInput):
    color: Byte = Field(default=7, description="AutoCAD ACI color index, 1-255")
    linetype: str = Field(default="Continuous", min_length=1, max_length=255, description="Already loaded linetype name")
    lineweight: int = Field(default=-3, description="Lineweight in hundredths of mm; -3 uses the default")


class LayerUpdateInput(LayerInput):
    color: Byte | None = None
    linetype: str | None = Field(default=None, min_length=1, max_length=255)
    lineweight: int | None = None
    locked: bool | None = None
    frozen: bool | None = None


class EntityListInput(Limits):
    document: str | None = None
    space: Literal["model", "paper"] = "model"
    layer: str | None = Field(default=None, min_length=1, max_length=255, description="Exact layer name filter")
    type: str | None = Field(default=None, min_length=1, max_length=64, pattern=r"^[A-Za-z_][A-Za-z0-9_]*$", description="Exact AutoCAD entity class, e.g. LINE")


class EntityQuery(StrictModel):
    document: str | None = None
    handle: str = Field(min_length=1, max_length=32, pattern=r"^[A-Fa-f0-9]+$", description="Hex handle returned by an AutoCAD MCP tool")


class EntitySelection(DocumentId):
    handles: list[str] = Field(min_length=1, max_length=200, description="AutoCAD hex handles; duplicates ignored")


class EntityProperty(StrictModel):
    handle: str = Field(min_length=1, max_length=32, pattern=r"^[A-Fa-f0-9]+$")
    property: str = Field(min_length=1, max_length=64, pattern=r"^[A-Za-z][A-Za-z0-9_]*$", description="Property on the entity or its type-specific interface")
    value: int | float | str | bool


class EntityPropertiesInput(DocumentId):
    updates: list[EntityProperty] = Field(min_length=1, max_length=200)


class LineInput(DocumentId):
    start: Point
    end: Point

    @model_validator(mode="after")
    def not_degenerate(self) -> "LineInput":
        if self.start == self.end:
            raise ValueError("Line start and end must differ")
        return self


class PolylineInput(DocumentId):
    points: list[Point] = Field(min_length=2, max_length=10000)
    closed: bool = False
    layer: str | None = Field(default=None, max_length=255)


class CircleInput(DocumentId):
    center: Point
    radius: Positive
    layer: str | None = Field(default=None, max_length=255)


class ArcInput(DocumentId):
    center: Point
    radius: Positive
    start_angle: Degree = Field(description="Counterclockwise start angle in degrees")
    end_angle: Degree = Field(description="Counterclockwise end angle in degrees; wraps at 360")
    layer: str | None = Field(default=None, max_length=255)


class TextInput(DocumentId):
    text: str = Field(min_length=1, max_length=4000)
    position: Point
    height: Positive = Field(default=2.5, description="Text height in drawing units")
    rotation: Degree = Field(default=0, description="Counterclockwise rotation in degrees")
    layer: str | None = Field(default=None, max_length=255)


class DimensionInput(DocumentId):
    first: Point
    second: Point
    location: Point = Field(description="Text location; align the dimension line with its first/second extension lines")
    horizontal: bool = Field(default=False, description="Use horizontal linear dimension rather than aligned dimension")


class TransformInput(EntitySelection):
    operation: Literal["move", "copy", "rotate", "scale", "mirror"]
    displacement: Vec | None = Field(default=None, description="Delta XYZ for move/copy")
    base: Point | None = Field(default=None, description="Base point for move/copy/rotate/scale/mirror")
    angle: Degree | None = Field(default=None, description="Counterclockwise rotation in degrees")
    factor: Positive | None = Field(default=None, description="Uniform scale factor")
    axis: Vec | None = Field(default=None, description="Second mirror point relative to base; nonzero vector")
    erase_source: bool = Field(default=False, description="For copy/mirror only: erase the source entities after successful cloning")

    @model_validator(mode="after")
    def operation_parameters(self) -> "TransformInput":
        if self.operation in ("move", "copy"):
            if self.displacement is None or not any((self.displacement.x, self.displacement.y, self.displacement.z)):
                raise ValueError("move/copy requires a nonzero displacement")
        if self.operation in ("rotate", "scale", "mirror") and self.base is None:
            raise ValueError(f"{self.operation} requires a base point")
        if self.operation == "rotate" and self.angle is None:
            raise ValueError("rotate requires an angle")
        if self.operation == "scale" and self.factor is None:
            raise ValueError("scale requires a positive factor")
        if self.operation == "mirror" and (self.axis is None or not any((self.axis.x, self.axis.y, self.axis.z))):
            raise ValueError("mirror requires a nonzero relative axis vector")
        if self.erase_source and self.operation not in ("copy", "mirror"):
            raise ValueError("erase_source only applies to copy or mirror")
        return self


class DeleteInput(EntitySelection):
    confirm: bool = Field(default=False, description="Explicit confirmation of irreversible drawing deletion; false returns a dry run")


class ExportInput(DocumentId):
    format: Literal["dwg", "dxf", "pdf", "png", "svg"]
    path: str = Field(min_length=1, max_length=4096, description="Absolute destination path with the matching extension; existing files are never overwritten")
    model: bool = Field(default=True, description="Plot the current model layout; otherwise plot the active paper layout")
    raster_size: Literal["1920x1080", "2560x1440", "3840x2160", "800x600"] = Field(default="1920x1080", description="Pixel dimensions for PNG export only")
    dxf_version: Literal["2018", "2013", "2010", "2007", "2004"] = Field(default="2018", description="DXF release for DXF export only")
    plot_style: Literal["acad.ctb", "monochrome.ctb"] = Field(default="acad.ctb", description="Color or monochrome CTB plot style for PDF/PNG")


class RawQueryInput(DocumentId):
    expression: str = Field(min_length=1, max_length=2000, description="Restricted LISP expression supporting (getvar)/(princ), readonly drawing access, and bounded lists")


class Status(Enum):
    OK = "ok"
    DRY_RUN = "dry_run"
    PARTIAL = "partial"
    ERROR = "error"


class Result(StrictModel):
    status: Status
    data: dict = Field(default_factory=dict)
    message: str | None = None


class PointList(StrictModel):
    points: list[Point]


class EntitySummary(StrictModel):
    handle: str
    type: str
    layer: str
    space: str


class Page(StrictModel):
    items: list[dict]
    total_count: int
    count: int
    offset: int
    has_more: bool
    next_offset: int | None = None


def finite(value: float) -> float:
    return float(value) if math.isfinite(value) else 0.0
