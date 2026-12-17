# AutoCAD MCP

Local AutoCAD 2026 MCP server built with Python FastMCP and COM.

## Features

- Inspect AutoCAD connectivity and open drawings
- Open, activate, save, close, and export drawings
- List/create/update layers
- List entities, inspect geometry by handle, and update entity properties
- Draw lines, polylines, circles, arcs, text, and dimensions
- Move, copy, rotate, scale, and mirror entities
- Delete entities with dry-run/confirmation safeguards
- Read a restricted set of AutoCAD system variables

## Requirements

- Windows
- Python 3.11+
- AutoCAD 2026 installed locally
- `mcp>=1.27,<2` and `pywin32>=311`

## Installation

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

Or install the packaged wheel:

```powershell
.\.venv\Scripts\python.exe -m pip install .\dist\autocad_mcp-0.1.0-py3-none-any.whl
```

## Run

```powershell
.\.venv\Scripts\python.exe -m autocad_mcp.server
```

The server uses STDIO transport.

## MCP client configuration

```json
{
  "mcpServers": {
    "autocad": {
      "command": "C:/path/to/python.exe",
      "args": ["-m", "autocad_mcp.server"]
    }
  }
}
```

For this workspace, use the example in `mcp.example.json`.

## Tools

- `autocad_status`
- `autocad_start`
- `autocad_list_drawings`
- `autocad_open_drawing`
- `autocad_activate_drawing`
- `autocad_close_drawing`
- `autocad_save_drawing`
- `autocad_list_layers`
- `autocad_create_layer`
- `autocad_update_layer`
- `autocad_list_entities`
- `autocad_get_entity`
- `autocad_update_entities`
- `autocad_add_line`
- `autocad_add_polyline`
- `autocad_add_circle`
- `autocad_add_arc`
- `autocad_add_text`
- `autocad_add_dimension`
- `autocad_transform_entities`
- `autocad_delete_entities`
- `autocad_export`
- `autocad_get_variable`

## Safety

- Coordinates use WCS model units; angles are counterclockwise degrees.
- Entity handles are drawing-specific.
- File exports never overwrite an existing output.
- `autocad_delete_entities` requires explicit confirmation for deletion.
- Read-only drawings cannot be saved or modified.
- The server never terminates an existing AutoCAD process.
- Raw AutoLISP evaluation is not exposed; only a restricted `(getvar "VARIABLE")` query form is accepted.

## Build

```powershell
.\.venv\Scripts\python.exe -m build
```
