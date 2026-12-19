# Autodesk Inventor MCP

An [MCP](https://modelcontextprotocol.io) server that bridges Claude (or any MCP-compatible client) to **Autodesk Inventor** via COM automation. It exposes Inventor's part modeling, assembly, drawing, and document tools as callable MCP tools, so an AI assistant can sketch, extrude, fillet, place assembly components, generate drawing views, and more — directly inside a running Inventor session.

> **Platform note:** Autodesk Inventor's COM API is Windows-only. This server must run on Windows with Inventor installed, using a Python environment with `pywin32`.

## Features

- **Sketching** — lines, rectangles, circles, arcs, polygons, polylines, slots, ellipses, splines, fillets, construction geometry, mirroring, constraints, and dimensions.
- **3D part features** — extrude, revolve, sweep, loft, coil (helical threads/springs), hole, fillet, chamfer, shell, rectangular/circular pattern, mirror, combine (boolean union/subtract/intersect).
- **3D sketches** — free-orientation 3D lines and splines (usable as sweep paths), plus work planes through three points or normal to a curve.
- **Sheet metal** — convert a part to sheet metal, face, flange, and flat pattern with unfolded size.
- **Threads** — standard (cosmetic) ISO metric threads on cylindrical faces.
- **Model checks** — `inventor_check_model` health report (bodies, volume, size, failed features, open sketches); `inventor_finish_sketch` reports closed-region count.
- **Scripting** — `inventor_run_script` runs a Python snippet against the Inventor COM API in a single call (see the security note below).
- **Work geometry** — work planes, axes, and points.
- **Parameters** — list, read, set, and create model parameters.
- **Properties** — iProperties and mass properties (volume, mass, center of gravity, etc.).
- **Geometry inspection** — list bodies, faces, edges, and bounding boxes.
- **Assemblies** — place/ground/position components, inspect a single occurrence's position and rotation, add and inspect mate constraints, rectangular/circular component patterns, bill of materials.
- **Joints** — rigid, rotational, slider, cylindrical, planar, and ball assembly joints with optional angular/linear limits; joints keep already-placed parts where they are by default; list, delete, and drive joints to test motion; automatically joint screws/pins/washers to the parts they sit on.
- **Drawings** — sheets, base/projected views, dimensions, parts lists, title block fields.
- **Appearances** — list and apply visual styles/materials.
- **Document & app control** — new/open/save/close documents, active document switching, status checks.
- **Visualization** — zoom-to-fit and screenshot capture for visual verification.

Tool implementations live under `inventor/tools/`, organized by domain (`sketch_tools.py`, `feature_tools.py`, `assembly_tools.py`, `joint_tools.py`, `drawing_tools.py`, `geometry_tools.py`, `parameter_tools.py`, `property_tools.py`, `appearance_tools.py`, `export_tools.py`, `view_tools.py`, `app_tools.py`, `sketch3d_tools.py`, `extra_tools.py`, `script_tools.py`).

## Requirements

- Windows with **Autodesk Inventor** installed and licensed.
- Python 3.10+ (a virtual environment is recommended).
- Dependencies listed in `requirements.txt`, notably:
  - [`mcp`](https://pypi.org/project/mcp/) (FastMCP server framework)
  - [`pywin32`](https://pypi.org/project/pywin32/) (COM automation)

## Installation

```powershell
# from the repository root
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

## Running the server

The server communicates over stdio, as expected by MCP clients such as Claude Desktop:

```powershell
.venv\Scripts\python.exe inventor_mcp.py
```

Starting the server does **not** start Inventor. Tools first look for a running instance in the Windows Running Object Table (ROT). By default, if no instance is visible, the server checks again under a session-local mutex before attempting one launch. An instance running in another context can be invisible to the server.

### Environment variables

| Variable | Effect |
|---|---|
| `INVENTOR_MCP_ATTACH_ONLY=1` | Only connect to a running Inventor. Accepts `1`, `true` or `yes` (case insensitive). Unset by default. |
| `INVENTOR_MCP_DISABLE_SCRIPT=1` | Do not register `inventor_run_script`. |
| `INVENTOR_MCP_TRACE=<path.jsonl>` | Append every tool call (arguments, result, duration) to a JSONL file. Long string arguments and results are truncated. |
| `INVENTOR_MCP_SESSION=<tag>` | Optional session label written into each trace record. |

> **Security note:** `inventor_run_script` executes arbitrary Python with the server's permissions, i.e. full access to your machine, not just Inventor. Only connect this server to clients you trust, or set `INVENTOR_MCP_DISABLE_SCRIPT=1`.

### Troubleshooting Inventor connections

Open Inventor normally, finish any sign-in prompts and set the variable in the MCP server's environment before restarting the server. For example, in PowerShell:

```powershell
$env:INVENTOR_MCP_ATTACH_ONLY = "1"
.venv\Scripts\python.exe inventor_mcp.py
```

For a client-managed server, add `"env": {"INVENTOR_MCP_ATTACH_ONLY": "1"}` to its server entry. Check the connection with `inventor_get_status`.

- **0x800401E3** means no active registration was available to this caller. Check that both processes use the same Windows user, session and integrity level. Attach-only mode returns immediately without trying to launch Inventor.
- **0x80080005** indicates server execution failure. Check for pending dialogs, DistributedCOM event 10010 and licensing messages such as SERVICE 22. These events alone do not establish a cause. Avoid repeated launches or terminating processes with unsaved work.
- **`KeyError: '_dispobj_'`** during early binding triggers dynamic wrapping of the same IDispatch. If attachment still fails, check the Python, pywin32 and Inventor type library versions. This error alone does not establish cache corruption.

### Using with Claude Desktop / Cowork

Add an entry to your MCP client's configuration pointing at the venv interpreter and `inventor_mcp.py`, for example:

```json
{
  "mcpServers": {
    "inventor": {
      "command": "C:\\path\\to\\repo\\.venv\\Scripts\\python.exe",
      "args": ["C:\\path\\to\\repo\\inventor_mcp.py"]
    }
  }
}
```

A ready-to-customize Claude Desktop Extension (`.mcpb`) manifest template is provided at `inventor-mcp-ext/manifest.example.json` — copy it to `inventor-mcp-ext/manifest.json`, replace the `<ABSOLUTE_PATH_TO_REPO>` placeholders with your local checkout path, then package or load it.

### Example: joints

Joints connect a face or edge on one occurrence to a face or edge on another. Get `entity_id`s from `inventor_assembly_list_occurrence_faces` / `inventor_assembly_list_occurrence_edges`. Inventor moves the occurrence of `entity_one` onto `entity_two`, so pass the moving part first and the grounded part second.

```text
inventor_assembly_list_occurrence_edges(occurrence="pin:1")
inventor_assembly_list_occurrence_edges(occurrence="plate:1")

inventor_assembly_add_joint(
    joint_type="rotational",
    entity_one="Assembly1:_asm_pin:1_edges:edge0",    # circular edge of the pin
    entity_two="Assembly1:_asm_plate:1_edges:edge4",  # circular edge of the hole
    angle_limits_deg=[0, 90],
)
inventor_assembly_drive_joint(name="Rotational:1", angle_deg=45)
```

`point_one`/`point_two` (`start`, `mid`, `end`, `center`) pick the joint origin: a point on an edge, a point on the axis of a cylindrical/conical face, or the center of a planar face (`center` only). Angular limits and `angle_deg` apply to rotational and cylindrical joints; linear limits and `linear_mm` apply to slider and cylindrical joints. A joint driven outside its limits reports `health: "invalid_limits"`.

By default (`preserve_position=True`) `inventor_assembly_add_joint` keeps already-placed parts where they are. If a rigid joint would move the part, it tries the other `flip_alignment`/`flip_origin` combinations. If only an in-plane rotation remains (common with circular edges), it creates a rotational joint locked at that angle instead, named `<name>_locked`. The result's `preserve_position` field reports the final joint type, the flips used and the residual error in mm/deg. Pass `preserve_position=False` to apply the requested flips as-is.

To joint fasteners in bulk, preview first, then apply:

```text
inventor_assembly_auto_joint_fasteners()                     # dry run: fastener, partner, edge ids, radius, seat
inventor_assembly_auto_joint_fasteners(skip=["pin:3"], dry_run=False)
```

Occurrences whose names match `name_filter` (regex, default `screw|pin|washer`) are matched to a coaxial, coplanar circular edge on another occurrence. A head-underside-on-seat contact is preferred. Fasteners that already have joints or constraints are skipped, and duplicates (same file, identical position) are reported.

## Testing

Run the mocked connection tests on Windows without launching Inventor:

```powershell
.venv\Scripts\python.exe -m unittest discover -s tests -p test_connection.py
```

Run both tests against a real Inventor before every push (or before opening a pull request):

```powershell
.venv\Scripts\python.exe tests\functional_test.py        # end-to-end tool test, prints PASS/FAIL per check
.venv\Scripts\python.exe tests\check_single_instance.py  # 2 processes x 2 threads must share ONE Inventor
```

`functional_test.py` calls **every one of the server's tools** (it fails if any tool is never called) in a temporary folder (`%TEMP%\inv_mcp_test`): all sketch tools (each closed shape must be exactly one closed region), every feature (with volumes checked against the expected values), work geometry, parameters and units, iProperties, appearances, all export formats, assemblies (constraints, joints, patterns, BOM) and drawings (views, dimensions, parts lists, sheets, PDF/DWG). It closes its documents without saving, quits Inventor if it started it, and exits with code 0 only if every check passes. A full run takes about 3 minutes; pass section names to run only some, e.g. `functional_test.py build_parts drawing_test`.

## Architecture notes

- `inventor/connection.py` initializes COM per thread and obtains a fresh proxy for each call. Only `MK_E_UNAVAILABLE` from ROT lookup permits automatic startup. An error after acquiring an object never triggers another launch. At import time the server only loads the type library to populate `win32com.client.constants`.
- `inventor/registry.py` tracks sketch entities and other COM object references by an opaque `entity_id` string, so tool calls can refer back to objects created in earlier calls without re-querying geometry.
- `inventor/helpers.py` and `inventor/units.py` provide shared geometry helpers and millimeter/centimeter unit conversions (Inventor's API is internally in centimeters).
- Several feature/sketch collections in Inventor's COM type library are wrapped with `win32com.client.dynamic.Dispatch` rather than the early-bound gencache proxy, working around a `gen_py` cache staleness issue observed with certain collections (e.g. `CoilFeatures`, `SweepFeatures`, `LoftFeatures`, `CombineFeatures`).
- Closed sketch profiles are built by chaining each new line from the previous line's own endpoint object, rather than via `AddCoincident` on independent points — this avoids a COM error Inventor raises when merging two line-endpoint `SketchPoint`s directly.

## Credits

- **[Andrzej Kalinowski](https://github.com/AndrzejKalinowski)** — assembly joint tools (`joint_tools.py`) with position-preserving joints and fastener auto-jointing, `inventor_assembly_get_occurrence`, robust face/edge listing for threaded and imported parts, re-resolving occurrence entity IDs after a server restart, and registry-based type library lookup ([PR #2](https://github.com/hsavas/inventor-mcp/pull/2)).

- **[Sam-H101](https://github.com/Sam-H101)** — Inventor 2020 compatibility and correctness fixes: parameters in the document's own units, `affected_bodies` for extrude/revolve in multi-body parts, metric document templates, and `list_bodies` without `SurfaceBody.MassProperties` ([PR #1](https://github.com/hsavas/inventor-mcp/pull/1)).

See [CHANGELOG.md](CHANGELOG.md) for the history of changes.

## License

Free for non-commercial use. Commercial use requires prior written permission from the author — see [LICENSE](LICENSE).
