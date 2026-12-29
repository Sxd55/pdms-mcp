# PDMS-MCP: Model Context Protocol Server for AVEVA PDMS 12.0.SP6

English | [简体中文](README.md)

**PDMS-MCP** is an open-source, lightweight [Model Context Protocol (MCP)](https://modelcontextprotocol.io/) bridge for **AVEVA PDMS 12.0.SP6**. It hosts a `.NET Framework 3.5 (x86)` CAF Add-in inside the running PDMS Design session and connects it to a Python `FastMCP` server (`mcp>=1.0.0` only) over `127.0.0.1`, enabling AI assistants (Antigravity, Claude Desktop, Cursor, etc.) to inspect live hierarchies, extract exact world poses and engineering specs, export `.rvm` models, sync team work, and execute commands or macros safely.

## Highlights (v0.3.0)

- **Zero External .NET Dependencies**: Built strictly against CLR `v2.0.50727` (`.NET Framework 3.5 x86`) using Windows' built-in `csc.exe`—no Visual Studio required.
- **Main-Thread Safe**: Marshals all `DbElement`, `Geometry`, and `Command` calls back to the PDMS UI thread via WinForms `Control.BeginInvoke` (85s UI timeout / 90s socket timeout).
- **Rich 5-Discipline Engineering Attributes (v0.3.0)**: Type-specialized attribute extraction across piping components, branches, pipes, nozzles, equipment, structural sections, civil containers, and primitives (`DTXR`, `STYP`, `MTXX`, `SKEY`, `PARA`, `WVOL`, `HREF/TREF/CREF`, `JUSL`, `CUTL`, etc.), filtering out noise values (`unset` / `Nulref`).
- **World-Space Snapshots & Real P-Points (v0.3.0)**: New `pdms_get_elements_snapshot` uses `Aveva.Pdms.Geometry` to return exact `world_pos`, 3×3 `world_axes`, real world P-Point coordinates & directions (`HPOS/TPOS/HDIR/TDIR`, `APOS/LPOS/ADIR/LDIR/P3`, `NOZZ P1`, `SCTN POSS/POSE`), ancestor chains, and ordered `member_refnos`.
- **Upgraded Spec Extraction, Native `.rvm` Export Fix & Team Sync (v0.3.0)**:
  - `pdms_export_spec` extracts `DTXR`, `MTXX`, `STYP`, `SKEY`, `PARA`, `CATREF`, and `DETREF` directly from Catalogue/SPEC DBs (zero PML macros).
  - `pdms_export_rvm` fixes the PDMS 12 0-byte export bug with binary encoding and `REPRE LEVEL 6`, producing standard `.rvm` models ready for Navisworks, Blender, or other 3D tools.
  - New `pdms_getwork` detects newer teammate DB sessions (`LatestSession > CurrentSession`) and runs `MDB.GetWork()` on demand.
- **Default Read-Write with Dual-Layer Safety Locks**:
  1. **Destructive Command Guard (Always On by Default)**: Blocks `DELETE`, `DEL`, `SAVEWORK`, `QUIT`, `FINISH`, `EXIT`, and `UNCLAIM ALL` unless `allow_destructive=true` is explicitly passed.
  2. **Opt-In Global Read-Only Lock (`PDMS_READONLY=1`)**: Read-write is enabled by default (`PDMS_READONLY=0`). Set `PDMS_READONLY=1` when browsing production projects to hard-block `pdms_set_ce`, `pdms_run_command`, and `pdms_run_macro` at the Python layer while keeping all 12 read-only tools active.
- **LLM Context Protection**: Supports `children_limit` on `pdms_get_ce` / `pdms_get_element` and attaches actionable truncation hints on large trees, batch queries, snapshots, and spec exports.
- **No Admin URL ACL & Space-Safe Macros**: Uses `TcpListener(127.0.0.1:18500)` and Windows 8.3 short paths for `$M` macro execution.

## Quick Start

### 1. Clone & Install Python Dependency
```powershell
git clone https://github.com/Sxd55/pdms-mcp.git
cd pdms-mcp
pip install -r requirements.txt
```

### 2. Build & Install the PDMS Add-in
Close any running AVEVA PDMS Design instance, then run:
```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install_addin.ps1
```
*(Pass `-PdmsDir "C:\Path\To\PDMS12.0.SP6"` if PDMS is installed in a non-standard location, or `-Rebuild` to force recompilation from source.)*

### 3. Verify Live Connection
Start AVEVA PDMS 12.0.SP6 Design, open a project, and run:
```powershell
python .\server\test_mcp_server.py --live
```

### 4. Configure Your MCP Client
Add to `mcp_config.json` (Antigravity / Claude Desktop / Cursor). Read-write mode is enabled by default (`"PDMS_READONLY": "0"`); change it to `"1"` for strict read-only production browsing:
```json
{
  "mcpServers": {
    "pdms-12-sp6": {
      "command": "python",
      "args": ["<path-to-pdms-mcp>\\server\\pdms_mcp_server.py"],
      "env": {
        "PDMS_MCP_URL": "http://127.0.0.1:18500",
        "PDMS_READONLY": "0",
        "PYTHONUTF8": "1"
      }
    }
  }
}
```

## Available Tools (15)

- `pdms_health`: Check bridge status, addin/server versions, capabilities, read-only lock status, project, user, MDB, and current element (`CE`).
- `pdms_get_ce` / `pdms_set_ce`: Read `CE` (with `children_limit` guardrail) or switch `CE` (guarded by `PDMS_READONLY`).
- `pdms_get_element`: Inspect any element by name, refno (`=123/456`), `CE`, or `WORLD` (with `children_limit` guardrail).
- `pdms_get_hierarchy`: Recursively retrieve the element tree (up to 5,000 nodes).
- `pdms_get_attributes`: Query specific or all non-empty valid attributes.
- `pdms_search_elements`: Search by element type and/or name substring.
- `pdms_get_schema_rules`: Query valid member types and owner types from the live DB schema.
- `pdms_batch_query` *(read-only)*: Batch-fetch subtree nodes with type-specialized 5-discipline engineering attributes (`DTXR/STYP/MTXX/PARA/WVOL/HREF/TREF/CREF`) in a single HTTP request.
- `pdms_get_elements_snapshot` *(v0.3.0, read-only)*: Fetch structured world-space snapshots including `world_pos`, 3×3 `world_axes`, real P-Point coordinates & directions, rich attributes, optional ancestor chains, and ordered `member_refnos`.
- `pdms_export_spec` *(v0.3.0 upgraded, read-only)*: Traverse Catalogue `SPEC/SPCO/CATREF` via native `.NET` DB APIs to export real piping spec JSON (`DTXR`, `MTXX`, `STYP`, `SKEY`, `PARA`, `DETREF`).
- `pdms_export_rvm` *(v0.3.0 fixed, read-only)*: Export validated target elements to a binary `.rvm` file with `REPRE LEVEL 6` without mutating the PDMS database and restore `CE`.
- `pdms_getwork` *(v0.3.0, read-only)*: Check Design DBs for newer teammate sessions and execute `MDB.GetWork()` when needed or when `force=true`.
- `pdms_run_command` / `pdms_run_macro`: Execute PDMS/PML commands or multi-line macros and capture real PDMS error codes/messages (guarded by `PDMS_READONLY` and destructive keyword checks).

## Local Mock Tests
You can verify all 15 MCP tools, default read-write behavior, and both safety locks without PDMS installed:
```powershell
python .\server\test_mcp_server.py
```

## License
[MIT](LICENSE)
