# PDMS-MCP: Model Context Protocol Server for AVEVA PDMS 12.0.SP6

English | [简体中文](README.md)

**PDMS-MCP** is an open-source [Model Context Protocol (MCP)](https://modelcontextprotocol.io/) bridge for **AVEVA PDMS 12.0.SP6**. It hosts a lightweight `.NET Framework 3.5 (x86)` CAF Add-in inside the running PDMS Design session and connects it to a Python `FastMCP` server over `127.0.0.1`, enabling AI assistants (Antigravity, Claude Desktop, Cursor, etc.) to inspect live PDMS hierarchies, query attributes/schema rules, and execute commands or macros safely.

## Features

- **Zero External .NET Dependencies**: Built strictly against CLR `v2.0.50727` (`.NET Framework 3.5 x86`) using Windows' built-in `csc.exe`—no Visual Studio required.
- **Main-Thread Safe**: Marshals all `DbElement` and `Command` calls back to the PDMS UI thread via WinForms `Control.BeginInvoke` with a 60s timeout (and 90s socket timeout for large batch/RVM exports).
- **High-Speed Read-Only Extraction (v0.2.0)**: Adds `/api/batch_query` (up to 5,000 nodes + coordinates/nozzles/dimensions in one round-trip), `/api/export_spec` (native `.NET DbElement` Catalogue/SPEC traversal with zero PML macros), and `/api/export_rvm` (validated read-only `.rvm` export).
- **Read-Only Production Lock (`PDMS_READONLY=1`)**: Set `PDMS_READONLY=1` to hard-block `pdms_set_ce`, `pdms_run_command`, and `pdms_run_macro` at the Python client layer before any request leaves for PDMS—while keeping all read-only queries and v0.2.0 fast extraction endpoints fully operational.
- **No Admin URL ACL Needed**: Uses `TcpListener` on `127.0.0.1:18500` instead of `HttpListener`.
- **Schema-Aware Modeling**: Exposes `pdms_get_schema_rules` (`DbElementType.MemberTypes()` / `OwnerTypes()`) so AI checks valid parent/child rules before creating elements.
- **Safety Guardrails**: Blocks destructive/session keywords (`DELETE`, `SAVEWORK`, `QUIT`, `FINISH`, `EXIT`, `UNCLAIM ALL`) unless `allow_destructive=true` is explicitly passed.
- **Space-Safe Macro Execution**: Writes multi-line macros to temp files and invokes `$M` using Windows 8.3 short paths.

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
*(Pass `-PdmsDir "C:\Path\To\PDMS12.0.SP6"` if PDMS is installed in a non-standard location.)*

### 3. Verify Live Connection
Start AVEVA PDMS 12.0.SP6 Design, open a project, and run:
```powershell
python .\server\test_mcp_server.py --live
```

### 4. Configure Your MCP Client
Add to `mcp_config.json` (Antigravity / Claude Desktop / Cursor):
```json
{
  "mcpServers": {
    "pdms-12-sp6": {
      "command": "python",
      "args": ["<path-to-pdms-mcp>\\server\\pdms_mcp_server.py"],
      "env": {
        "PDMS_MCP_URL": "http://127.0.0.1:18500",
        "PDMS_READONLY": "1",
        "PYTHONUTF8": "1"
      }
    }
  }
}
```

## Available Tools (13)
- `pdms_health`: Check bridge status, addin version, capabilities, project, user, MDB, and current element (`CE`).
- `pdms_get_ce` / `pdms_set_ce`: Read or switch `CE`.
- `pdms_get_element`: Inspect any element by name, refno (`=123/456`), `CE`, or `WORLD`.
- `pdms_get_hierarchy`: Recursively retrieve the element tree.
- `pdms_get_attributes`: Query specific or all non-empty valid attributes.
- `pdms_search_elements`: Search by element type and/or substring.
- `pdms_get_schema_rules`: Query valid member types and owner types from the live DB schema.
- `pdms_batch_query` *(v0.2.0, read-only)*: Batch-fetch up to 5,000 subtree nodes with positions, orientations, nozzle topology (`HREF/TREF/HPOS/TPOS`), specs, and dimensions in a single HTTP request.
- `pdms_export_spec` *(v0.2.0, read-only)*: Traverse Catalogue `SPEC/SPCO/CATREF` via native `.NET` DB APIs to export open piping specification JSON (no PML macros).
- `pdms_export_rvm` *(v0.2.0, read-only)*: Export validated target elements to an external `.rvm` file without mutating the PDMS database and restore `CE`.
- `pdms_run_command` / `pdms_run_macro`: Execute PDMS/PML commands or multi-line macros and capture real PDMS error codes/messages (guarded by `PDMS_READONLY` and destructive keyword checks).

## License
[MIT](LICENSE)
