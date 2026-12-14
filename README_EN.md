# PDMS-MCP: Model Context Protocol Server for AVEVA PDMS 12.0.SP6

English | [简体中文](README.md)

**PDMS-MCP** is an open-source [Model Context Protocol (MCP)](https://modelcontextprotocol.io/) bridge for **AVEVA PDMS 12.0.SP6**. It hosts a lightweight `.NET Framework 3.5 (x86)` CAF Add-in inside the running PDMS Design session and connects it to a Python `FastMCP` server over `127.0.0.1`, enabling AI assistants (Antigravity, Claude Desktop, Cursor, etc.) to inspect live PDMS hierarchies, query attributes/schema rules, and execute commands or macros safely.

## Features

- **Zero External .NET Dependencies**: Built strictly against CLR `v2.0.50727` (`.NET Framework 3.5 x86`) using Windows' built-in `csc.exe`—no Visual Studio required.
- **Main-Thread Safe**: Marshals all `DbElement` and `Command` calls back to the PDMS UI thread via WinForms `Control.BeginInvoke` with a 20s deadlock timeout.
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
        "PYTHONUTF8": "1"
      }
    }
  }
}
```

## Available Tools (10)
- `pdms_health`: Check bridge status, project, user, MDB, and current element (`CE`).
- `pdms_get_ce` / `pdms_set_ce`: Read or switch `CE`.
- `pdms_get_element`: Inspect any element by name, refno (`=123/456`), `CE`, or `WORLD`.
- `pdms_get_hierarchy`: Recursively retrieve the element tree.
- `pdms_get_attributes`: Query specific or all non-empty valid attributes.
- `pdms_search_elements`: Search by element type and/or substring.
- `pdms_get_schema_rules`: Query valid member types and owner types from the live DB schema.
- `pdms_run_command` / `pdms_run_macro`: Execute PDMS/PML commands or multi-line macros and capture real PDMS error codes/messages.

## License
[MIT](LICENSE)
