"""
PDMS MCP Server 自动化测试脚本：
1. 默认模式：启动本地 Mock HTTP Bridge，端到端验证全部 10 个 MCP Tool 的注册、序列化、错误拦截与返回结构；
2. --live 模式：直接检测本机正在运行的 PDMS 12.0.SP6 + PdmsMcpAddin 实时连接状态。
"""

import asyncio
import http.server
import json
import sys
import threading

import pdms_mcp_server as srv


class MockPdmsBridgeHandler(http.server.BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        return

    def _send_json(self, code, obj):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.path == "/health":
            self._send_json(
                200,
                {
                    "ok": True,
                    "addin": "PdmsMcpAddin",
                    "version": "0.1.0",
                    "clr": "2.0.50727",
                    "project": "SAM",
                    "user": "SYSTEM",
                    "mdb": "/SAMPLE",
                    "ce": {"type": "SITE", "name": "/SITE-TEST", "refno": "=100/1"},
                },
            )
            return
        self._send_json(404, {"ok": False, "error_code": "NOT_FOUND"})

    def do_POST(self):
        length = int(self.headers.get("Content-Length", "0"))
        raw = self.rfile.read(length).decode("utf-8") if length else "{}"
        data = json.loads(raw)

        if self.path == "/api/schema":
            t = str(data.get("type_name", "")).upper()
            self._send_json(
                200,
                {
                    "ok": True,
                    "name": t,
                    "short_name": t,
                    "valid_member_types": ["BOX", "CYLI"] if t == "SUBS" else ["PLOO", "NBOX"],
                    "valid_owner_types": ["STRU"] if t == "SUBS" else ["FRMW"],
                },
            )
        elif self.path == "/api/ce":
            self._send_json(
                200,
                {
                    "ok": True,
                    "element": {
                        "type": "SITE",
                        "name": "/SITE-TEST",
                        "refno": "=100/1",
                        "valid_member_types": ["ZONE"],
                    },
                },
            )
        elif self.path == "/api/run_command":
            cmd = data.get("command", "")
            if "DELETE" in cmd.upper() and not data.get("allow_destructive"):
                self._send_json(200, {"ok": False, "error_code": "BLOCKED_DESTRUCTIVE", "error": "Blocked"})
            else:
                self._send_json(200, {"ok": True, "result": "OK", "error": None})
        elif self.path == "/api/run_macro":
            self._send_json(200, {"ok": True, "result": "MACRO_OK", "macro_path": "C:\\TEMP\\m_test.mac"})
        elif self.path == "/api/batch_query":
            self._send_json(
                200,
                {
                    "ok": True,
                    "node_count": 2,
                    "truncated": False,
                    "nodes": [
                        {"refno": "=100/1", "parent_refno": None, "depth": 0, "type": "SITE", "name": "/SITE-TEST", "attributes": {}},
                        {"refno": "=100/2", "parent_refno": "=100/1", "depth": 1, "type": "ZONE", "name": "/ZONE-TEST", "attributes": {"POS": "E 0mm N 0mm U 0mm"}},
                    ],
                },
            )
        elif self.path == "/api/export_spec":
            self._send_json(
                200,
                {
                    "ok": True,
                    "spec_count": 1,
                    "specs": [{"name": "/BS02", "item_count": 1, "items": [{"spref": "/BS02/ELBO-25", "gtype": "ELBO", "pbor0": "25mm"}]}],
                },
            )
        elif self.path == "/api/export_rvm":
            self._send_json(200, {"ok": True, "output_path": data.get("output_path"), "size_bytes": 4096, "target_count": len(data.get("targets") or [])})
        else:
            self._send_json(200, {"ok": True, "echo_path": self.path, "echo_body": data})


def _extract_json(call_res):
    if isinstance(call_res, tuple) and len(call_res) >= 1:
        items = call_res[0]
        return json.loads(items[0].text)
    if hasattr(call_res, "content"):
        return json.loads(call_res.content[0].text)
    return json.loads(call_res[0].text)


async def run_mock_tests():
    # 1. 验证 FastMCP 工具注册
    tools = await srv.mcp.list_tools()
    tool_names = sorted(t.name for t in tools)
    print(f"[OK] Registered {len(tool_names)} MCP tools: {tool_names}")
    expected = {
        "pdms_health",
        "pdms_get_ce",
        "pdms_set_ce",
        "pdms_get_element",
        "pdms_get_hierarchy",
        "pdms_get_attributes",
        "pdms_search_elements",
        "pdms_get_schema_rules",
        "pdms_batch_query",
        "pdms_export_spec",
        "pdms_export_rvm",
        "pdms_run_command",
        "pdms_run_macro",
    }
    assert set(tool_names) == expected, f"Mismatch tools: {set(tool_names) ^ expected}"

    # 2. 启动本地 Mock Bridge 测试端到端调用
    httpd = http.server.HTTPServer(("127.0.0.1", 0), MockPdmsBridgeHandler)
    port = httpd.server_address[1]
    t = threading.Thread(target=httpd.serve_forever, daemon=True)
    t.start()
    srv.PDMS_BRIDGE_URL = f"http://127.0.0.1:{port}"
    try:
        h_obj = _extract_json(await srv.mcp.call_tool("pdms_health", {}))
        assert h_obj["ok"] is True and h_obj["project"] == "SAM"
        print("[OK] pdms_health:", h_obj)

        s_obj = _extract_json(await srv.mcp.call_tool("pdms_get_schema_rules", {"type_name": "SUBS"}))
        assert "BOX" in s_obj["valid_member_types"]
        print("[OK] pdms_get_schema_rules(SUBS):", s_obj)

        blk_obj = _extract_json(await srv.mcp.call_tool("pdms_run_command", {"command": "DELETE ZONE"}))
        assert blk_obj["ok"] is False and blk_obj["error_code"] == "BLOCKED_DESTRUCTIVE"
        print("[OK] Destructive command guardrail:", blk_obj)

        m_obj = _extract_json(
            await srv.mcp.call_tool(
                "pdms_run_macro", {"macro_content": "NEW ZONE /T\nEND\n", "target_ce": "/SITE-TEST"}
            )
        )
        assert m_obj["ok"] is True
        print("[OK] pdms_run_macro:", m_obj)

        bq_obj = _extract_json(await srv.mcp.call_tool("pdms_batch_query", {"target": "/SITE-TEST"}))
        assert bq_obj["ok"] is True and bq_obj["node_count"] == 2
        print("[OK] pdms_batch_query:", bq_obj["node_count"], "nodes")

        sp_obj = _extract_json(await srv.mcp.call_tool("pdms_export_spec", {"spec_names": ["/BS02"]}))
        assert sp_obj["ok"] is True and sp_obj["spec_count"] == 1
        print("[OK] pdms_export_spec:", sp_obj["spec_count"], "specs")

        rvm_obj = _extract_json(await srv.mcp.call_tool("pdms_export_rvm", {"targets": ["/SITE-TEST"], "output_path": "C:\\TEMP\\t.rvm"}))
        assert rvm_obj["ok"] is True and rvm_obj["target_count"] == 1
        print("[OK] pdms_export_rvm:", rvm_obj)

        # 验证 PDMS_READONLY=1 硬拦截写操作，同时放行只读批查
        prev_ro = srv.PDMS_READONLY
        srv.PDMS_READONLY = True
        try:
            ro_blk = _extract_json(await srv.mcp.call_tool("pdms_run_command", {"command": "Q CE"}))
            assert ro_blk["ok"] is False and ro_blk["error_code"] == "PDMS_READONLY_LOCKED"
            ro_bq = _extract_json(await srv.mcp.call_tool("pdms_batch_query", {"target": "/SITE-TEST"}))
            assert ro_bq["ok"] is True and ro_bq["node_count"] == 2
            print("[OK] PDMS_READONLY=1 guardrail verified.")
        finally:
            srv.PDMS_READONLY = prev_ro
    finally:
        httpd.shutdown()
        httpd.server_close()

    # 3. 验证离线错误提示友好性
    srv.PDMS_BRIDGE_URL = "http://127.0.0.1:19999"
    off_obj = _extract_json(await srv.mcp.call_tool("pdms_health", {}))
    assert off_obj["ok"] is False and off_obj["error_code"] == "BRIDGE_UNREACHABLE"
    print("[OK] Offline error handling verified.")


def run_live_check():
    print(f"Checking live PDMS bridge at {srv.PDMS_BRIDGE_URL} ...")
    res = srv._call_bridge("GET", "/health")
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if not res.get("ok"):
        sys.exit(1)


if __name__ == "__main__":
    if "--live" in sys.argv:
        run_live_check()
    else:
        asyncio.run(run_mock_tests())
        print("\nALL MOCK MCP TESTS PASSED!")
