"""
PDMS MCP Server v0.3.0 自动化测试脚本：
1. 默认模式：启动本地 Mock HTTP Bridge，端到端验证全部 15 个 MCP Tool 的注册、默认可读写行为、
   双重安全锁（高危指令拦截 + PDMS_READONLY=1 全局只读锁）、防上下文溢出截断提示与离线错误提示；
2. --live 模式：直接检测本机正在运行的 PDMS 12.0.SP6 + PdmsMcpAddin 实时连接状态（纯只读）。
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
                    "version": "0.3.0",
                    "clr": "2.0.50727",
                    "capabilities": [
                        "batch_query",
                        "export_spec",
                        "export_rvm",
                        "elements_snapshot",
                        "getwork",
                        "rich_engineering_attrs",
                        "real_ppoints",
                        "spec_dtxr_mtxx",
                    ],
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
        elif self.path in ("/api/ce", "/api/element"):
            inc_children = data.get("include_children", True)
            req_limit = int(data.get("children_limit", 200))
            el = {
                "type": "SITE",
                "name": "/SITE-TEST",
                "refno": "=100/1",
                "valid_member_types": ["ZONE"],
                "attributes": {"NAME": "/SITE-TEST", "TYPE": "SITE"},
            }
            if inc_children:
                # 故意返回比 req_limit 更多的子节点，验证 Python 端兼容老 DLL 的强制截断兜底
                all_kids = [{"type": "ZONE", "name": f"/Z-{i}", "refno": f"=100/{i + 10}"} for i in range(15)]
                el["children_total"] = len(all_kids)
                el["children"] = all_kids[: min(len(all_kids), max(req_limit, 10))]
                el["children_truncated"] = len(el["children"]) < len(all_kids)
            self._send_json(200, {"ok": True, "element": el})
        elif self.path == "/api/set_ce":
            self._send_json(
                200,
                {"ok": True, "element": {"type": "ZONE", "name": data.get("target"), "refno": "=100/2"}},
            )
        elif self.path == "/api/hierarchy":
            self._send_json(
                200,
                {
                    "ok": True,
                    "node_count": 2,
                    "truncated": True,
                    "tree": {"type": "SITE", "name": "/SITE-TEST", "refno": "=100/1", "children": []},
                },
            )
        elif self.path == "/api/run_command":
            cmd = data.get("command", "")
            upper_cmd = cmd.upper()
            is_destructive = any(k in upper_cmd for k in ("DELETE", "SAVEWORK", "QUIT", "FINISH", "EXIT", "UNCLAIM ALL"))
            if is_destructive and not data.get("allow_destructive"):
                self._send_json(200, {"ok": False, "error_code": "BLOCKED_DESTRUCTIVE", "error": "Blocked"})
            else:
                self._send_json(200, {"ok": True, "result": "OK", "error": None})
        elif self.path == "/api/run_macro":
            macro = data.get("macro_content", "")
            if "DELETE" in macro.upper() and not data.get("allow_destructive"):
                self._send_json(200, {"ok": False, "error_code": "BLOCKED_DESTRUCTIVE", "error": "Blocked"})
            else:
                self._send_json(200, {"ok": True, "result": "MACRO_OK", "macro_path": "C:\\TEMP\\m_test.mac"})
        elif self.path == "/api/batch_query":
            self._send_json(
                200,
                {
                    "ok": True,
                    "node_count": 2,
                    "truncated": True,
                    "nodes": [
                        {
                            "refno": "=100/1",
                            "parent_refno": None,
                            "depth": 0,
                            "type": "SITE",
                            "name": "/SITE-TEST",
                            "attributes": {"NAME": "/SITE-TEST"},
                        },
                        {
                            "refno": "=100/2",
                            "parent_refno": "=100/1",
                            "depth": 1,
                            "type": "VALV",
                            "name": "/V-101",
                            "attributes": {
                                "POS": "E 1000mm N 2000mm U 3000mm",
                                "DTXR": "GATE VALVE DN100 PN16",
                                "MTXX": "SS304",
                                "STYP": "GATE",
                                "WVOL": "E 800 N 1800 U 2800 to E 1200 N 2200 U 3200",
                            },
                        },
                    ],
                },
            )
        elif self.path == "/api/elements_snapshot":
            self._send_json(
                200,
                {
                    "ok": True,
                    "count": 1,
                    "truncated": False,
                    "snapshots": [
                        {
                            "refno": "=100/2",
                            "parent_refno": "=100/1",
                            "order_index": 0,
                            "type": "VALV",
                            "name": "/V-101",
                            "world_pos": [1000.0, 2000.0, 3000.0],
                            "world_axes": [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]],
                            "apos_world": [850.0, 2000.0, 3000.0],
                            "lpos_world": [1150.0, 2000.0, 3000.0],
                            "adir_world": [-1.0, 0.0, 0.0],
                            "ldir_world": [1.0, 0.0, 0.0],
                            "attributes": {"DTXR": "GATE VALVE DN100 PN16", "MTXX": "SS304", "PARA": "100 114.3 300"},
                            "ancestors": [{"refno": "=100/1", "parent_refno": None, "type": "SITE", "name": "/SITE-TEST"}],
                        }
                    ],
                },
            )
        elif self.path == "/api/export_spec":
            self._send_json(
                200,
                {
                    "ok": True,
                    "spec_count": 1,
                    "specs": [
                        {
                            "name": "/A1A",
                            "item_count": 1,
                            "truncated": False,
                            "items": [
                                {
                                    "spref": "/A1A/ELBO-100",
                                    "catref": "/CAT/ELBO-100",
                                    "detref": "/DET/ELBO-100",
                                    "matxt": "/MAT/SS304",
                                    "gtype": "ELBO",
                                    "stype": "LR90",
                                    "dtxr": "90 DEG LR ELBOW DN100",
                                    "mtxx": "SS304",
                                    "skey": "ELBW",
                                    "para": "100 114.3 152",
                                    "pbor0": "100mm",
                                }
                            ],
                        }
                    ],
                },
            )
        elif self.path == "/api/export_rvm":
            if data.get("output_path", "").endswith("empty.rvm"):
                self._send_json(200, {"ok": False, "output_path": data.get("output_path"), "size_bytes": 0, "error": "RVM export produced empty file."})
            else:
                self._send_json(
                    200,
                    {
                        "ok": True,
                        "output_path": data.get("output_path"),
                        "size_bytes": 40960,
                        "target_count": len(data.get("targets") or []),
                    },
                )
        elif self.path == "/api/getwork":
            force = bool(data.get("force", False))
            self._send_json(
                200,
                {
                    "ok": True,
                    "has_newer_sessions": True,
                    "did_getwork": True if force else True,
                    "updated_dbs": [{"name": "DESI/PIPE01", "number": 7001, "current_session": 12, "latest_session": 14}],
                },
            )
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
    # 1. 验证 FastMCP 全部 15 个工具注册完整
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
        "pdms_get_elements_snapshot",
        "pdms_export_spec",
        "pdms_export_rvm",
        "pdms_getwork",
        "pdms_run_command",
        "pdms_run_macro",
    }
    assert set(tool_names) == expected, f"Mismatch tools: {set(tool_names) ^ expected}"

    # 验证默认模式为可读写（PDMS_READONLY 未显式设置时为 False）
    assert srv.PDMS_READONLY is False, "Expected default PDMS_READONLY to be False (read-write)"

    # 2. 启动本地 Mock Bridge 测试端到端调用
    httpd = http.server.HTTPServer(("127.0.0.1", 0), MockPdmsBridgeHandler)
    port = httpd.server_address[1]
    t = threading.Thread(target=httpd.serve_forever, daemon=True)
    t.start()
    srv.PDMS_BRIDGE_URL = f"http://127.0.0.1:{port}"
    try:
        # 2.1 健康检查与版本/只读状态回显
        h_obj = _extract_json(await srv.mcp.call_tool("pdms_health", {}))
        assert h_obj["ok"] is True and h_obj["project"] == "SAM"
        assert h_obj["server_version"] == "0.3.0" and h_obj["readonly"] is False
        assert "elements_snapshot" in h_obj["capabilities"] and "getwork" in h_obj["capabilities"]
        print("[OK] pdms_health:", h_obj["version"], "readonly=", h_obj["readonly"])

        # 2.2 CE / Element 子节点截断与防上下文溢出提示
        ce_obj = _extract_json(await srv.mcp.call_tool("pdms_get_ce", {"include_children": True, "children_limit": 5}))
        assert ce_obj["ok"] is True
        assert len(ce_obj["element"]["children"]) == 5
        assert ce_obj["element"]["children_truncated"] is True
        assert "children_hint" in ce_obj["element"]
        print("[OK] pdms_get_ce children_limit guardrail verified.")

        el_obj = _extract_json(
            await srv.mcp.call_tool("pdms_get_element", {"target": "/SITE-TEST", "children_limit": 4})
        )
        assert el_obj["ok"] is True and len(el_obj["element"]["children"]) == 4 and el_obj["element"]["children_truncated"] is True

        # 2.3 层级树截断提示
        hi_obj = _extract_json(await srv.mcp.call_tool("pdms_get_hierarchy", {"target": "/SITE-TEST"}))
        assert hi_obj["ok"] is True and hi_obj["truncated"] is True and "hint" in hi_obj

        # 2.4 Schema 规则查询
        s_obj = _extract_json(await srv.mcp.call_tool("pdms_get_schema_rules", {"type_name": "SUBS"}))
        assert "BOX" in s_obj["valid_member_types"]
        print("[OK] pdms_get_schema_rules(SUBS):", s_obj["valid_member_types"])

        # 2.5 默认可读写验证：pdms_set_ce / pdms_run_command / pdms_run_macro 均直接放行
        set_obj = _extract_json(await srv.mcp.call_tool("pdms_set_ce", {"target": "/ZONE-TEST"}))
        assert set_obj["ok"] is True

        ok_cmd = _extract_json(await srv.mcp.call_tool("pdms_run_command", {"command": "Q POS"}))
        assert ok_cmd["ok"] is True

        m_obj = _extract_json(
            await srv.mcp.call_tool(
                "pdms_run_macro", {"macro_content": "NEW ZONE /T\nEND\n", "target_ce": "/SITE-TEST"}
            )
        )
        assert m_obj["ok"] is True
        print("[OK] Default read-write mode verified (set_ce / run_command / run_macro).")

        # 2.6 高危指令默认拦截 + allow_destructive=True 放行
        blk_del = _extract_json(await srv.mcp.call_tool("pdms_run_command", {"command": "DELETE ZONE"}))
        assert blk_del["ok"] is False and blk_del["error_code"] == "BLOCKED_DESTRUCTIVE"
        blk_sw = _extract_json(await srv.mcp.call_tool("pdms_run_command", {"command": "SAVEWORK"}))
        assert blk_sw["ok"] is False and blk_sw["error_code"] == "BLOCKED_DESTRUCTIVE"
        allow_sw = _extract_json(
            await srv.mcp.call_tool("pdms_run_command", {"command": "SAVEWORK", "allow_destructive": True})
        )
        assert allow_sw["ok"] is True
        print("[OK] Destructive command guardrail verified.")

        # 2.7 高速批查 + 五专业属性 + 截断提示
        bq_obj = _extract_json(await srv.mcp.call_tool("pdms_batch_query", {"target": "/SITE-TEST"}))
        assert bq_obj["ok"] is True and bq_obj["node_count"] == 2
        assert bq_obj["nodes"][1]["attributes"]["DTXR"] == "GATE VALVE DN100 PN16"
        assert "hint" in bq_obj
        print("[OK] pdms_batch_query:", bq_obj["node_count"], "nodes")

        # 2.8 v0.3.0 世界坐标与真实 P-Points 结构化快照
        snap_obj = _extract_json(
            await srv.mcp.call_tool(
                "pdms_get_elements_snapshot",
                {"targets": ["=100/2"], "include_children": False, "include_ancestors": True},
            )
        )
        assert snap_obj["ok"] is True and snap_obj["count"] == 1
        snap0 = snap_obj["snapshots"][0]
        assert snap0["world_pos"] == [1000.0, 2000.0, 3000.0]
        assert snap0["apos_world"] == [850.0, 2000.0, 3000.0]
        assert snap0["ldir_world"] == [1.0, 0.0, 0.0]
        assert snap0["attributes"]["MTXX"] == "SS304"
        print("[OK] pdms_get_elements_snapshot verified.")

        # 2.9 升级版等级库导出（DTXR/MTXX/PARA）
        sp_obj = _extract_json(await srv.mcp.call_tool("pdms_export_spec", {"spec_names": ["/A1A"]}))
        assert sp_obj["ok"] is True and sp_obj["spec_count"] == 1
        sp_item = sp_obj["specs"][0]["items"][0]
        assert sp_item["dtxr"] == "90 DEG LR ELBOW DN100" and sp_item["mtxx"] == "SS304" and sp_item["para"] == "100 114.3 152"
        print("[OK] pdms_export_spec (DTXR/MTXX/PARA) verified.")

        # 2.10 RVM 导出及空文件提示
        rvm_obj = _extract_json(
            await srv.mcp.call_tool("pdms_export_rvm", {"targets": ["/SITE-TEST"], "output_path": "C:\\TEMP\\t.rvm"})
        )
        assert rvm_obj["ok"] is True and rvm_obj["size_bytes"] == 40960
        empty_rvm = _extract_json(
            await srv.mcp.call_tool("pdms_export_rvm", {"targets": ["/SITE-TEST"], "output_path": "C:\\TEMP\\empty.rvm"})
        )
        assert empty_rvm["ok"] is False and "hint" in empty_rvm
        print("[OK] pdms_export_rvm verified.")

        # 2.11 v0.3.0 团队协同 GetWork 刷新
        gw_obj = _extract_json(await srv.mcp.call_tool("pdms_getwork", {"force": False}))
        assert gw_obj["ok"] is True and gw_obj["did_getwork"] is True and len(gw_obj["updated_dbs"]) == 1
        print("[OK] pdms_getwork verified.")

        # 2.12 验证开启 PDMS_READONLY=1 时硬拦截全部 3 个写工具，同时放行只读工具（含新工具）
        prev_ro = srv.PDMS_READONLY
        srv.PDMS_READONLY = True
        try:
            ro_health = _extract_json(await srv.mcp.call_tool("pdms_health", {}))
            assert ro_health["readonly"] is True
            for write_tool, write_args in [
                ("pdms_set_ce", {"target": "/ZONE-TEST"}),
                ("pdms_run_command", {"command": "Q CE"}),
                ("pdms_run_macro", {"macro_content": "Q CE\n"}),
            ]:
                ro_blk = _extract_json(await srv.mcp.call_tool(write_tool, write_args))
                assert ro_blk["ok"] is False and ro_blk["error_code"] == "PDMS_READONLY_LOCKED", f"Failed lock on {write_tool}"

            ro_snap = _extract_json(await srv.mcp.call_tool("pdms_get_elements_snapshot", {"targets": ["=100/2"]}))
            assert ro_snap["ok"] is True and ro_snap["count"] == 1
            ro_gw = _extract_json(await srv.mcp.call_tool("pdms_getwork", {}))
            assert ro_gw["ok"] is True
            print("[OK] PDMS_READONLY=1 global lock verified across all write & read-only tools.")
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
