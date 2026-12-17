"""
AVEVA PDMS 12.0.SP6 MCP Server (FastMCP)
通过本地 HTTP 桥接与 PDMS 进程内的 PdmsMcpAddin.dll 通信，提供查询、架构校验、命令与宏执行能力。
"""

import json
import os
from typing import Any, Dict, List, Optional
import urllib.error
import urllib.request

try:
    from mcp.server.mcpserver import MCPServer as FastMCP
except ImportError:
    from mcp.server.fastmcp import FastMCP

PDMS_BRIDGE_URL = os.environ.get("PDMS_MCP_URL", "http://127.0.0.1:18500").rstrip("/")
PDMS_BRIDGE_TIMEOUT = float(os.environ.get("PDMS_MCP_TIMEOUT", "30"))
PDMS_READONLY = os.environ.get("PDMS_READONLY", "0").strip().lower() in ("1", "true", "yes", "on")
# 强制直连本机回环地址，避免被 Clash 等系统代理劫持 127.0.0.1 请求
_NO_PROXY_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


def _readonly_blocked(action: str) -> Dict[str, Any]:
    return {
        "ok": False,
        "readonly": True,
        "error_code": "PDMS_READONLY_LOCKED",
        "error": f"PDMS 只读保护锁已启用（PDMS_READONLY=1），已拦截写操作 '{action}'。",
    }

mcp = FastMCP(
    "pdms-12-sp6-mcp",
    instructions=(
        "用于连接本机运行的 AVEVA PDMS 12.0.SP6 Design 会话。"
        "建模前建议先调用 pdms_health、pdms_get_ce 和 pdms_get_schema_rules 确认当前层级与合法成员规则，"
        "再调用 pdms_run_command 或 pdms_run_macro 执行建模指令。"
    ),
)


def _call_bridge(method: str, path: str, payload: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """向 PDMS 进程内 LocalHttpBridge 发起 HTTP JSON 请求。"""
    url = f"{PDMS_BRIDGE_URL}{path}"
    data = None
    headers = {"Accept": "application/json"}
    if method.upper() == "POST":
        body_dict = payload if payload is not None else {}
        data = json.dumps(body_dict, ensure_ascii=False).encode("utf-8")
        headers["Content-Type"] = "application/json; charset=utf-8"

    req = urllib.request.Request(url, data=data, headers=headers, method=method.upper())
    try:
        with _NO_PROXY_OPENER.open(req, timeout=PDMS_BRIDGE_TIMEOUT) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
            return json.loads(raw)
    except urllib.error.HTTPError as exc:
        raw = exc.read().decode("utf-8", errors="replace")
        try:
            return json.loads(raw)
        except Exception:
            return {
                "ok": False,
                "error_code": f"HTTP_{exc.code}",
                "error": raw or str(exc),
            }
    except urllib.error.URLError as exc:
        return {
            "ok": False,
            "error_code": "BRIDGE_UNREACHABLE",
            "error": (
                f"无法连接到 PDMS 桥接服务 ({url}): {exc.reason}。"
                "请确认：1) 已运行 scripts/install_addin.ps1 安装插件；"
                "2) 已启动 AVEVA PDMS 12.0.SP6 Design 模块；"
                "3) 查看 %TEMP%\\pdms_mcp_addin.log 确认插件启动日志。"
            ),
        }
    except Exception as exc:
        return {
            "ok": False,
            "error_code": "CLIENT_ERROR",
            "error": str(exc),
        }


@mcp.tool()
def pdms_health() -> Dict[str, Any]:
    """检查 PDMS 12.0.SP6 连接状态，返回当前项目名、用户名、MDB 及当前选中元素（CE）。"""
    return _call_bridge("GET", "/health")


@mcp.tool()
def pdms_get_ce(include_children: bool = True) -> Dict[str, Any]:
    """读取当前选中元素（CE）的详细信息，包含类型、名称、引用号、父节点、常用属性、合法子类型与直接子成员。"""
    return _call_bridge("POST", "/api/ce", {"include_children": include_children})


@mcp.tool()
def pdms_set_ce(target: str) -> Dict[str, Any]:
    """切换 PDMS 当前选中元素（CE）。target 可为元素全名（如 /SITE-01）、引用号（如 =1234/5678）或 WORLD。"""
    if PDMS_READONLY:
        return _readonly_blocked("pdms_set_ce")
    return _call_bridge("POST", "/api/set_ce", {"target": target})


@mcp.tool()
def pdms_get_element(target: str = "CE", include_children: bool = True) -> Dict[str, Any]:
    """查询指定元素的详细信息（不改变当前 CE）。target 支持名称、引用号、CE 或 WORLD。"""
    return _call_bridge("POST", "/api/element", {"target": target, "include_children": include_children})


@mcp.tool()
def pdms_get_hierarchy(target: str = "CE", max_depth: int = 3, max_nodes: int = 200) -> Dict[str, Any]:
    """递归获取指定节点下的模型层级树（max_depth 上限 8，max_nodes 上限 1000）。"""
    return _call_bridge(
        "POST",
        "/api/hierarchy",
        {"target": target, "max_depth": max_depth, "max_nodes": max_nodes},
    )


@mcp.tool()
def pdms_get_attributes(
    target: str = "CE",
    attributes: Optional[List[str]] = None,
    all_valid: bool = False,
) -> Dict[str, Any]:
    """
    查询元素属性。
    - 传入 attributes（如 ["POS", "ORI", "XLEN", "YLEN", "ZLEN", "SPREF"]）可精确读取指定属性；
    - 不传 attributes 且 all_valid=True 时返回所有非空有效属性（最多 150 项）；
    - 默认返回常用几何与规格摘要属性。
    """
    payload: Dict[str, Any] = {"target": target, "all_valid": all_valid}
    if attributes:
        payload["attributes"] = attributes
    return _call_bridge("POST", "/api/attributes", payload)


@mcp.tool()
def pdms_search_elements(
    root: str = "WORLD",
    element_type: Optional[str] = None,
    name_contains: Optional[str] = None,
    limit: int = 50,
) -> Dict[str, Any]:
    """在指定根节点（默认 WORLD）下按元素类型（如 ZONE/STRU/PIPE/BOX/PANE）或名称关键字搜索元素。"""
    payload: Dict[str, Any] = {"root": root, "limit": limit}
    if element_type:
        payload["type"] = element_type
    if name_contains:
        payload["name_contains"] = name_contains
    return _call_bridge("POST", "/api/search", payload)


@mcp.tool()
def pdms_get_schema_rules(type_name: str) -> Dict[str, Any]:
    """
    查询当前 PDMS 数据库中指定元素类型（如 SUBS、SUBE、PANE、BOX、NBOX）的合法成员类型与合法父级类型。
    执行建模前调用此工具可避免 (2,851) 非法成员层级报错。
    """
    return _call_bridge("POST", "/api/schema", {"type_name": type_name})


@mcp.tool()
def pdms_batch_query(
    target: str = "CE",
    max_depth: int = 8,
    max_nodes: int = 2000,
    attributes: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """[v0.2.0 只读高速] 单次请求批量拉取整棵子树全部节点的坐标、管口拓扑与几何属性（零数据库写入）。"""
    payload: Dict[str, Any] = {"target": target, "max_depth": max_depth, "max_nodes": max_nodes}
    if attributes:
        payload["attributes"] = attributes
    return _call_bridge("POST", "/api/batch_query", payload)


@mcp.tool()
def pdms_export_spec(
    spec_names: Optional[List[str]] = None,
    max_items_per_spec: int = 2000,
) -> Dict[str, Any]:
    """[v0.2.0 只读高速] 直接通过 .NET API 遍历 Catalogue/SPEC 提取真实管道等级库参数（不执行 PML 宏）。"""
    payload: Dict[str, Any] = {"max_items_per_spec": max_items_per_spec}
    if spec_names:
        payload["spec_names"] = spec_names
    return _call_bridge("POST", "/api/export_spec", payload)


@mcp.tool()
def pdms_export_rvm(
    targets: List[str],
    output_path: str,
    autocolour: bool = True,
) -> Dict[str, Any]:
    """[v0.2.0 只读导出] 将指定节点列表导出为外部 .rvm 文件供 POV 等三维工具编译使用（零数据库写入）。"""
    return _call_bridge(
        "POST",
        "/api/export_rvm",
        {"targets": targets, "output_path": output_path, "autocolour": autocolour},
    )


@mcp.tool()
def pdms_run_command(command: str, allow_destructive: bool = False) -> Dict[str, Any]:
    """
    在 PDMS 12.0.SP6 中执行单条命令行/PML 指令，返回执行状态、结果与精确 PDMS 报错信息。
    默认拦截 DELETE/SAVEWORK/QUIT/FINISH/EXIT/UNCLAIM ALL 等高危关键字；仅当明确确认后传 allow_destructive=True。
    """
    if PDMS_READONLY:
        return _readonly_blocked("pdms_run_command")
    return _call_bridge(
        "POST",
        "/api/run_command",
        {"command": command, "allow_destructive": allow_destructive},
    )


@mcp.tool()
def pdms_run_macro(
    macro_content: str,
    target_ce: Optional[str] = None,
    allow_destructive: bool = False,
) -> Dict[str, Any]:
    """
    执行多行 PDMS 宏指令：自动写入无空格 8.3 短路径临时 .mac 文件并通过 $M 执行，执行完毕自动清理临时文件。
    可传 target_ce（如目标 SITE 名称）在执行前自动定位 CE。
    """
    if PDMS_READONLY:
        return _readonly_blocked("pdms_run_macro")
    payload: Dict[str, Any] = {
        "macro_content": macro_content,
        "allow_destructive": allow_destructive,
    }
    if target_ce:
        payload["target_ce"] = target_ce
    return _call_bridge("POST", "/api/run_macro", payload)


if __name__ == "__main__":
    mcp.run()
