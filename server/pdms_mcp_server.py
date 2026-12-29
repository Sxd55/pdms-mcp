"""
AVEVA PDMS 12.0.SP6 MCP Server (FastMCP) v0.3.0
通过本地 HTTP 桥接与 PDMS 进程内的 PdmsMcpAddin.dll 通信，提供查询、世界位姿快照、
规格等级库读取、.rvm 导出、协同同步、架构校验及受保护的命令/宏执行能力。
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

SERVER_VERSION = "0.3.0"
PDMS_BRIDGE_URL = os.environ.get("PDMS_MCP_URL", "http://127.0.0.1:18500").rstrip("/")
PDMS_BRIDGE_TIMEOUT = float(os.environ.get("PDMS_MCP_TIMEOUT", "30"))
# 默认可读写（PDMS_READONLY=0）；如需在生产库开启全局只读硬锁，设置环境变量 PDMS_READONLY=1
PDMS_READONLY = os.environ.get("PDMS_READONLY", "0").strip().lower() in ("1", "true", "yes", "on")
# 强制直连本机回环地址，避免被系统代理软件劫持 127.0.0.1 请求
_NO_PROXY_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


def _readonly_blocked(action: str) -> Dict[str, Any]:
    return {
        "ok": False,
        "readonly": True,
        "error_code": "PDMS_READONLY_LOCKED",
        "error": (
            f"PDMS 只读保护锁已启用（PDMS_READONLY=1），已拦截写操作 '{action}'。"
            "如需允许写入，请在 MCP 客户端环境变量中移除 PDMS_READONLY 或将其设为 0。"
        ),
    }


def _apply_children_guardrail(res: Dict[str, Any], children_limit: int) -> Dict[str, Any]:
    """确保子成员列表不超过 children_limit，并在发生截断时给出防上下文溢出提示。"""
    el = res.get("element")
    if not isinstance(el, dict):
        return res
    children = el.get("children")
    if isinstance(children, list):
        total = el.get("children_total")
        if not isinstance(total, int):
            total = len(children)
            el["children_total"] = total
        if len(children) > children_limit:
            el["children"] = children[:children_limit]
            el["children_truncated"] = True
        elif total > len(children):
            el["children_truncated"] = True
        else:
            el.setdefault("children_truncated", False)
        if el.get("children_truncated"):
            el["children_hint"] = (
                f"子成员已截断为前 {len(el['children'])} / {total} 项以防止上下文溢出；"
                "建议调用 pdms_search_elements 按类型/关键字过滤，或提高 children_limit 参数。"
            )
    return res


mcp = FastMCP(
    "pdms-12-sp6-mcp",
    instructions=(
        "用于连接本机运行的 AVEVA PDMS 12.0.SP6 Design 会话（默认支持读写，若设置 PDMS_READONLY=1 则切换为全局只读锁）。"
        "查询结构、世界坐标或真实管件/管口 P-Points 时优先使用只读工具（pdms_health、pdms_get_ce、pdms_get_hierarchy、"
        "pdms_batch_query、pdms_get_elements_snapshot、pdms_export_spec）；"
        "执行建模前建议先调用 pdms_get_schema_rules 确认合法父子层级规则，再使用 pdms_run_command 或 pdms_run_macro。"
    ),
)


def _call_bridge(
    method: str,
    path: str,
    payload: Optional[Dict[str, Any]] = None,
    timeout_sec: Optional[float] = None,
) -> Dict[str, Any]:
    """向 PDMS 进程内 LocalHttpBridge 发起 HTTP JSON 请求。"""
    url = f"{PDMS_BRIDGE_URL}{path}"
    data = None
    headers = {"Accept": "application/json"}
    if method.upper() == "POST":
        body_dict = payload if payload is not None else {}
        data = json.dumps(body_dict, ensure_ascii=False).encode("utf-8")
        headers["Content-Type"] = "application/json; charset=utf-8"

    req = urllib.request.Request(url, data=data, headers=headers, method=method.upper())
    effective_timeout = max(PDMS_BRIDGE_TIMEOUT, timeout_sec) if timeout_sec else PDMS_BRIDGE_TIMEOUT
    try:
        with _NO_PROXY_OPENER.open(req, timeout=effective_timeout) as resp:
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
    """检查 PDMS 12.0.SP6 连接状态，返回插件版本、能力列表、读写锁模式、项目名、用户名、MDB 及当前选中元素（CE）。"""
    res = _call_bridge("GET", "/health")
    if isinstance(res, dict):
        res["server_version"] = SERVER_VERSION
        res["readonly"] = PDMS_READONLY
    return res


@mcp.tool()
def pdms_get_ce(include_children: bool = True, children_limit: int = 50) -> Dict[str, Any]:
    """
    读取当前选中元素（CE）的详细信息，包含类型、名称、引用号、父节点、常用工程属性、合法子类型与直接子成员。
    children_limit 默认 50（上限 500），防止大节点子成员过多撑爆上下文。
    """
    lim = max(1, min(int(children_limit), 500))
    res = _call_bridge("POST", "/api/ce", {"include_children": include_children, "children_limit": lim})
    if res.get("ok") and include_children:
        return _apply_children_guardrail(res, lim)
    return res


@mcp.tool()
def pdms_set_ce(target: str) -> Dict[str, Any]:
    """切换 PDMS 当前选中元素（CE）。target 可为元素全名（如 /SITE-01）、引用号（如 =1234/5678）或 WORLD。受 PDMS_READONLY 管控。"""
    if PDMS_READONLY:
        return _readonly_blocked("pdms_set_ce")
    return _call_bridge("POST", "/api/set_ce", {"target": target})


@mcp.tool()
def pdms_get_element(
    target: str = "CE",
    include_children: bool = True,
    children_limit: int = 50,
) -> Dict[str, Any]:
    """
    查询指定元素的详细信息（不改变当前 CE）。target 支持名称、引用号、CE 或 WORLD。
    children_limit 默认 50（上限 500），防止大节点子成员过多撑爆上下文。
    """
    lim = max(1, min(int(children_limit), 500))
    res = _call_bridge(
        "POST",
        "/api/element",
        {"target": target, "include_children": include_children, "children_limit": lim},
    )
    if res.get("ok") and include_children:
        return _apply_children_guardrail(res, lim)
    return res


@mcp.tool()
def pdms_get_hierarchy(target: str = "CE", max_depth: int = 3, max_nodes: int = 200) -> Dict[str, Any]:
    """递归获取指定节点下的模型层级树（max_depth 上限 8，max_nodes 上限 5000）。"""
    res = _call_bridge(
        "POST",
        "/api/hierarchy",
        {"target": target, "max_depth": max_depth, "max_nodes": max_nodes},
    )
    if res.get("ok") and res.get("truncated"):
        res["hint"] = (
            "层级树已达到 max_nodes 上限并截断；建议缩小 target 范围（如指定 ZONE/PIPE/STRU）或降低 max_depth。"
        )
    return res


@mcp.tool()
def pdms_get_attributes(
    target: str = "CE",
    attributes: Optional[List[str]] = None,
    all_valid: bool = False,
) -> Dict[str, Any]:
    """
    查询元素属性。
    - 传入 attributes（如 ["POS", "ORI", "DTXR", "MTXX", "PARA", "SPREF"]）可精确读取指定属性；
    - 不传 attributes 且 all_valid=True 时返回所有非空有效属性（最多 150 项）；
    - 默认返回常用几何与工程规格摘要属性。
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
    """在指定根节点（默认 WORLD）下按元素类型（如 ZONE/STRU/PIPE/EQUI/VALV/BOX/PANE）或名称关键字搜索元素。"""
    payload: Dict[str, Any] = {"root": root, "limit": limit}
    if element_type:
        payload["type"] = element_type
    if name_contains:
        payload["name_contains"] = name_contains
    res = _call_bridge("POST", "/api/search", payload)
    if res.get("ok") and res.get("truncated"):
        res["hint"] = "搜索结果已达上限并截断；建议缩小 root 根节点或补充 element_type / name_contains 过滤条件。"
    return res


@mcp.tool()
def pdms_get_schema_rules(type_name: str) -> Dict[str, Any]:
    """
    查询当前 PDMS 数据库中指定元素类型（如 SUBS、SUBE、PANE、BOX、NBOX、BRAN）的合法成员类型与合法父级类型。
    执行建模前调用此工具可避免 (2,851) 非法成员层级报错。
    """
    return _call_bridge("POST", "/api/schema", {"type_name": type_name})


@mcp.tool()
def pdms_batch_query(
    target: str = "CE",
    max_depth: int = 8,
    max_nodes: int = 500,
    attributes: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """
    [只读高速] 单次请求批量拉取整棵子树节点的层级关系与五专业真实工程属性（DTXR/STYP/MTXX/PARA/WVOL/HREF/TREF/CREF 等，零数据库写入）。
    默认 max_nodes=500（上限 5000）以防撑爆上下文；如需拉取更大子树可显式提高 max_nodes。
    """
    payload: Dict[str, Any] = {"target": target, "max_depth": max_depth, "max_nodes": max_nodes}
    if attributes:
        payload["attributes"] = attributes
    res = _call_bridge("POST", "/api/batch_query", payload, timeout_sec=60.0)
    if res.get("ok") and res.get("truncated"):
        res["hint"] = (
            "批量查询已达到 max_nodes 上限并截断；建议按 ZONE/PIPE/EQUI 分批拉取，或显式提高 max_nodes（最高 5000）。"
        )
    return res


@mcp.tool()
def pdms_get_elements_snapshot(
    targets: Optional[List[str]] = None,
    include_children: bool = False,
    include_ancestors: bool = True,
    max_nodes: int = 200,
) -> Dict[str, Any]:
    """
    [v0.3.0 只读高速] 获取目标节点（不传则取 CE）的结构化世界坐标系快照：
    包含精确世界坐标 world_pos、3x3 世界旋转轴 world_axes、真实 P-Points 端面坐标与方向
    （BRAN 的 HPOS/TPOS/HDIR/TDIR、管件的 APOS/LPOS/ADIR/LDIR/P3、NOZZ 的 P1、型钢的 POSS/POSE）、
    按专业筛选的真实工程属性（DTXR/STYP/MTXX/WVOL/PARA 等）、可选祖先链与有序子成员 RefNo 列表。
    """
    payload: Dict[str, Any] = {
        "include_children": include_children,
        "include_ancestors": include_ancestors,
        "max_nodes": max_nodes,
    }
    if targets:
        payload["targets"] = targets
    res = _call_bridge("POST", "/api/elements_snapshot", payload, timeout_sec=60.0)
    if res.get("ok") and res.get("truncated"):
        res["hint"] = (
            "快照节点数已达到 max_nodes 上限并截断；建议缩小 targets 范围、关闭 include_children，或分批拉取（上限 5000）。"
        )
    return res


@mcp.tool()
def pdms_export_spec(
    spec_names: Optional[List[str]] = None,
    max_items_per_spec: int = 500,
) -> Dict[str, Any]:
    """
    [只读高速] 直接通过 .NET API 遍历 Catalogue/SPEC 提取真实管道等级库参数（含 DTXR/MTXX/STYP/SKEY/PARA/CATREF/DETREF，不执行 PML 宏）。
    默认每个等级最多返回 500 项（上限 5000）；建议按需传入 spec_names 精准查询特定等级。
    """
    payload: Dict[str, Any] = {"max_items_per_spec": max_items_per_spec}
    if spec_names:
        payload["spec_names"] = spec_names
    res = _call_bridge("POST", "/api/export_spec", payload, timeout_sec=60.0)
    if res.get("ok") and isinstance(res.get("specs"), list):
        if any(isinstance(s, dict) and s.get("truncated") for s in res["specs"]):
            res["hint"] = "部分等级库条目已按 max_items_per_spec 截断；如需完整条目请显式传入 spec_names 并调高 max_items_per_spec（最高 5000）。"
    return res


@mcp.tool()
def pdms_export_rvm(
    targets: List[str],
    output_path: str,
    autocolour: bool = True,
) -> Dict[str, Any]:
    """
    [只读导出] 将指定节点列表无损导出为标准外部 .rvm 三维模型文件（可供 Navisworks、Blender 等外部工具导入，零数据库写入并自动恢复原 CE）。
    v0.3.0 插件已修复 PDMS 12 原生导出 0 字节问题并启用二进制编码与高精度 REPRE LEVEL 6。
    """
    res = _call_bridge(
        "POST",
        "/api/export_rvm",
        {"targets": targets, "output_path": output_path, "autocolour": autocolour},
        timeout_sec=95.0,
    )
    if not res.get("ok") and res.get("size_bytes") is not None and int(res.get("size_bytes", 0)) <= 64:
        res["hint"] = (
            "导出文件为空：请确认目标节点下包含可见三维几何体，并确保 PDMS 已加载 v0.3.0 及以上版本的 PdmsMcpAddin.dll。"
        )
    return res


@mcp.tool()
def pdms_getwork(force: bool = False) -> Dict[str, Any]:
    """
    [v0.3.0 只读协同] 检查当前 MDB 中设计库是否有团队其他成员的新提交（LatestSession > CurrentSession）。
    仅当检测到新会话或 force=True 时执行 MDB.GetWork() 刷新本地视图，不写入任何修改。
    """
    return _call_bridge("POST", "/api/getwork", {"force": force})


@mcp.tool()
def pdms_run_command(command: str, allow_destructive: bool = False) -> Dict[str, Any]:
    """
    在 PDMS 12.0.SP6 中执行单条命令行/PML 指令，返回执行状态、结果与精确 PDMS 报错信息。
    默认拦截 DELETE/SAVEWORK/QUIT/FINISH/EXIT/UNCLAIM ALL 等高危关键字；仅当明确确认后传 allow_destructive=True。
    受 PDMS_READONLY 环境变量管控（默认可读写，设为 1 时全局拦截）。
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
    受 PDMS_READONLY 环境变量管控（默认可读写，设为 1 时全局拦截）与高危指令默认拦截保护。
    """
    if PDMS_READONLY:
        return _readonly_blocked("pdms_run_macro")
    payload: Dict[str, Any] = {
        "macro_content": macro_content,
        "allow_destructive": allow_destructive,
    }
    if target_ce:
        payload["target_ce"] = target_ce
    return _call_bridge("POST", "/api/run_macro", payload, timeout_sec=60.0)


if __name__ == "__main__":
    mcp.run()
