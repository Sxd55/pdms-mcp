# PDMS-MCP：让 AI 助手直接读写与操控 AVEVA PDMS 12.0.SP6

[English](README_EN.md) | 简体中文

**PDMS-MCP** 是一个开源、轻量、零重型依赖的 **AVEVA PDMS 12.0.SP6** 模型上下文协议（[Model Context Protocol](https://modelcontextprotocol.io/)）桥接工具。它通过在 PDMS 进程内挂载一个 C# `.NET 3.5 (x86)` CAF 插件，让 **Antigravity、Claude Desktop、Cursor** 等 AI 助手能够直接连接本机运行的 PDMS 会话并实时完成：

- 👀 **看懂模型与真实工程属性（v0.3.0 升级）**：读取当前选中构件（`CE`）、浏览模型树、搜索构件，按专业精确采集管道/管件/支路/设备/管口/型钢/土建的真实工程属性（`DTXR`、`STYP`、`MTXX`、`SKEY`、`PARA`、`WVOL`、`HREF/TREF/CREF` 等，自动过滤无意义的 `unset`/`Nulref`）；
- 🧭 **世界坐标系精确快照与真实 P-Points（v0.3.0 新增）**：新增 `pdms_get_elements_snapshot`，基于 `Aveva.Pdms.Geometry` 原生 API 返回精确世界坐标 `world_pos`、3×3 世界旋转轴 `world_axes` 及真实端面 P-Points 坐标与方向（`HPOS/TPOS/HDIR/TDIR`、`APOS/LPOS/ADIR/LDIR/P3`、`NOZZ P1`、`SCTN POSS/POSE`），零推算误差；
- 📦 **高速等级库抽取、无损 `.rvm` 导出与团队协同刷新（v0.3.0 升级）**：
  - `pdms_export_spec` 升级直读 `DTXR/MTXX/STYP/SKEY/PARA/CATREF/DETREF`；
  - `pdms_export_rvm` 修复 PDMS 12 原生导出 0 字节缺陷，内置二进制编码与 `REPRE LEVEL 6` 高精度设置，可供 Navisworks、Blender 等外部工具导入；
  - 新增 `pdms_getwork`，检测团队设计库新提交并按需执行 `MDB.GetWork()`；
- 📐 **先查规则再动手**：调用 `pdms_get_schema_rules` 读取当前数据库合法的 `MemberTypes` / `OwnerTypes`，避免 `(2,851)` 等层级非法报错；
- 🛠️ **默认可读写 + 双重安全锁**：开箱即支持读写与 `.mac` 宏闭环执行，同时内置两道安全防线：
  1. **高危关键字默认拦截**：始终拦截 `DELETE`、`DEL`、`SAVEWORK`、`QUIT`、`FINISH`、`EXIT`、`UNCLAIM ALL`，必须显式传入 `allow_destructive=true` 才放行；
  2. **可选全局只读硬锁（`PDMS_READONLY=1`）**：默认 `PDMS_READONLY=0`（可读写）；当连接生产项目仅需查看/审查时，设为 `1` 即可在 Python 侧硬拦截 `pdms_set_ce`、`pdms_run_command` 与 `pdms_run_macro`。

---

## 工作原理

PDMS 底层数据库（Dabacon）为封闭二进制格式且内核为单线程，因此本项目采用 **“外部 Python MCP + 进程内 C# 插件”** 的轻量双层桥接架构（Python 侧仅依赖官方 `mcp>=1.0.0`）：

```text
Antigravity / Claude / Cursor (AI 客户端)
   │  标准 MCP 协议 (stdio JSON-RPC)
   ▼
server/pdms_mcp_server.py (Python 3.10+, 官方 mcp FastMCP, 15 个内置工具)
   │  本机 HTTP/1.1 (http://127.0.0.1:18500，强制直连绕过系统代理)
   ▼
PdmsMcpAddin.dll (PDMS 12.0.SP6 进程内插件, .NET Framework 3.5 / x86)
   │  WinForms Control.BeginInvoke 排队切回 PDMS 主 UI 线程
   ├─▶ Aveva.Pdms.Database.dll   (DbElement / MDB / Project / Schema / GetWork)
   ├─▶ Aveva.Pdms.Geometry.dll   (精确世界坐标 Position / 3x3 Orientation / Direction)
   └─▶ Aveva.Pdms.Utilities.dll  (Command.CreateCommand().RunInPdms() 执行与报错捕获)
```

### 架构亮点
1. **免管理员权限**：使用 `TcpListener(127.0.0.1)`，不需要为 `HttpListener` 配置管理员 `netsh` URL ACL 权限。
2. **严格匹配 12.0.SP6 运行时**：PDMS 12.0.SP6 基于 `CLR v2.0.50727`（`.NET Framework 3.5`, `x86`），直接使用 Windows 自带 `csc.exe` 编译，**不需要安装 Visual Studio**，零第三方 NuGet 依赖。
3. **自动规避空格路径坑**：批量执行 `.mac` 宏或导出 `.rvm` 时自动转换 **Windows 8.3 短路径**，避免路径含空格触发 `(44,33) FNF:File not found`。
4. **LLM 上下文防爆保护（v0.3.0 新增）**：`pdms_get_ce` / `pdms_get_element` 支持 `children_limit`（默认 `50`，上限 `500`）；大节点、层级树、批查、快照与等级库触发截断时会自动附带引导提示，防止单次返回撑爆大模型上下文窗口。

---

## 环境要求

- **操作系统**：Windows 10 / 11（64 位或 32 位）
- **PDMS 版本**：AVEVA PDMS **12.0.SP6**（已测试 `Design` 模块）
- **Windows 组件**：已启用 **.NET Framework 3.5**（包含 `C:\Windows\Microsoft.NET\Framework\v3.5\csc.exe`，如未启用可在“启用或关闭 Windows 功能”中勾选）
- **Python 环境**：Python **3.10+**

---

## 保姆级安装与使用指南（4 步搞定）

### 第 1 步：下载代码并安装 Python 依赖

```powershell
git clone https://github.com/Sxd55/pdms-mcp.git
cd pdms-mcp
pip install -r requirements.txt
```

### 第 2 步：编译并安装 PDMS 插件

> **注意**：安装或升级插件前请**先关闭正在运行的 AVEVA PDMS Design**（否则旧版 DLL 会被进程锁定）。

在 PowerShell 中运行一键安装脚本（会自动搜索 PDMS 12.0.SP6 安装目录、编译生成 `dist\PdmsMcpAddin.dll`、备份 `DesignAddins.xml` 并注册插件）：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install_addin.ps1
```

如果您的 PDMS 安装在自定义路径，可通过 `-PdmsDir` 参数显式指定：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install_addin.ps1 -PdmsDir "E:\Custom\AVEVA\Plant\PDMS12.0.SP6"
```

*(如果您从 GitHub Releases 下载了预编译的 `PdmsMcpAddin.dll`，只需将其放入 `dist\PdmsMcpAddin.dll` 再执行上述安装脚本即可；若需从源码强制重编请加 `-Rebuild`。)*

### 第 3 步：启动 PDMS 并验证本地连接

1. 正常打开 **AVEVA PDMS 12.0.SP6** 并进入 **Design** 模块（打开任意项目）。
2. 在终端执行纯只读实连检测：

```powershell
python .\server\test_mcp_server.py --live
```

看到类似如下输出即表示插件加载与通信完全成功：

```json
{
  "ok": true,
  "addin": "PdmsMcpAddin",
  "version": "0.3.0",
  "clr": "2.0.50727.9188",
  "capabilities": [
    "batch_query",
    "export_spec",
    "export_rvm",
    "elements_snapshot",
    "getwork",
    "rich_engineering_attrs",
    "real_ppoints",
    "spec_dtxr_mtxx"
  ],
  "project": "YOUR_PROJECT",
  "user": "YOUR_USER",
  "mdb": "ALL",
  "ce": {
    "type": "SITE",
    "name": "/YOUR-SITE",
    "refno": "=16388/1"
  }
}
```

### 第 4 步：接入 AI 客户端

将以下配置加入您的 AI 客户端 MCP 配置文件（请将 `<path-to-pdms-mcp>` 替换为您的实际仓库路径，注意 Windows 路径反斜杠需要双写 `\\`）：

#### Antigravity（编辑 `C:\Users\<你的用户名>\.gemini\config\mcp_config.json`）

```json
{
  "mcpServers": {
    "pdms-12-sp6": {
      "command": "python",
      "args": [
        "<path-to-pdms-mcp>\\server\\pdms_mcp_server.py"
      ],
      "env": {
        "PDMS_MCP_URL": "http://127.0.0.1:18500",
        "PDMS_READONLY": "0",
        "PYTHONUTF8": "1"
      }
    }
  }
}
```

> **安全锁与配置说明**：
> - **默认可读写（`"PDMS_READONLY": "0"` 或省略该项）**：可直接查询并执行常规建模命令/宏；`DELETE`、`SAVEWORK`、`QUIT`、`FINISH`、`EXIT`、`UNCLAIM ALL` 仍受内置高危安全锁默认拦截。
> - **开启生产库全局只读锁**：若只想让 AI 审查或导出生产项目模型、禁止任何写操作，只需把 `"PDMS_READONLY"` 改为 `"1"` 即可在 Python 端彻底硬拦截 `pdms_set_ce`、`pdms_run_command` 和 `pdms_run_macro`。
> - **多 Python 环境提示**：若本机安装了多个 Python，建议把 `"command"` 写为真实 `python.exe` 绝对路径（通过 `python -c "import sys; print(sys.executable)"` 查看）。

#### Claude Desktop / Cursor
配置结构与上面完全一致，添加到对应的 `claude_desktop_config.json` 或 `.cursor/mcp.json` 中即可。

---

## 内置 15 个 MCP 工具一览

| 工具名 | 类型 | 说明 |
| :--- | :---: | :--- |
| `pdms_health` | 只读 | 检查桥接在线状态、插件/服务端版本、能力列表、读写锁状态、项目名、用户名、MDB 与当前 `CE` |
| `pdms_get_ce` | 只读 | 获取当前选中构件（`CE`）详情、常用工程属性、合法子类型与直接子成员（支持 `children_limit` 防溢出） |
| `pdms_set_ce` | 导航 | 切换当前 `CE`（支持全名 `/SITE-01`、引用号 `=123/456` 或 `WORLD`；受 `PDMS_READONLY` 管控） |
| `pdms_get_element` | 只读 | 查询任意指定构件的详情（不改变当前 `CE`，支持 `children_limit` 防溢出） |
| `pdms_get_hierarchy` | 只读 | 递归获取模型层级树（`max_depth` 上限 8，`max_nodes` 上限 5,000） |
| `pdms_get_attributes` | 只读 | 精确读取指定属性列表（如 `POS`、`ORI`、`DTXR`、`MTXX`、`PARA`），或 `all_valid=true` 读全量非空属性 |
| `pdms_search_elements` | 只读 | 在指定根节点下按元素类型（如 `PIPE`/`EQUI`/`VALV`/`WALL`/`BOX`）或名称关键字搜索 |
| `pdms_get_schema_rules` | 只读 | 查询某元素类型的合法子类型与合法父级类型，建模前避免 `(2,851)` 报错 |
| `pdms_batch_query` | 只读高速 | 单次请求 BFS 批量拉取子树节点与按专业筛选的五专业真实工程属性（默认 500 节点，上限 5,000） |
| **`pdms_get_elements_snapshot`** *(v0.3.0)* | **只读高速** | 返回精确世界坐标 `world_pos`、3×3 世界旋转轴 `world_axes`、真实 P-Points（`HPOS/TPOS/HDIR/TDIR`、`APOS/LPOS/ADIR/LDIR/P3`、`P1`、`POSS/POSE`）、全专业属性、祖先链与有序 `member_refnos` |
| `pdms_export_spec` *(v0.3.0 升级)* | 只读高速 | 直接通过 `.NET` API 遍历 Catalogue/SPEC 提取真实等级库 JSON（含 `DTXR/MTXX/STYP/SKEY/PARA/CATREF/DETREF`） |
| `pdms_export_rvm` *(v0.3.0 修复)* | 只读导出 | 带目标白名单校验、二进制编码与 `REPRE LEVEL 6` 的外部 `.rvm` 模型无损导出并自动恢复原 `CE`（零数据库写入） |
| **`pdms_getwork`** *(v0.3.0)* | **只读协同** | 检测当前 MDB 各设计库是否有团队新提交（`LatestSession > CurrentSession`），有更新或 `force=true` 时执行 `MDB.GetWork()` |
| `pdms_run_command` | 执行 | 执行单条 PDMS/PML 指令，返回结果与精确 PDMS 错误号/原文（受 `PDMS_READONLY` 与高危拦截保护） |
| `pdms_run_macro` | 执行 | 批量执行多行 `.mac` 宏脚本，支持自动定位 `target_ce`（受 `PDMS_READONLY` 与高危拦截保护） |

---

## 对话使用示例

连上以后，您可以直接用自然语言指挥 AI：

- **摸底项目结构**：“告诉我当前 PDMS 项目都有哪些 `SITE` 和 `ZONE`？”
- **读取真实工程参数与管口坐标**：“读取我当前选中管道分支的快照，列出每个阀门的材质（`MTXX`）、规格描述（`DTXR`）以及管口世界坐标与朝向。”
- **团队协同刷新**：“检查一下当前项目设计库有没有同事的新提交，有的话帮我 `GetWork` 刷新。”
- **导出模型给外部软件**：“把 `/SITE-EQUIP` 和 `/SITE-PIPE` 导出为 `D:\export\unit01.rvm`，让我导入 Navisworks / Blender 查看。”
- **先校验规则再建模**：“先查一下在 `STRU` 下建墙体应该用 `PANE` 还是 `BOX`，确认无误后在 `/SITE-CIVIL` 里建一面 6m×3m×0.2m 的墙。”

---

## 常见问题（FAQ）

1. **`test_mcp_server.py --live` 提示连不上 `127.0.0.1:18500`？**
   - 确认 PDMS 12.0.SP6 的 **Design** 模块已启动；
   - 查看插件日志 `%TEMP%\pdms_mcp_addin.log` 确认是否出现 `PdmsMcpAddin started successfully`；
   - 打开 `DesignAddins.xml` 检查是否包含 `<string>PdmsMcpAddin</string>`。
2. **安装或升级时提示拒绝访问或文件被占用？**
   - 说明 `des.exe` 仍在运行，请完全退出 PDMS 后重试；若 PDMS 安装在 `C:\Program Files (x86)\...`，请使用管理员权限打开 PowerShell 执行安装。
3. **本机开了代理软件（如 Clash / V2Ray）会干扰连接吗？**
   - 不会。`pdms_mcp_server.py` 内部显式使用 `urllib.request.ProxyHandler({})` 强制直连回环地址。
4. **想更换监听端口怎么办？**
   - 同时设置系统环境变量 `PDMS_MCP_PORT=18501`（给 PDMS 插件读）和 MCP 配置中的 `"PDMS_MCP_URL": "http://127.0.0.1:18501"` 即可。
5. **如何完全卸载？**
   - 关闭 PDMS 后运行：
     ```powershell
     powershell -ExecutionPolicy Bypass -File .\scripts\uninstall_addin.ps1
     ```

---

## 本地测试与目录结构

```text
pdms-mcp/
├── addin/
│   ├── SimpleJson.cs          # 零依赖 JSON 编解码 (.NET 3.5)
│   ├── LocalHttpBridge.cs     # 基于 TcpListener(127.0.0.1) 的轻量 HTTP 服务
│   ├── PdmsService.cs         # PDMS Database / Geometry / CommandLine 核心封装
│   ├── PdmsMcpAddin.cs        # CAF IAddin 入口 + WinForms 主线程 Invoke 调度
│   └── build.ps1              # .NET 3.5 (x86) 一键编译脚本
├── server/
│   ├── pdms_mcp_server.py     # Python FastMCP stdio 服务端（15 个工具）
│   └── test_mcp_server.py     # Mock 自动化测试 + --live 实连测试
├── scripts/
│   ├── pdms_locate.ps1        # PDMS 安装目录自动探测辅助脚本
│   ├── install_addin.ps1      # 编译、备份并注册插件
│   └── uninstall_addin.ps1    # 卸载插件并清理配置
├── LICENSE                    # MIT License
├── pyproject.toml
├── requirements.txt
└── README.md
```

在未安装 PDMS 的机器上也可以运行 Mock 集成测试，一次性验证全部 15 个 MCP 工具、默认可读写模式与双重安全锁：

```powershell
python .\server\test_mcp_server.py
```

---

## 开源协议

本项目基于 [MIT License](LICENSE) 开源。欢迎提交 Issue 与 Pull Request！
