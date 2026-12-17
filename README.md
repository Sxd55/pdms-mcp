# PDMS-MCP：让 AI 助手直接读写与操控 AVEVA PDMS 12.0.SP6

[English](README_EN.md) | 简体中文

**PDMS-MCP** 是一个开源的 **AVEVA PDMS 12.0.SP6** 模型上下文协议（[Model Context Protocol](https://modelcontextprotocol.io/)）桥接工具。它通过在 PDMS 进程内挂载一个轻量的 C# `.NET 3.5` 插件，让 **Antigravity、Claude Desktop、Cursor** 等 AI 编程/工程助手能够实时：

- 👀 **看懂模型**：读取当前选中构件（`CE`）、递归浏览 `SITE → ZONE → STRU/PIPE/EQUI` 模型树、搜索构件与读取全量几何/规格属性；
- 📐 **先查规则再动手**：直接查询当前数据库的合法父子层级（`MemberTypes` / `OwnerTypes`），从根源避免 `(2,851)` 等层级非法报错；
- 🛠️ **发指令并闭环纠错**：执行单条 PML/命令行指令或大段 `.mac` 宏脚本，并把成功状态或 PDMS 真实报错原文实时传回给 AI；
- 🚀 **高速批量导出（v0.2.0 新增，纯只读）**：支持单次请求批量拉取高达 `5,000` 个节点的层级、坐标、管口拓扑与几何尺寸（`pdms_batch_query`），直接通过 `.NET` 数据库 API 抽取 `SPEC/SPCO/CATA` 等级库（`pdms_export_spec`），以及安全无损导出外部 `.rvm` 文件（`pdms_export_rvm`）；
- 🛡️ **双重安全保护**：除默认拦截 `DELETE`、`SAVEWORK`、`QUIT`、`FINISH`、`EXIT`、`UNCLAIM ALL` 外，v0.2.0 新增 **`PDMS_READONLY=1` 全局只读保护锁**，可在接入生产项目时从源头硬拦截一切修改与宏执行。

---

## 工作原理

PDMS 底层数据库（Dabacon）为封闭二进制格式且内核为单线程，因此本项目采用 **“外部 Python MCP + 进程内 C# 插件”** 的双层桥接架构：

```text
Antigravity / Claude / Cursor (AI 客户端)
   │  标准 MCP 协议 (stdio JSON-RPC)
   ▼
server/pdms_mcp_server.py (Python 3.10+, 官方 mcp FastMCP)
   │  本机 HTTP/1.1 (http://127.0.0.1:18500，强制直连绕过系统代理)
   ▼
PdmsMcpAddin.dll (PDMS 12.0.SP6 进程内插件, .NET Framework 3.5 / x86)
   │  WinForms Control.BeginInvoke 排队切回 PDMS 主 UI 线程
   ├─▶ Aveva.Pdms.Database.dll   (DbElement / MDB / Project / Schema 查询)
   └─▶ Aveva.Pdms.Utilities.dll  (Command.CreateCommand().RunInPdms() 执行与报错捕获)
```

### 为什么这样设计？
1. **免管理员权限**：使用 `TcpListener(127.0.0.1)`，不需要给 `HttpListener` 配置管理员 `netsh` URL ACL 权限。
2. **严格匹配 12.0.SP6 运行时**：PDMS 12.0.SP6 基于 `CLR v2.0.50727`（`.NET Framework 3.5`, `x86`），插件直接使用 Windows 自带的 `csc.exe` 编译，**不需要安装 Visual Studio**，也不依赖任何第三方 NuGet 包。
3. **自动规避空格路径坑**：批量执行 `.mac` 宏时自动生成临时文件并转换为 **Windows 8.3 短路径**传入 `$M`，彻底避免路径带空格触发 `(44,33) FNF:File not found`。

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

> **注意**：安装前请**先关闭正在运行的 AVEVA PDMS Design**（否则旧版 DLL 会被占用）。

在 PowerShell 中运行一键安装脚本（脚本会自动搜索常见盘符下的 PDMS 12.0.SP6 目录，自动编译生成 `dist\PdmsMcpAddin.dll`，备份 `DesignAddins.xml` 并完成注册）：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install_addin.ps1
```

如果您的 PDMS 安装在自定义路径，可手动通过 `-PdmsDir` 参数指定：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install_addin.ps1 -PdmsDir "E:\Custom\AVEVA\Plant\PDMS12.0.SP6"
```

*(如果您从 GitHub Releases 下载了预编译的 `PdmsMcpAddin.dll`，只需将它放到 `dist\PdmsMcpAddin.dll` 再执行上述安装脚本即可。)*

### 第 3 步：启动 PDMS 并验证本地连接

1. 正常打开 **AVEVA PDMS 12.0.SP6** 并进入 **Design** 模块（打开任意项目）。
2. 在终端执行实连检测：

```powershell
python .\server\test_mcp_server.py --live
```

看到类似如下输出即表示插件加载与通信完全成功：

```json
{
  "ok": true,
  "addin": "PdmsMcpAddin",
  "version": "0.2.0",
  "clr": "2.0.50727.9188",
  "capabilities": ["batch_query", "export_spec", "export_rvm"],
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

将以下配置加入您的 AI 客户端 MCP 配置文件（请把 `<path-to-pdms-mcp>` 替换为您的实际仓库路径，注意 Windows 下反斜杠需要双写 `\\`）：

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
        "PDMS_READONLY": "1",
        "PYTHONUTF8": "1"
      }
    }
  }
}
```

> **提示**：
> - `"PDMS_READONLY": "1"` 为**生产库只读保护锁**（强烈推荐在浏览生产项目时开启）：开启后 Python 侧会在发起 HTTP 请求前直接硬拦截 `pdms_set_ce`、`pdms_run_command` 和 `pdms_run_macro`，只放行全部只读查询与 v0.2.0 高速批查/导出接口；如需执行建模写入，将其改为 `"0"` 即可。
> - 如果您的机器上安装了多个 Python 或启用了 WindowsApps 假快捷方式，建议把 `"command"` 写成真实 Python 绝对路径（可通过 `python -c "import sys; print(sys.executable)"` 获取）。
> - 在 Antigravity 的 `Settings → General → MCP Tools` 中看到的是**调用权限控制（Allow / Ask / Deny）**而非服务器配置入口；如需免弹窗放行，可在那里添加 `pdms-12-sp6` 为 `Allow`（或仅放行只读工具，保留修改类工具弹窗确认）。

#### Claude Desktop / Cursor
配置结构与上面完全一致，添加到对应的 `claude_desktop_config.json` 或 `.cursor/mcp.json` 中即可。

---

## 内置 13 个 MCP 工具一览

| 工具名 | 类型 | 说明 |
| :--- | :---: | :--- |
| `pdms_health` | 只读 | 检查桥接在线状态、插件版本、能力列表、项目名、用户名、MDB 与当前 `CE` |
| `pdms_get_ce` | 只读 | 获取当前选中构件（`CE`）类型、名称、引用号、父节点、常用属性及合法子类型 |
| `pdms_set_ce` | 导航 | 切换当前 `CE`（支持全名 `/SITE-01`、引用号 `=123/456` 或 `WORLD`；受 `PDMS_READONLY` 管控） |
| `pdms_get_element` | 只读 | 查询任意指定构件的详情（不改变当前 `CE`） |
| `pdms_get_hierarchy` | 只读 | 递归获取模型层级树（支持设置 `max_depth` 与 `max_nodes`） |
| `pdms_get_attributes` | 只读 | 精确读取指定属性列表（如 `POS`、`ORI`、`XLEN`、`SPREF`），或 `all_valid=true` 读全量非空属性 |
| `pdms_search_elements` | 只读 | 在指定根节点下按类型（如 `PIPE`/`WALL`/`BOX`）或名称关键字搜索 |
| `pdms_get_schema_rules` | 只读 | 查询某元素类型的合法子类型与合法父级类型，建模前防踩坑 |
| **`pdms_batch_query`** *(v0.2.0)* | **只读高速** | 单次请求 BFS 批量拉取整棵子树（最高 5,000 节点）的坐标、管口 `HREF/TREF/HPOS/TPOS`、规格与尺寸，提速 ~10x |
| **`pdms_export_spec`** *(v0.2.0)* | **只读高速** | 直接遍历 `.NET DbElement` Catalogue/SPEC 数据库提取真实 `SPCO/CATREF` 管道等级库 JSON（不跑 PML 宏） |
| **`pdms_export_rvm`** *(v0.2.0)* | **只读导出** | 带目标白名单校验的外部 `.rvm` 模型无损导出并自动恢复原 `CE`（零数据库写入） |
| `pdms_run_command` | 执行 | 执行单条 PDMS/PML 指令，返回结果与精确 PDMS 错误号/原文（受 `PDMS_READONLY` 与高危拦截保护） |
| `pdms_run_macro` | 执行 | 批量执行多行 `.mac` 宏脚本，支持自动定位 `target_ce`（受 `PDMS_READONLY` 与高危拦截保护） |

> **搭配三维 AI 沙盒（如 POV）协同**：v0.2.0 的 `batch_query`、`export_spec` 与 `export_rvm` 为外部 3D 预览/沙盒工具（如 POV）提供了秒级只读同步通道，可在本地沙盒完成空间避障、碰撞校核与多模态截图复核后再按需人工审阅 `.mac` 回灌。

---

## 对话使用示例

连上以后，您可以直接对 AI 用自然语言下指令：

- **摸底项目结构**：“告诉我当前 PDMS 项目都有哪些 `SITE` 和 `ZONE`？”
- **检查构件详情**：“读取我现在 PDMS 里选中的构件坐标、尺寸和 `SPEC`。”
- **先校验再建模**：“先查一下在 `STRU` 下建墙体应该用 `PANE` 还是 `BOX`，确认无误后在 `/SITE-CIVIL` 里建一面 6m×3m×0.2m 的墙。”
- **高速批量拉取与抽库**：“批量导出 `/ZONE-PIPE` 下的所有管件坐标与管口连接关系，并提取 `/A1A` 管道等级库。”
- **排错与定位**：“为什么我刚才在 `SUBS` 下建 `NBOX` 报错了？帮我查一下当前数据库的合法成员类型。”

---

## 常见问题（FAQ）

1. **`test_mcp_server.py --live` 提示连不上 `127.0.0.1:18500`？**
   - 确认 PDMS 12.0.SP6 的 **Design** 模块已启动；
   - 查看插件日志 `%TEMP%\pdms_mcp_addin.log` 确认是否出现 `PdmsMcpAddin started successfully`；
   - 打开 `DesignAddins.xml` 检查是否包含 `<string>PdmsMcpAddin</string>`。
2. **安装时提示拒绝访问或文件被占用？**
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
│   ├── PdmsService.cs         # PDMS Database / CommandLine 封装与高危指令保护
│   ├── PdmsMcpAddin.cs        # CAF IAddin 入口 + WinForms 主线程 Invoke 调度
│   └── build.ps1              # .NET 3.5 (x86) 一键编译脚本
├── server/
│   ├── pdms_mcp_server.py     # Python FastMCP stdio 服务端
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

在未安装 PDMS 的机器上也可以运行 Mock 集成测试来验证全部 13 个 MCP 工具与只读锁：

```powershell
python .\server\test_mcp_server.py
```

---

## 开源协议

本项目基于 [MIT License](LICENSE) 开源。欢迎提交 Issue 与 Pull Request！
