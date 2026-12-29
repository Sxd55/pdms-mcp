using System;
using System.Collections.Generic;
using System.IO;
using System.Windows.Forms;
using Aveva.ApplicationFramework;

namespace PdmsMcpAddin
{
    /// <summary>
    /// AVEVA PDMS 12.0.SP6 CAF 插件入口（在 PDMS 主线程启动，托管本地 HTTP 桥接）。
    /// </summary>
    public class PdmsMcpAddinMain : IAddin
    {
        private const int DefaultPort = 18500;
        private const int UiTimeoutMs = 85000;

        private Control _uiInvoker;
        private LocalHttpBridge _bridge;
        private readonly object _pdmsLock = new object();
        private readonly string _logPath = Path.Combine(Path.GetTempPath(), "pdms_mcp_addin.log");

        public string Name
        {
            get { return "PdmsMcpAddin"; }
        }

        public string Description
        {
            get { return "AVEVA PDMS 12.0.SP6 Local HTTP Bridge for MCP Server"; }
        }

        public void Start(ServiceManager serviceManager)
        {
            try
            {
                // 在 PDMS 主 UI 线程上创建隐藏控件句柄，用于后续跨线程安全调度
                _uiInvoker = new Control();
                _uiInvoker.CreateControl();
                IntPtr handle = _uiInvoker.Handle;

                int port = DefaultPort;
                string envPort = Environment.GetEnvironmentVariable("PDMS_MCP_PORT");
                int parsedPort;
                if (!string.IsNullOrEmpty(envPort) && int.TryParse(envPort, out parsedPort) && parsedPort > 1024 && parsedPort < 65535)
                {
                    port = parsedPort;
                }

                _bridge = new LocalHttpBridge(port, HandleHttpRequest, Log);
                _bridge.Start();
                Log("PdmsMcpAddin started successfully. Handle=" + handle + ", Port=" + port);
            }
            catch (Exception ex)
            {
                Log("Start failed: " + ex);
            }
        }

        public void Stop()
        {
            try
            {
                if (_bridge != null)
                {
                    _bridge.Stop();
                    _bridge = null;
                }
                if (_uiInvoker != null && !_uiInvoker.IsDisposed)
                {
                    _uiInvoker.Dispose();
                    _uiInvoker = null;
                }
                Log("PdmsMcpAddin stopped.");
            }
            catch (Exception ex)
            {
                Log("Stop error: " + ex);
            }
        }

        private delegate Dictionary<string, object> MainThreadAction();

        private Dictionary<string, object> InvokeOnPdmsThread(MainThreadAction action)
        {
            lock (_pdmsLock)
            {
                if (_uiInvoker == null || _uiInvoker.IsDisposed || !_uiInvoker.IsHandleCreated)
                    throw new InvalidOperationException("PDMS UI thread invoker is not available.");

                if (!_uiInvoker.InvokeRequired)
                    return action();

                IAsyncResult ar = _uiInvoker.BeginInvoke(action);
                if (!ar.AsyncWaitHandle.WaitOne(UiTimeoutMs, false))
                {
                    throw new TimeoutException(
                        "Timed out waiting for PDMS main thread (" + UiTimeoutMs + " ms). Check if a modal dialog is blocking PDMS.");
                }
                return (Dictionary<string, object>)_uiInvoker.EndInvoke(ar);
            }
        }

        private Dictionary<string, object> HandleHttpRequest(string method, string path, Dictionary<string, object> body)
        {
            string p = (path ?? "/").TrimEnd('/').ToLowerInvariant();
            if (p == "") p = "/";

            if (p == "/health" || p == "/")
            {
                return InvokeOnPdmsThread(delegate { return PdmsService.GetHealth(); });
            }
            if (p == "/api/ce")
            {
                bool incChildren = GetBool(body, "include_children", true);
                int childrenLimit = GetInt(body, "children_limit", 200);
                return InvokeOnPdmsThread(delegate { return PdmsService.GetCurrentElementInfo(incChildren, childrenLimit); });
            }
            if (p == "/api/set_ce")
            {
                string target = GetString(body, "target", null);
                return InvokeOnPdmsThread(delegate { return PdmsService.SetCurrentElement(target); });
            }
            if (p == "/api/element")
            {
                string target = GetString(body, "target", null);
                bool incChildren = GetBool(body, "include_children", true);
                int childrenLimit = GetInt(body, "children_limit", 200);
                return InvokeOnPdmsThread(delegate { return PdmsService.GetElementInfo(target, incChildren, childrenLimit); });
            }
            if (p == "/api/hierarchy")
            {
                string target = GetString(body, "target", null);
                int maxDepth = GetInt(body, "max_depth", 3);
                int maxNodes = GetInt(body, "max_nodes", 200);
                return InvokeOnPdmsThread(delegate { return PdmsService.GetHierarchy(target, maxDepth, maxNodes); });
            }
            if (p == "/api/attributes")
            {
                string target = GetString(body, "target", null);
                List<string> attrs = GetStringList(body, "attributes");
                bool allValid = GetBool(body, "all_valid", false);
                return InvokeOnPdmsThread(delegate { return PdmsService.GetAttributes(target, attrs, allValid); });
            }
            if (p == "/api/search")
            {
                string root = GetString(body, "root", null);
                string type = GetString(body, "type", null);
                string nameContains = GetString(body, "name_contains", null);
                int limit = GetInt(body, "limit", 50);
                return InvokeOnPdmsThread(delegate { return PdmsService.SearchElements(root, type, nameContains, limit); });
            }
            if (p == "/api/schema")
            {
                string typeName = GetString(body, "type_name", null);
                return InvokeOnPdmsThread(delegate { return PdmsService.GetSchemaRules(typeName); });
            }
            if (p == "/api/batch_query")
            {
                string target = GetString(body, "target", null);
                int maxDepth = GetInt(body, "max_depth", 8);
                int maxNodes = GetInt(body, "max_nodes", 2000);
                List<string> attrs = GetStringList(body, "attributes");
                return InvokeOnPdmsThread(delegate { return PdmsService.BatchQuery(target, maxDepth, maxNodes, attrs); });
            }
            if (p == "/api/export_spec")
            {
                List<string> specNames = GetStringList(body, "spec_names");
                int maxItems = GetInt(body, "max_items_per_spec", 2000);
                return InvokeOnPdmsThread(delegate { return PdmsService.ExportSpec(specNames, maxItems); });
            }
            if (p == "/api/export_rvm")
            {
                List<string> targets = GetStringList(body, "targets");
                string outPath = GetString(body, "output_path", null);
                bool autocolour = GetBool(body, "autocolour", true);
                return InvokeOnPdmsThread(delegate { return PdmsService.ExportRvm(targets, outPath, autocolour); });
            }
            if (p == "/api/elements_snapshot")
            {
                List<string> targets = GetStringList(body, "targets");
                bool incChildren = GetBool(body, "include_children", false);
                bool incAncestors = GetBool(body, "include_ancestors", true);
                int maxNodes = GetInt(body, "max_nodes", 200);
                return InvokeOnPdmsThread(delegate { return PdmsService.GetElementsSnapshot(targets, incChildren, incAncestors, maxNodes); });
            }
            if (p == "/api/getwork")
            {
                bool force = GetBool(body, "force", false);
                return InvokeOnPdmsThread(delegate { return PdmsService.CheckOrRunGetWork(force); });
            }
            if (p == "/api/run_command")
            {
                string command = GetString(body, "command", null);
                bool allowDestructive = GetBool(body, "allow_destructive", false);
                return InvokeOnPdmsThread(delegate { return PdmsService.RunCommand(command, allowDestructive); });
            }
            if (p == "/api/run_macro")
            {
                string macro = GetString(body, "macro_content", null);
                string targetCe = GetString(body, "target_ce", null);
                bool allowDestructive = GetBool(body, "allow_destructive", false);
                return InvokeOnPdmsThread(delegate { return PdmsService.RunMacro(macro, targetCe, allowDestructive); });
            }

            Dictionary<string, object> notFound = new Dictionary<string, object>();
            notFound["ok"] = false;
            notFound["error_code"] = "NOT_FOUND";
            notFound["error"] = "Unknown endpoint: " + path;
            return notFound;
        }

        private static string GetString(Dictionary<string, object> d, string key, string defVal)
        {
            object v;
            if (d != null && d.TryGetValue(key, out v) && v != null)
                return Convert.ToString(v);
            return defVal;
        }

        private static bool GetBool(Dictionary<string, object> d, string key, bool defVal)
        {
            object v;
            if (d != null && d.TryGetValue(key, out v) && v != null)
            {
                if (v is bool) return (bool)v;
                bool b;
                if (bool.TryParse(Convert.ToString(v), out b)) return b;
            }
            return defVal;
        }

        private static int GetInt(Dictionary<string, object> d, string key, int defVal)
        {
            object v;
            if (d != null && d.TryGetValue(key, out v) && v != null)
            {
                int iv;
                if (int.TryParse(Convert.ToString(v), out iv)) return iv;
            }
            return defVal;
        }

        private static List<string> GetStringList(Dictionary<string, object> d, string key)
        {
            object v;
            if (d != null && d.TryGetValue(key, out v) && v is List<object>)
            {
                List<string> list = new List<string>();
                foreach (object item in (List<object>)v)
                {
                    if (item != null) list.Add(Convert.ToString(item));
                }
                return list;
            }
            return null;
        }

        private void Log(string msg)
        {
            try
            {
                File.AppendAllText(_logPath, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") + " " + msg + Environment.NewLine);
            }
            catch { }
        }
    }
}
