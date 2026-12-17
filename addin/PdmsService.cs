using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using Aveva.Pdms.Database;
using Aveva.Pdms.Shared;
using Aveva.Pdms.Utilities.CommandLine;
using Aveva.Pdms.Utilities.Messaging;

namespace PdmsMcpAddin
{
    /// <summary>
    /// PDMS 12.0.SP6 核心数据库与命令服务（所有方法必须在 PDMS 主 UI 线程上调用）。
    /// </summary>
    public static class PdmsService
    {
        [DllImport("kernel32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern uint GetShortPathName(string lpszLongPath, StringBuilder lpszShortPath, uint cchBuffer);

        private static readonly Regex DestructivePattern = new Regex(
            @"(?i)(^|[\r\n;])\s*(DELETE|DEL\b|QUIT|FINISH|EXIT|UNCLAIM\s+ALL|SAVEWORK)\b",
            RegexOptions.Compiled);

        private static readonly string[] DefaultSummaryAttrs = new string[]
        {
            "NAME", "TYPE", "DESC", "PURP", "POS", "ORI", "SPREF", "CATREF", "MATREF",
            "XLEN", "YLEN", "ZLEN", "HEIG", "HEI", "DIAM", "BORE", "OWNER"
        };

        private static readonly string[] BatchDefaultAttrs = new string[]
        {
            "NAME", "TYPE", "DESC", "PURP", "POS", "ORI", "SPREF", "CATREF", "MATREF", "PSPEC",
            "XLEN", "YLEN", "ZLEN", "HEIG", "HEI", "DIAM", "DTOP", "DBOT", "BORE", "ABORE", "LBORE",
            "ANGL", "RADI", "HPOS", "TPOS", "HDIR", "TDIR", "HBOR", "TBOR", "HCON", "TCON",
            "HREF", "TREF", "CREF", "POSS", "POSE", "BANG"
        };

        public static Dictionary<string, object> GetHealth()
        {
            Dictionary<string, object> res = new Dictionary<string, object>();
            res["ok"] = true;
            res["addin"] = "PdmsMcpAddin";
            res["version"] = "0.2.0";
            res["clr"] = Environment.Version.ToString();
            res["capabilities"] = new List<object> { "batch_query", "export_spec", "export_rvm" };

            try
            {
                Project proj = Project.CurrentProject;
                res["project"] = proj != null ? proj.Name : null;
                res["user"] = proj != null ? proj.UserName : null;
            }
            catch { res["project"] = null; }

            try
            {
                MDB mdb = MDB.CurrentMDB;
                res["mdb"] = mdb != null ? mdb.Name : null;
            }
            catch { res["mdb"] = null; }

            try
            {
                DbElement ce = CurrentElement.Element;
                res["ce"] = SummarizeElement(ce);
            }
            catch { res["ce"] = null; }

            return res;
        }

        public static Dictionary<string, object> GetCurrentElementInfo(bool includeChildren)
        {
            DbElement ce = CurrentElement.Element;
            if (ce == null || ce.IsNull || !ce.IsValid)
                return Fail("NO_CE", "Current element (CE) is null or invalid.");

            Dictionary<string, object> res = new Dictionary<string, object>();
            res["ok"] = true;
            res["element"] = DescribeElement(ce, includeChildren);
            return res;
        }

        public static Dictionary<string, object> SetCurrentElement(string target)
        {
            DbElement el = ResolveElement(target);
            if (el == null || el.IsNull || !el.IsValid)
                return Fail("NOT_FOUND", "Element not found: " + target);

            CurrentElement.Element = el;
            Dictionary<string, object> res = new Dictionary<string, object>();
            res["ok"] = true;
            res["element"] = SummarizeElement(el);
            return res;
        }

        public static Dictionary<string, object> GetElementInfo(string target, bool includeChildren)
        {
            DbElement el = string.IsNullOrEmpty(target) ? CurrentElement.Element : ResolveElement(target);
            if (el == null || el.IsNull || !el.IsValid)
                return Fail("NOT_FOUND", "Element not found: " + target);

            Dictionary<string, object> res = new Dictionary<string, object>();
            res["ok"] = true;
            res["element"] = DescribeElement(el, includeChildren);
            return res;
        }

        public static Dictionary<string, object> GetHierarchy(string target, int maxDepth, int maxNodes)
        {
            if (maxDepth < 1) maxDepth = 1;
            if (maxDepth > 8) maxDepth = 8;
            if (maxNodes < 1) maxNodes = 50;
            if (maxNodes > 1000) maxNodes = 1000;

            DbElement root = string.IsNullOrEmpty(target) ? CurrentElement.Element : ResolveElement(target);
            if (root == null || root.IsNull || !root.IsValid)
                return Fail("NOT_FOUND", "Root element not found: " + target);

            int count = 0;
            bool truncated = false;
            Dictionary<string, object> tree = BuildTree(root, 0, maxDepth, maxNodes, ref count, ref truncated);

            Dictionary<string, object> res = new Dictionary<string, object>();
            res["ok"] = true;
            res["node_count"] = count;
            res["truncated"] = truncated;
            res["tree"] = tree;
            return res;
        }

        public static Dictionary<string, object> GetAttributes(string target, List<string> attrNames, bool allValid)
        {
            DbElement el = string.IsNullOrEmpty(target) ? CurrentElement.Element : ResolveElement(target);
            if (el == null || el.IsNull || !el.IsValid)
                return Fail("NOT_FOUND", "Element not found: " + target);

            Dictionary<string, object> attrs = new Dictionary<string, object>();
            if (attrNames != null && attrNames.Count > 0)
            {
                foreach (string rawName in attrNames)
                {
                    if (string.IsNullOrEmpty(rawName)) continue;
                    string aName = rawName.Trim().ToUpperInvariant();
                    DbAttribute dba = DbAttribute.GetDbAttribute(aName);
                    if (dba == null)
                    {
                        attrs[aName] = "<UNKNOWN_ATTRIBUTE>";
                        continue;
                    }
                    string val = "";
                    if (el.GetValidAsString(dba, ref val))
                        attrs[aName] = val;
                    else
                        attrs[aName] = null;
                }
            }
            else if (allValid)
            {
                DbAttribute[] all = el.GetAttributes();
                if (all != null)
                {
                    int limit = Math.Min(all.Length, 150);
                    for (int i = 0; i < limit; i++)
                    {
                        DbAttribute dba = all[i];
                        string val = "";
                        if (el.GetValidAsString(dba, ref val) && !string.IsNullOrEmpty(val))
                            attrs[dba.ShortName] = val;
                    }
                }
            }
            else
            {
                foreach (string aName in DefaultSummaryAttrs)
                {
                    DbAttribute dba = DbAttribute.GetDbAttribute(aName);
                    if (dba == null) continue;
                    string val = "";
                    if (el.GetValidAsString(dba, ref val) && !string.IsNullOrEmpty(val))
                        attrs[aName] = val;
                }
            }

            Dictionary<string, object> res = new Dictionary<string, object>();
            res["ok"] = true;
            res["element"] = SummarizeElement(el);
            res["attributes"] = attrs;
            return res;
        }

        public static Dictionary<string, object> SearchElements(string rootTarget, string elementType, string nameContains, int limit)
        {
            if (limit < 1) limit = 50;
            if (limit > 500) limit = 500;

            DbElement root;
            if (string.IsNullOrEmpty(rootTarget))
            {
                root = CurrentElement.Element;
                if (root == null || root.IsNull || !root.IsValid)
                {
                    MDB mdb = MDB.CurrentMDB;
                    if (mdb != null) root = mdb.GetFirstWorld(DbType.Design);
                }
            }
            else
            {
                root = ResolveElement(rootTarget);
            }

            if (root == null || root.IsNull || !root.IsValid)
                return Fail("NOT_FOUND", "Search root not found.");

            string typeFilter = string.IsNullOrEmpty(elementType) ? null : elementType.Trim().ToUpperInvariant();
            string nameFilter = string.IsNullOrEmpty(nameContains) ? null : nameContains.Trim();

            List<object> matches = new List<object>();
            int visited = 0;
            int maxVisit = 20000;
            Queue<DbElement> q = new Queue<DbElement>();
            q.Enqueue(root);

            while (q.Count > 0 && matches.Count < limit && visited < maxVisit)
            {
                DbElement cur = q.Dequeue();
                visited++;
                if (cur == null || cur.IsNull || !cur.IsValid) continue;

                string curType = GetTypeName(cur);
                string curName = GetSafeAttr(cur, "NAME");

                bool typeOk = (typeFilter == null) || string.Equals(curType, typeFilter, StringComparison.OrdinalIgnoreCase);
                bool nameOk = (nameFilter == null) ||
                              (curName != null && curName.IndexOf(nameFilter, StringComparison.OrdinalIgnoreCase) >= 0);

                if (typeOk && nameOk)
                    matches.Add(SummarizeElement(cur));

                try
                {
                    DbElement[] children = cur.Members();
                    if (children != null)
                    {
                        for (int i = 0; i < children.Length; i++)
                            q.Enqueue(children[i]);
                    }
                }
                catch { }
            }

            Dictionary<string, object> res = new Dictionary<string, object>();
            res["ok"] = true;
            res["visited"] = visited;
            res["truncated"] = (matches.Count >= limit || visited >= maxVisit);
            res["count"] = matches.Count;
            res["matches"] = matches;
            return res;
        }

        public static Dictionary<string, object> GetSchemaRules(string typeName)
        {
            if (string.IsNullOrEmpty(typeName))
                return Fail("BAD_REQUEST", "type_name is required.");

            DbElementType et = DbElementType.GetElementType(typeName.Trim().ToUpperInvariant());
            if (et == null)
                return Fail("NOT_FOUND", "Unknown PDMS element type: " + typeName);

            List<object> members = new List<object>();
            DbElementType[] mTypes = et.MemberTypes();
            if (mTypes != null)
            {
                foreach (DbElementType mt in mTypes)
                    members.Add(mt.ShortName);
            }

            List<object> owners = new List<object>();
            DbElementType[] oTypes = et.OwnerTypes();
            if (oTypes != null)
            {
                foreach (DbElementType ot in oTypes)
                    owners.Add(ot.ShortName);
            }

            Dictionary<string, object> res = new Dictionary<string, object>();
            res["ok"] = true;
            res["name"] = et.Name;
            res["short_name"] = et.ShortName;
            res["valid_member_types"] = members;
            res["valid_owner_types"] = owners;
            return res;
        }

        /// <summary>
        /// v0.2.0 高速只读批查：单次请求遍历整棵子树，批量返回所有节点层级关系、世界坐标、管口拓扑与几何尺寸（零数据库写入）。
        /// </summary>
        public static Dictionary<string, object> BatchQuery(string target, int maxDepth, int maxNodes, List<string> attrNames)
        {
            if (maxDepth < 1) maxDepth = 1;
            if (maxDepth > 12) maxDepth = 12;
            if (maxNodes < 1) maxNodes = 500;
            if (maxNodes > 5000) maxNodes = 5000;

            DbElement root = string.IsNullOrEmpty(target) ? CurrentElement.Element : ResolveElement(target);
            if (root == null || root.IsNull || !root.IsValid)
                return Fail("NOT_FOUND", "Root element not found: " + target);

            // 预先解析待读取的 DbAttribute 句柄，避免循环内重复查找
            List<string> reqNames = (attrNames != null && attrNames.Count > 0) ? attrNames : new List<string>(BatchDefaultAttrs);
            List<KeyValuePair<string, DbAttribute>> resolvedAttrs = new List<KeyValuePair<string, DbAttribute>>();
            foreach (string raw in reqNames)
            {
                if (string.IsNullOrEmpty(raw)) continue;
                string up = raw.Trim().ToUpperInvariant();
                DbAttribute dba = DbAttribute.GetDbAttribute(up);
                if (dba != null)
                    resolvedAttrs.Add(new KeyValuePair<string, DbAttribute>(up, dba));
            }

            List<object> nodes = new List<object>();
            bool truncated = false;
            Queue<BatchQueueItem> q = new Queue<BatchQueueItem>();
            q.Enqueue(new BatchQueueItem(root, null, 0));

            while (q.Count > 0)
            {
                if (nodes.Count >= maxNodes)
                {
                    truncated = true;
                    break;
                }
                BatchQueueItem item = q.Dequeue();
                DbElement el = item.Element;
                if (el == null || el.IsNull || !el.IsValid) continue;

                string refno = GetRefNoString(el);
                Dictionary<string, object> rec = new Dictionary<string, object>();
                rec["refno"] = refno;
                rec["parent_refno"] = item.ParentRefNo;
                rec["depth"] = item.Depth;
                rec["type"] = GetTypeName(el);
                rec["name"] = GetSafeAttr(el, "NAME");

                Dictionary<string, object> ad = new Dictionary<string, object>();
                for (int i = 0; i < resolvedAttrs.Count; i++)
                {
                    KeyValuePair<string, DbAttribute> kv = resolvedAttrs[i];
                    try
                    {
                        string val = "";
                        if (el.GetValidAsString(kv.Value, ref val) && !string.IsNullOrEmpty(val))
                            ad[kv.Key] = val;
                    }
                    catch { }
                }
                rec["attributes"] = ad;
                nodes.Add(rec);

                if (item.Depth < maxDepth)
                {
                    try
                    {
                        DbElement[] kids = el.Members();
                        if (kids != null)
                        {
                            for (int i = 0; i < kids.Length; i++)
                                q.Enqueue(new BatchQueueItem(kids[i], refno, item.Depth + 1));
                        }
                    }
                    catch { }
                }
            }

            Dictionary<string, object> res = new Dictionary<string, object>();
            res["ok"] = true;
            res["target"] = target ?? "CE";
            res["node_count"] = nodes.Count;
            res["truncated"] = truncated;
            res["nodes"] = nodes;
            return res;
        }

        private sealed class BatchQueueItem
        {
            public readonly DbElement Element;
            public readonly string ParentRefNo;
            public readonly int Depth;

            public BatchQueueItem(DbElement el, string parentRefNo, int depth)
            {
                Element = el;
                ParentRefNo = parentRefNo;
                Depth = depth;
            }
        }

        /// <summary>
        /// v0.2.0 高速只读等级库导出：直接遍历 Catalogue/SPEC 数据库提取真实 SPCO/CATREF 元件参数（不执行 PML 宏，零数据库写入）。
        /// </summary>
        public static Dictionary<string, object> ExportSpec(List<string> specNames, int maxItemsPerSpec)
        {
            if (maxItemsPerSpec < 10) maxItemsPerSpec = 10;
            if (maxItemsPerSpec > 5000) maxItemsPerSpec = 5000;

            List<DbElement> targetSpecs = new List<DbElement>();
            if (specNames != null && specNames.Count > 0)
            {
                foreach (string raw in specNames)
                {
                    if (string.IsNullOrEmpty(raw)) continue;
                    string s = raw.Trim();
                    DbElement el = DbElement.GetElement(s);
                    if ((el == null || el.IsNull || !el.IsValid) && !s.StartsWith("/"))
                        el = DbElement.GetElement("/" + s);
                    if (el != null && !el.IsNull && el.IsValid)
                        targetSpecs.Add(el);
                }
            }
            else
            {
                MDB mdb = MDB.CurrentMDB;
                DbElement cataWorld = mdb != null ? mdb.GetFirstWorld(DbType.Catalogue) : null;
                if (cataWorld != null && !cataWorld.IsNull && cataWorld.IsValid)
                {
                    Queue<DbElement> sq = new Queue<DbElement>();
                    sq.Enqueue(cataWorld);
                    int visited = 0;
                    while (sq.Count > 0 && targetSpecs.Count < 40 && visited < 4000)
                    {
                        DbElement cur = sq.Dequeue();
                        visited++;
                        if (cur == null || cur.IsNull || !cur.IsValid) continue;
                        string ct = GetTypeName(cur);
                        if (string.Equals(ct, "SPEC", StringComparison.OrdinalIgnoreCase))
                        {
                            string purp = (GetSafeAttr(cur, "PURP") ?? "").Trim().ToUpperInvariant();
                            if (string.IsNullOrEmpty(purp) || purp == "PIPE" || purp == "PIPI")
                                targetSpecs.Add(cur);
                            continue;
                        }
                        try
                        {
                            DbElement[] ms = cur.Members();
                            if (ms != null)
                            {
                                for (int i = 0; i < ms.Length; i++) sq.Enqueue(ms[i]);
                            }
                        }
                        catch { }
                    }
                }
            }

            List<object> specsOut = new List<object>();
            for (int si = 0; si < targetSpecs.Count; si++)
            {
                DbElement sp = targetSpecs[si];
                string spName = GetSafeAttr(sp, "NAME") ?? GetRefNoString(sp);
                string spDesc = GetSafeAttr(sp, "DESC") ?? "";
                string spMat = GetSafeAttr(sp, "MATREF") ?? "PDMS-LIVE";

                List<object> items = new List<object>();
                Queue<DbElement> q = new Queue<DbElement>();
                q.Enqueue(sp);
                int visited = 0;
                while (q.Count > 0 && items.Count < maxItemsPerSpec && visited < 20000)
                {
                    DbElement cur = q.Dequeue();
                    visited++;
                    if (cur == null || cur.IsNull || !cur.IsValid) continue;
                    string ct = GetTypeName(cur);
                    if (string.Equals(ct, "SPCO", StringComparison.OrdinalIgnoreCase))
                    {
                        string spref = GetSafeAttr(cur, "NAME") ?? GetRefNoString(cur);
                        string catref = GetSafeAttr(cur, "CATREF") ?? "";
                        string desc = GetSafeAttr(cur, "DESC") ?? "";
                        string stype = GetSafeAttr(cur, "STYPE") ?? "DEFAULT";
                        string gtype = GetSafeAttr(cur, "TYPE") ?? "";
                        string pbor0 = GetSafeAttr(cur, "PBOR0") ?? GetSafeAttr(cur, "BORE") ?? "";
                        string pbor2 = GetSafeAttr(cur, "PBOR2") ?? "";
                        string conn = GetSafeAttr(cur, "PCON0") ?? GetSafeAttr(cur, "CONN") ?? "BWD";

                        // 尝试顺着 CATREF 读取真实几何类型 GTYPE
                        if (!string.IsNullOrEmpty(catref))
                        {
                            try
                            {
                                DbElement catEl = DbElement.GetElement(catref);
                                if (catEl != null && !catEl.IsNull && catEl.IsValid)
                                {
                                    string cg = GetSafeAttr(catEl, "GTYPE");
                                    if (!string.IsNullOrEmpty(cg)) gtype = cg;
                                    string para = GetSafeAttr(catEl, "PARA");
                                    if (!string.IsNullOrEmpty(para) && string.IsNullOrEmpty(pbor0))
                                        pbor0 = para;
                                }
                            }
                            catch { }
                        }

                        Dictionary<string, object> row = new Dictionary<string, object>();
                        row["spref"] = spref;
                        row["catref"] = catref;
                        row["gtype"] = gtype;
                        row["stype"] = stype;
                        row["pbor0"] = pbor0;
                        row["pbor2"] = pbor2;
                        row["connection"] = conn;
                        row["description"] = desc;
                        items.Add(row);
                        continue;
                    }
                    try
                    {
                        DbElement[] ms = cur.Members();
                        if (ms != null)
                        {
                            for (int i = 0; i < ms.Length; i++) q.Enqueue(ms[i]);
                        }
                    }
                    catch { }
                }

                Dictionary<string, object> spDict = new Dictionary<string, object>();
                spDict["name"] = spName;
                spDict["description"] = spDesc;
                spDict["material"] = spMat;
                spDict["item_count"] = items.Count;
                spDict["items"] = items;
                specsOut.Add(spDict);
            }

            Dictionary<string, object> res = new Dictionary<string, object>();
            res["ok"] = true;
            res["spec_count"] = specsOut.Count;
            res["specs"] = specsOut;
            return res;
        }

        /// <summary>
        /// v0.2.0 纯只读 .rvm 外部导出：仅将合法存在的目标节点导出为外部 .rvm 文件，绝不修改 PDMS 数据库并自动恢复原 CE。
        /// </summary>
        public static Dictionary<string, object> ExportRvm(List<string> targets, string outputPath, bool autocolour)
        {
            if (targets == null || targets.Count == 0)
                return Fail("BAD_REQUEST", "targets list is required.");
            if (string.IsNullOrEmpty(outputPath) || !outputPath.Trim().EndsWith(".rvm", StringComparison.OrdinalIgnoreCase))
                return Fail("BAD_REQUEST", "output_path must end with .rvm.");

            // 严格验证每个目标均存在于 PDMS 数据库中，杜绝任意命令注入
            List<string> safeTargets = new List<string>();
            for (int i = 0; i < targets.Count; i++)
            {
                string raw = (targets[i] ?? "").Trim();
                if (string.IsNullOrEmpty(raw) || raw.IndexOf('\r') >= 0 || raw.IndexOf('\n') >= 0 || raw.IndexOf(';') >= 0)
                    return Fail("BAD_REQUEST", "Invalid target identifier: " + raw);
                DbElement el = ResolveElement(raw);
                if (el == null || el.IsNull || !el.IsValid)
                    return Fail("NOT_FOUND", "Target element not found: " + raw);
                string rn = GetRefNoString(el);
                safeTargets.Add(!string.IsNullOrEmpty(rn) ? rn : raw);
            }

            string fullOut = Path.GetFullPath(outputPath.Trim());
            string dir = Path.GetDirectoryName(fullOut);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            if (!File.Exists(fullOut)) File.WriteAllBytes(fullOut, new byte[0]);
            string shortOut = GetSafeShortPath(fullOut);

            DbElement prevCe = null;
            try { prevCe = CurrentElement.Element; } catch { }

            StringBuilder sb = new StringBuilder();
            sb.AppendLine("EXPORT FILE /" + shortOut + " OVER");
            sb.AppendLine(autocolour ? "EXPORT AUTOCOLOUR ON" : "EXPORT AUTOCOLOUR OFF");
            for (int i = 0; i < safeTargets.Count; i++)
                sb.AppendLine("EXPORT ADD " + safeTargets[i]);
            sb.AppendLine("EXPORT FINISH");

            try
            {
                Dictionary<string, object> runRes = RunMacro(sb.ToString(), null, false);
                long sizeBytes = File.Exists(fullOut) ? new FileInfo(fullOut).Length : 0;
                Dictionary<string, object> res = new Dictionary<string, object>();
                res["ok"] = (sizeBytes > 64);
                res["output_path"] = fullOut;
                res["size_bytes"] = sizeBytes;
                res["target_count"] = safeTargets.Count;
                res["macro_result"] = runRes;
                if (sizeBytes <= 64)
                    res["error"] = "RVM export produced empty file.";
                return res;
            }
            finally
            {
                try
                {
                    if (prevCe != null && !prevCe.IsNull && prevCe.IsValid)
                        CurrentElement.Element = prevCe;
                }
                catch { }
            }
        }

        private static string GetRefNoString(DbElement el)
        {
            try
            {
                int[] rn = el.RefNo();
                if (rn != null && rn.Length >= 2)
                    return "=" + rn[0] + "/" + rn[1];
            }
            catch { }
            return null;
        }

        public static Dictionary<string, object> RunCommand(string commandText, bool allowDestructive)
        {
            if (string.IsNullOrEmpty(commandText))
                return Fail("BAD_REQUEST", "command is required.");

            if (!allowDestructive && DestructivePattern.IsMatch(commandText))
            {
                return Fail(
                    "BLOCKED_DESTRUCTIVE",
                    "Command contains destructive/session keyword (DELETE/QUIT/FINISH/EXIT/SAVEWORK/UNCLAIM ALL). Pass allow_destructive=true to execute explicitly.");
            }

            PdmsMessage.ResetErrorOccurred();
            Command cmd = Command.CreateCommand(commandText);
            bool ok = cmd.RunInPdms();

            string errText = null;
            int? modNo = null;
            int? msgNo = null;
            PdmsMessage err = cmd.Error;
            if (err == null && !ok)
            {
                try { err = PdmsMessage.GetLastError(); } catch { }
            }
            if (err != null)
            {
                try
                {
                    errText = err.MessageText();
                    modNo = err.ModuleNumber;
                    msgNo = err.MessageNumber;
                }
                catch { errText = err.ToString(); }
            }

            Dictionary<string, object> res = new Dictionary<string, object>();
            res["ok"] = ok;
            res["result"] = cmd.Result;
            res["error"] = errText;
            res["error_module"] = modNo;
            res["error_number"] = msgNo;
            try { res["ce"] = SummarizeElement(CurrentElement.Element); } catch { }
            return res;
        }

        public static Dictionary<string, object> RunMacro(string macroContent, string targetCe, bool allowDestructive)
        {
            if (string.IsNullOrEmpty(macroContent))
                return Fail("BAD_REQUEST", "macro_content is required.");

            if (!allowDestructive && DestructivePattern.IsMatch(macroContent))
            {
                return Fail(
                    "BLOCKED_DESTRUCTIVE",
                    "Macro contains destructive/session keyword (DELETE/QUIT/FINISH/EXIT/SAVEWORK/UNCLAIM ALL). Pass allow_destructive=true to execute explicitly.");
            }

            if (!string.IsNullOrEmpty(targetCe))
            {
                DbElement el = ResolveElement(targetCe);
                if (el == null || el.IsNull || !el.IsValid)
                    return Fail("NOT_FOUND", "target_ce not found: " + targetCe);
                CurrentElement.Element = el;
            }

            string tempDir = Path.Combine(Path.GetTempPath(), "pdms_mcp");
            Directory.CreateDirectory(tempDir);
            string tempFile = Path.Combine(tempDir, "m_" + Guid.NewGuid().ToString("N").Substring(0, 12) + ".mac");
            File.WriteAllText(tempFile, macroContent, Encoding.ASCII);

            string shortPath = GetSafeShortPath(tempFile);
            try
            {
                Dictionary<string, object> runRes = RunCommand("$M " + shortPath, true);
                runRes["macro_path"] = shortPath;
                return runRes;
            }
            finally
            {
                try { if (File.Exists(tempFile)) File.Delete(tempFile); } catch { }
            }
        }

        private static string GetSafeShortPath(string fullPath)
        {
            StringBuilder sb = new StringBuilder(512);
            uint len = GetShortPathName(fullPath, sb, (uint)sb.Capacity);
            if (len > 0 && len < sb.Capacity)
                return sb.ToString();
            return fullPath;
        }

        private static DbElement ResolveElement(string target)
        {
            if (string.IsNullOrEmpty(target)) return null;
            string t = target.Trim();
            if (string.Equals(t, "CE", StringComparison.OrdinalIgnoreCase))
                return CurrentElement.Element;
            if (string.Equals(t, "WORLD", StringComparison.OrdinalIgnoreCase) || t == "/*")
            {
                MDB mdb = MDB.CurrentMDB;
                return mdb != null ? mdb.GetFirstWorld(DbType.Design) : null;
            }
            return DbElement.GetElement(t);
        }

        private static Dictionary<string, object> BuildTree(DbElement el, int depth, int maxDepth, int maxNodes, ref int count, ref bool truncated)
        {
            count++;
            Dictionary<string, object> node = SummarizeElement(el);
            if (depth >= maxDepth)
                return node;

            List<object> kids = new List<object>();
            try
            {
                DbElement[] members = el.Members();
                if (members != null)
                {
                    for (int i = 0; i < members.Length; i++)
                    {
                        if (count >= maxNodes)
                        {
                            truncated = true;
                            break;
                        }
                        kids.Add(BuildTree(members[i], depth + 1, maxDepth, maxNodes, ref count, ref truncated));
                    }
                }
            }
            catch { }
            node["children"] = kids;
            return node;
        }

        private static Dictionary<string, object> DescribeElement(DbElement el, bool includeChildren)
        {
            Dictionary<string, object> d = SummarizeElement(el);
            try
            {
                DbElement owner = el.Owner;
                d["owner"] = (owner != null && !owner.IsNull && owner.IsValid) ? SummarizeElement(owner) : null;
            }
            catch { d["owner"] = null; }

            Dictionary<string, object> summaryAttrs = new Dictionary<string, object>();
            foreach (string aName in DefaultSummaryAttrs)
            {
                string val = GetSafeAttr(el, aName);
                if (!string.IsNullOrEmpty(val))
                    summaryAttrs[aName] = val;
            }
            d["attributes"] = summaryAttrs;

            try
            {
                DbElementType et = el.GetElementType();
                List<object> legalMembers = new List<object>();
                if (et != null)
                {
                    DbElementType[] mts = et.MemberTypes();
                    if (mts != null)
                    {
                        foreach (DbElementType mt in mts) legalMembers.Add(mt.ShortName);
                    }
                }
                d["valid_member_types"] = legalMembers;
            }
            catch { }

            if (includeChildren)
            {
                List<object> children = new List<object>();
                try
                {
                    DbElement[] members = el.Members();
                    if (members != null)
                    {
                        int limit = Math.Min(members.Length, 200);
                        for (int i = 0; i < limit; i++)
                            children.Add(SummarizeElement(members[i]));
                        d["children_total"] = members.Length;
                    }
                }
                catch { }
                d["children"] = children;
            }
            return d;
        }

        private static Dictionary<string, object> SummarizeElement(DbElement el)
        {
            if (el == null || el.IsNull || !el.IsValid) return null;
            Dictionary<string, object> d = new Dictionary<string, object>();
            d["type"] = GetTypeName(el);
            d["name"] = GetSafeAttr(el, "NAME");
            try
            {
                int[] rn = el.RefNo();
                if (rn != null && rn.Length >= 2)
                    d["refno"] = "=" + rn[0] + "/" + rn[1];
            }
            catch { }
            return d;
        }

        private static string GetTypeName(DbElement el)
        {
            try
            {
                DbElementType et = el.GetActualType();
                return et != null ? et.ShortName : null;
            }
            catch
            {
                return GetSafeAttr(el, "TYPE");
            }
        }

        private static string GetSafeAttr(DbElement el, string attrName)
        {
            try
            {
                DbAttribute dba = DbAttribute.GetDbAttribute(attrName);
                if (dba == null) return null;
                string val = "";
                return el.GetValidAsString(dba, ref val) ? val : null;
            }
            catch
            {
                return null;
            }
        }

        private static Dictionary<string, object> Fail(string code, string message)
        {
            Dictionary<string, object> d = new Dictionary<string, object>();
            d["ok"] = false;
            d["error_code"] = code;
            d["error"] = message;
            return d;
        }
    }
}
