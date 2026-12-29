using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using Aveva.Pdms.Database;
using Aveva.Pdms.Geometry;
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
            "NAME", "TYPE", "DESC", "PURP", "POS", "ORI", "SPREF", "CATREF", "MATREF", "PSPEC",
            "DTXR", "STYP", "MTXX", "WVOL",
            "XLEN", "YLEN", "ZLEN", "HEIG", "HEI", "DIAM", "BORE", "OWNER"
        };

        private static readonly string[] PipingCompAttrs = new string[]
        {
            "NAME", "TYPE", "DESC", "PURP", "POS", "ORI",
            "SPREF", "CATREF", "DETREF", "MATREF", "ISPEC", "CREF", "LSTUBE",
            "DTXR", "STYP", "MTXX", "SKEY", "SHOP",
            "ABORE", "LBORE", "ACON", "LCON", "ADIR", "LDIR", "APOS", "LPOS",
            "ARRIVE", "LEAVE", "ANGL", "RADI", "PARA", "WVOL"
        };

        private static readonly string[] BranchAttrs = new string[]
        {
            "NAME", "TYPE", "DESC", "PURP", "DUTY",
            "PSPEC", "ISPEC", "TSPEC", "TEMP", "PRES",
            "HBOR", "TBOR", "HCON", "TCON", "HPOS", "TPOS", "HDIR", "TDIR",
            "HREF", "TREF", "HSTUBE", "WVOL"
        };

        private static readonly string[] PipeAttrs = new string[]
        {
            "NAME", "TYPE", "DESC", "PURP", "DUTY",
            "PSPEC", "ISPEC", "TSPEC", "TEMP", "PRES", "BORE", "WVOL"
        };

        private static readonly string[] NozzleAttrs = new string[]
        {
            "NAME", "TYPE", "DESC", "PURP", "POS", "ORI",
            "CATREF", "SPREF", "CREF", "ISPEC", "DTXR", "MTXX",
            "HEIGHT", "TEMP", "PRES", "PARA", "WVOL"
        };

        private static readonly string[] EquiAttrs = new string[]
        {
            "NAME", "TYPE", "DESC", "PURP", "FUNC", "DUTY", "TEMP", "PRES",
            "POS", "ORI", "WVOL"
        };

        private static readonly string[] SectionAttrs = new string[]
        {
            "NAME", "TYPE", "DESC", "PURP", "ORI",
            "SPREF", "CATREF", "MATREF", "DTXR", "MTXX", "GRAD",
            "POSS", "POSE", "BANG", "JUSL", "CUTL", "WVOL"
        };

        private static readonly string[] CivilContainerAttrs = new string[]
        {
            "NAME", "TYPE", "DESC", "PURP", "POS", "ORI",
            "MATREF", "MTXX", "THICK", "HEIG", "HEI", "WVOL"
        };

        private static readonly string[] PrimitiveAttrs = new string[]
        {
            "NAME", "TYPE", "DESC", "POS", "ORI",
            "XLEN", "YLEN", "ZLEN", "HEIG", "HEI", "DIAM", "DTOP", "DBOT",
            "XTOP", "YTOP", "XBOT", "YBOT", "XOFF", "YOFF", "RINS", "ROUT",
            "ANGL", "RADI", "WVOL"
        };

        private static readonly HashSet<string> PipingCompTypeSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "VALV", "VALVE", "ELBO", "ELBOW", "BEND", "TEE", "REDU", "REDUCER",
            "FLAN", "FLANGE", "GASK", "GASKET", "INST", "INSTRUMENT",
            "CAP", "OLET", "UNIO", "UNION", "FILT", "FILTER",
            "PCOM", "ATTA", "FBLI", "COUP", "TRAP", "VTWA", "VFWA", "CROSS", "CROS"
        };

        private static readonly HashSet<string> PrimitiveTypeSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "BOX", "TREAD", "CYLI", "CYLINDER", "CONE", "SNOU", "SNOUT",
            "DISH", "PYRA", "PYRAMID", "CTOR", "CTORUS", "RTOR", "RTORUS",
            "EXTR", "EXTRUSION", "REVO", "REVOLUTION", "POHE", "NBOX", "NCYL", "NCYLI"
        };

        private static string[] SelectAttrsForType(string typeName)
        {
            if (string.IsNullOrEmpty(typeName)) return BatchDefaultAttrs;
            if (PipingCompTypeSet.Contains(typeName)) return PipingCompAttrs;
            if (string.Equals(typeName, "BRAN", StringComparison.OrdinalIgnoreCase)) return BranchAttrs;
            if (string.Equals(typeName, "PIPE", StringComparison.OrdinalIgnoreCase)) return PipeAttrs;
            if (string.Equals(typeName, "NOZZ", StringComparison.OrdinalIgnoreCase)) return NozzleAttrs;
            if (string.Equals(typeName, "EQUI", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(typeName, "SUBE", StringComparison.OrdinalIgnoreCase)) return EquiAttrs;
            if (string.Equals(typeName, "SCTN", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(typeName, "GENSEC", StringComparison.OrdinalIgnoreCase)) return SectionAttrs;
            if (PrimitiveTypeSet.Contains(typeName)) return PrimitiveAttrs;
            return CivilContainerAttrs;
        }

        private static readonly string[] BatchDefaultAttrs = new string[]
        {
            "NAME", "TYPE", "DESC", "PURP", "POS", "ORI", "SPREF", "CATREF", "MATREF", "PSPEC",
            "DTXR", "STYP", "MTXX", "SKEY", "ISPEC", "TSPEC", "LSTUBE", "HSTUBE", "WVOL",
            "XLEN", "YLEN", "ZLEN", "HEIG", "HEI", "DIAM", "DTOP", "DBOT",
            "XTOP", "YTOP", "XBOT", "YBOT", "XOFF", "YOFF", "RINS", "ROUT",
            "BORE", "ABORE", "LBORE", "ACON", "LCON", "ADIR", "LDIR", "APOS", "LPOS",
            "ANGL", "RADI", "PARA", "SHOP", "JUSL", "CUTL", "THICK", "HEIGHT",
            "HPOS", "TPOS", "HDIR", "TDIR", "HBOR", "TBOR", "HCON", "TCON",
            "HREF", "TREF", "CREF", "POSS", "POSE", "BANG", "ARRIVE", "LEAVE"
        };

        public static Dictionary<string, object> GetHealth()
        {
            Dictionary<string, object> res = new Dictionary<string, object>();
            res["ok"] = true;
            res["addin"] = "PdmsMcpAddin";
            res["version"] = "0.3.0";
            res["clr"] = Environment.Version.ToString();
            res["capabilities"] = new List<object>
            {
                "batch_query",
                "export_spec",
                "export_rvm",
                "elements_snapshot",
                "getwork",
                "rich_engineering_attrs",
                "real_ppoints",
                "spec_dtxr_mtxx"
            };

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
            return GetCurrentElementInfo(includeChildren, 200);
        }

        public static Dictionary<string, object> GetCurrentElementInfo(bool includeChildren, int childrenLimit)
        {
            DbElement ce = CurrentElement.Element;
            if (ce == null || ce.IsNull || !ce.IsValid)
                return Fail("NO_CE", "Current element (CE) is null or invalid.");

            Dictionary<string, object> res = new Dictionary<string, object>();
            res["ok"] = true;
            res["element"] = DescribeElement(ce, includeChildren, childrenLimit);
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
            return GetElementInfo(target, includeChildren, 200);
        }

        public static Dictionary<string, object> GetElementInfo(string target, bool includeChildren, int childrenLimit)
        {
            DbElement el = string.IsNullOrEmpty(target) ? CurrentElement.Element : ResolveElement(target);
            if (el == null || el.IsNull || !el.IsValid)
                return Fail("NOT_FOUND", "Element not found: " + target);

            Dictionary<string, object> res = new Dictionary<string, object>();
            res["ok"] = true;
            res["element"] = DescribeElement(el, includeChildren, childrenLimit);
            return res;
        }

        public static Dictionary<string, object> GetHierarchy(string target, int maxDepth, int maxNodes)
        {
            if (maxDepth < 1) maxDepth = 1;
            if (maxDepth > 8) maxDepth = 8;
            if (maxNodes < 1) maxNodes = 50;
            if (maxNodes > 5000) maxNodes = 5000;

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
                    if (el.GetValidAsString(dba, ref val) &&
                        !string.IsNullOrEmpty(val) &&
                        !string.Equals(val, "unset", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(val, "Nulref", StringComparison.OrdinalIgnoreCase))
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
        /// v0.3.0 高速只读批查：单次请求遍历整棵子树，按专业精确返回所有节点层级关系、世界坐标、管口拓扑与真实工程属性（零数据库写入）。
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

            bool hasCustomAttrs = (attrNames != null && attrNames.Count > 0);
            List<KeyValuePair<string, DbAttribute>> customResolved = null;
            Dictionary<string, DbAttribute> attrHandleCache = new Dictionary<string, DbAttribute>(StringComparer.OrdinalIgnoreCase);

            if (hasCustomAttrs)
            {
                customResolved = new List<KeyValuePair<string, DbAttribute>>();
                foreach (string raw in attrNames)
                {
                    if (string.IsNullOrEmpty(raw)) continue;
                    string up = raw.Trim().ToUpperInvariant();
                    DbAttribute dba = DbAttribute.GetDbAttribute(up);
                    if (dba != null)
                        customResolved.Add(new KeyValuePair<string, DbAttribute>(up, dba));
                }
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
                if (el == null || el.IsNull || !el.IsValid || SafeIsDeleted(el)) continue;

                string refno = GetRefNoString(el);
                string typeName = GetTypeName(el);
                Dictionary<string, object> rec = new Dictionary<string, object>();
                rec["refno"] = refno;
                rec["parent_refno"] = item.ParentRefNo;
                rec["depth"] = item.Depth;
                rec["type"] = typeName;
                rec["name"] = GetSafeAttr(el, "NAME");

                Dictionary<string, object> ad = new Dictionary<string, object>();
                if (hasCustomAttrs)
                {
                    for (int i = 0; i < customResolved.Count; i++)
                    {
                        KeyValuePair<string, DbAttribute> kv = customResolved[i];
                        try
                        {
                            string val = "";
                            if (el.GetValidAsString(kv.Value, ref val) && !string.IsNullOrEmpty(val))
                                ad[kv.Key] = val;
                        }
                        catch { }
                    }
                }
                else
                {
                    string[] typeAttrs = SelectAttrsForType(typeName);
                    for (int i = 0; i < typeAttrs.Length; i++)
                    {
                        string an = typeAttrs[i];
                        DbAttribute dba;
                        if (!attrHandleCache.TryGetValue(an, out dba))
                        {
                            dba = DbAttribute.GetDbAttribute(an);
                            attrHandleCache[an] = dba;
                        }
                        if (dba == null) continue;
                        try
                        {
                            string val = "";
                            if (el.GetValidAsString(dba, ref val) &&
                                !string.IsNullOrEmpty(val) &&
                                !string.Equals(val, "unset", StringComparison.OrdinalIgnoreCase) &&
                                !string.Equals(val, "Nulref", StringComparison.OrdinalIgnoreCase))
                            {
                                ad[an] = val;
                            }
                        }
                        catch { }
                    }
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
                        string detref = GetSafeAttr(cur, "DETREF") ?? "";
                        string matxt = GetSafeAttr(cur, "MATXT") ?? "";
                        string dtxr = GetSafeAttr(cur, "DTXR") ?? "";
                        string mtxx = GetSafeAttr(cur, "MTXX") ?? "";
                        string styp = GetSafeAttr(cur, "STYP") ?? GetSafeAttr(cur, "STYPE") ?? "";
                        string skey = GetSafeAttr(cur, "SKEY") ?? "";
                        string desc = !string.IsNullOrEmpty(dtxr) && !string.Equals(dtxr, "unset", StringComparison.OrdinalIgnoreCase)
                            ? dtxr
                            : (GetSafeAttr(cur, "DESC") ?? "");
                        string gtype = GetSafeAttr(cur, "TYPE") ?? "";
                        string pbor0 = GetSafeAttr(cur, "PBOR0") ?? GetSafeAttr(cur, "BORE") ?? "";
                        string pbor2 = GetSafeAttr(cur, "PBOR2") ?? "";
                        string conn = GetSafeAttr(cur, "PCON0") ?? GetSafeAttr(cur, "CONN") ?? "";
                        string para = "";

                        // 顺着 CATREF 读取真实几何类型 GTYPE 与真实参数列表 PARA（含外径/壁厚/面距/法兰外径）
                        if (!string.IsNullOrEmpty(catref))
                        {
                            try
                            {
                                DbElement catEl = DbElement.GetElement(catref);
                                if (catEl != null && !catEl.IsNull && catEl.IsValid)
                                {
                                    string cg = GetSafeAttr(catEl, "GTYPE");
                                    if (!string.IsNullOrEmpty(cg)) gtype = cg;
                                    string cp = GetSafeAttr(catEl, "PARA");
                                    if (!string.IsNullOrEmpty(cp))
                                    {
                                        para = cp;
                                        if (string.IsNullOrEmpty(pbor0)) pbor0 = cp;
                                    }
                                    if (string.IsNullOrEmpty(skey))
                                        skey = GetSafeAttr(catEl, "SKEY") ?? "";
                                }
                            }
                            catch { }
                        }

                        Dictionary<string, object> row = new Dictionary<string, object>();
                        row["spref"] = spref;
                        row["catref"] = catref;
                        row["detref"] = detref;
                        row["matxt"] = matxt;
                        row["gtype"] = gtype;
                        row["stype"] = !string.IsNullOrEmpty(styp) && !string.Equals(styp, "unset", StringComparison.OrdinalIgnoreCase) ? styp : "DEFAULT";
                        row["dtxr"] = dtxr;
                        row["mtxx"] = mtxx;
                        row["skey"] = skey;
                        row["para"] = para;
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
                spDict["truncated"] = (q.Count > 0);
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
            sb.AppendLine("EXPORT ENCODING BINARY");
            sb.AppendLine("handle any");
            sb.AppendLine("endhandle");
            sb.AppendLine("EXPORT HOLES ON");
            sb.AppendLine("handle any");
            sb.AppendLine("endhandle");
            sb.AppendLine(autocolour ? "EXPORT AUTOCOLOUR ON" : "EXPORT AUTOCOLOUR OFF");
            sb.AppendLine("handle any");
            sb.AppendLine("endhandle");
            string[] repreLines = new string[]
            {
                "REPRE LEVEL 6",
                "REPRE LEVEL PIPE 6",
                "REPRE LEVEL NOZZ 6",
                "REPRE LEVEL STRU 6",
                "REPRE HOLES ON",
                "REPRE TUBE ON",
                "REPRE OBST OFF",
                "REPRE INSU OFF"
            };
            for (int r = 0; r < repreLines.Length; r++)
            {
                sb.AppendLine(repreLines[r]);
                sb.AppendLine("handle any");
                sb.AppendLine("endhandle");
            }
            for (int i = 0; i < safeTargets.Count; i++)
            {
                sb.AppendLine("EXPORT " + safeTargets[i]);
                sb.AppendLine("handle any");
                sb.AppendLine("endhandle");
            }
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

        /// <summary>
        /// v0.3.0 纯只读团队协同刷新：检查设计库是否存在他人新提交（LatestSession > CurrentSession），仅在有新会话或 force=true 时调用 MDB.GetWork()。
        /// </summary>
        public static Dictionary<string, object> CheckOrRunGetWork(bool force)
        {
            Dictionary<string, object> res = new Dictionary<string, object>();
            MDB mdb = MDB.CurrentMDB;
            if (mdb == null)
                return Fail("NO_MDB", "Current MDB is not open.");

            List<object> staleDbs = new List<object>();
            bool hasNewer = false;
            try
            {
                Db[] dbs = mdb.GetDBArray(DbType.Design);
                if (dbs != null)
                {
                    for (int i = 0; i < dbs.Length; i++)
                    {
                        Db db = dbs[i];
                        if (db == null) continue;
                        try
                        {
                            DbSession cur = db.CurrentSession;
                            DbSession latest = db.LatestSessionOnDb;
                            int curNo = cur != null ? cur.SessionNumber : 0;
                            int latNo = latest != null ? latest.SessionNumber : curNo;
                            if (latNo > curNo)
                            {
                                hasNewer = true;
                                Dictionary<string, object> dInfo = new Dictionary<string, object>();
                                dInfo["name"] = db.Name;
                                dInfo["number"] = db.Number;
                                dInfo["current_session"] = curNo;
                                dInfo["latest_session"] = latNo;
                                staleDbs.Add(dInfo);
                            }
                        }
                        catch { }
                    }
                }
            }
            catch { }

            bool didGetWork = false;
            if (force || hasNewer)
            {
                try
                {
                    didGetWork = mdb.GetWork();
                }
                catch (Exception ex)
                {
                    return Fail("GETWORK_ERROR", "MDB.GetWork failed: " + ex.Message);
                }
            }

            res["ok"] = true;
            res["has_newer_sessions"] = hasNewer;
            res["did_getwork"] = didGetWork;
            res["updated_dbs"] = staleDbs;
            return res;
        }

        private sealed class SnapQueueItem
        {
            public readonly DbElement Element;
            public readonly string KnownParentRef;
            public readonly int KnownOrderIndex;

            public SnapQueueItem(DbElement el, string parentRef, int orderIdx)
            {
                Element = el;
                KnownParentRef = parentRef;
                KnownOrderIndex = orderIdx;
            }
        }

        /// <summary>
        /// v0.3.0 高速纯只读结构化快照接口：BFS 直传父引用与子顺位（消除 O(N^2) 扫描），
        /// 一次返回世界坐标 (WPOS)、精确 3x3 世界旋转轴 (WORI)、真实 P-Points 端面坐标/方向及全专业工程属性。
        /// </summary>
        public static Dictionary<string, object> GetElementsSnapshot(
            List<string> targets,
            bool includeChildren,
            bool includeAncestors,
            int maxNodes)
        {
            if (maxNodes < 1) maxNodes = 200;
            if (maxNodes > 5000) maxNodes = 5000;

            DbElement world = null;
            try
            {
                MDB mdb = MDB.CurrentMDB;
                if (mdb != null) world = mdb.GetFirstWorld(DbType.Design);
            }
            catch { }

            List<DbElement> roots = new List<DbElement>();
            if (targets == null || targets.Count == 0)
            {
                DbElement ce = CurrentElement.Element;
                if (ce != null && !ce.IsNull && ce.IsValid) roots.Add(ce);
            }
            else
            {
                for (int i = 0; i < targets.Count; i++)
                {
                    DbElement el = ResolveElement(targets[i]);
                    if (el != null && !el.IsNull && el.IsValid && !SafeIsDeleted(el))
                        roots.Add(el);
                }
            }

            List<object> snapshots = new List<object>();
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            bool truncated = false;
            Queue<SnapQueueItem> q = new Queue<SnapQueueItem>();
            for (int i = 0; i < roots.Count; i++) q.Enqueue(new SnapQueueItem(roots[i], null, -1));

            while (q.Count > 0)
            {
                if (snapshots.Count >= maxNodes)
                {
                    truncated = true;
                    break;
                }
                SnapQueueItem item = q.Dequeue();
                DbElement el = item.Element;
                if (el == null || el.IsNull || !el.IsValid || SafeIsDeleted(el)) continue;
                string rn = GetRefNoString(el);
                if (string.IsNullOrEmpty(rn) || seen.Contains(rn)) continue;
                seen.Add(rn);

                DbElement[] kids = null;
                bool isBranch = string.Equals(GetTypeName(el), "BRAN", StringComparison.OrdinalIgnoreCase);
                if (includeChildren || isBranch)
                {
                    try { kids = el.Members(); } catch { kids = null; }
                }

                snapshots.Add(BuildElementSnapshot(
                    el,
                    includeAncestors,
                    isBranch || includeChildren,
                    world,
                    item.KnownParentRef,
                    item.KnownOrderIndex,
                    kids));

                if (includeChildren && kids != null)
                {
                    for (int i = 0; i < kids.Length; i++)
                        q.Enqueue(new SnapQueueItem(kids[i], rn, i));
                }
            }

            Dictionary<string, object> res = new Dictionary<string, object>();
            res["ok"] = true;
            res["count"] = snapshots.Count;
            res["truncated"] = truncated;
            res["snapshots"] = snapshots;
            return res;
        }

        private static bool SafeIsDeleted(DbElement el)
        {
            try { return el.IsDeleted; }
            catch { return false; }
        }

        private static Dictionary<string, object> BuildElementSnapshot(
            DbElement el,
            bool includeAncestors,
            bool includeMemberRefnos,
            DbElement world,
            string knownParentRef,
            int knownOrderIndex,
            DbElement[] preloadedKids)
        {
            string refno = GetRefNoString(el);
            string typeName = GetTypeName(el);
            string name = GetSafeAttr(el, "NAME");
            string parentRefno = knownParentRef;
            int orderIndex = knownOrderIndex >= 0 ? knownOrderIndex : 0;

            if (string.IsNullOrEmpty(parentRefno) || knownOrderIndex < 0)
            {
                try
                {
                    DbElement owner = el.Owner;
                    if (owner != null && !owner.IsNull && owner.IsValid)
                    {
                        parentRefno = GetRefNoString(owner);
                        if (knownOrderIndex < 0)
                        {
                            try
                            {
                                DbElement[] sibs = owner.Members();
                                if (sibs != null)
                                {
                                    for (int i = 0; i < sibs.Length; i++)
                                    {
                                        if (string.Equals(GetRefNoString(sibs[i]), refno, StringComparison.OrdinalIgnoreCase))
                                        {
                                            orderIndex = i;
                                            break;
                                        }
                                    }
                                }
                            }
                            catch { }
                        }
                    }
                }
                catch { }
            }

            Dictionary<string, object> snap = new Dictionary<string, object>();
            snap["refno"] = refno;
            snap["parent_refno"] = parentRefno;
            snap["order_index"] = orderIndex;
            snap["type"] = typeName;
            snap["name"] = name;

            // 1. 精确世界坐标 (WPOS) 与世界 3x3 旋转轴 (WORI)
            List<object> wpos = TryGetWorldPos(el, "POS", world);
            if (wpos != null) snap["world_pos"] = wpos;

            List<object> waxes = TryGetWorldAxes(el, "ORI", world);
            if (waxes != null) snap["world_axes"] = waxes;

            // 对 BRAN / SCTN / 管件 / 管口补充精确世界端面坐标与世界方向（真实 P-Points 零推算）
            if (string.Equals(typeName, "BRAN", StringComparison.OrdinalIgnoreCase))
            {
                List<object> hp = TryGetWorldPos(el, "HPOS", world);
                List<object> tp = TryGetWorldPos(el, "TPOS", world);
                List<object> hd = TryGetWorldDir(el, "HDIR", world);
                List<object> td = TryGetWorldDir(el, "TDIR", world);
                if (hp != null) snap["hpos_world"] = hp;
                if (tp != null) snap["tpos_world"] = tp;
                if (hd != null) snap["hdir_world"] = hd;
                if (td != null) snap["tdir_world"] = td;
            }
            else if (string.Equals(typeName, "SCTN", StringComparison.OrdinalIgnoreCase) ||
                     string.Equals(typeName, "GENSEC", StringComparison.OrdinalIgnoreCase))
            {
                List<object> ps = TryGetWorldPos(el, "POSS", world);
                List<object> pe = TryGetWorldPos(el, "POSE", world);
                if (ps != null) snap["poss_world"] = ps;
                if (pe != null) snap["pose_world"] = pe;
            }
            else if (PipingCompTypeSet.Contains(typeName))
            {
                List<object> ap = TryGetWorldPos(el, "APOS", world);
                List<object> lp = TryGetWorldPos(el, "LPOS", world);
                List<object> adir = TryGetWorldDir(el, "ADIR", world);
                List<object> ldir = TryGetWorldDir(el, "LDIR", world);
                if (ap != null) snap["apos_world"] = ap;
                if (lp != null) snap["lpos_world"] = lp;
                if (adir != null) snap["adir_world"] = adir;
                if (ldir != null) snap["ldir_world"] = ldir;
                if (string.Equals(typeName, "TEE", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(typeName, "OLET", StringComparison.OrdinalIgnoreCase))
                {
                    List<object> p3 = TryGetWorldPosIndexed(el, "PPOS", 3, world);
                    List<object> p3d = TryGetWorldDirIndexed(el, "PDIR", 3, world);
                    if (p3 != null) snap["p3_world"] = p3;
                    if (p3d != null) snap["p3dir_world"] = p3d;
                }
            }
            else if (string.Equals(typeName, "NOZZ", StringComparison.OrdinalIgnoreCase))
            {
                List<object> np1 = TryGetWorldPosIndexed(el, "PPOS", 1, world);
                List<object> np1d = TryGetWorldDirIndexed(el, "PDIR", 1, world);
                if (np1 != null) snap["p1_world"] = np1;
                if (np1d != null) snap["p1dir_world"] = np1d;
            }

            // 2. 按专业精确采集真实工程与几何属性（全量抓取 DTXR/STYP/MTXX/WVOL/PARA 等）
            string[] attrList = SelectAttrsForType(typeName);
            Dictionary<string, object> attrs = new Dictionary<string, object>();
            for (int i = 0; i < attrList.Length; i++)
            {
                string an = attrList[i];
                string val = GetSafeAttr(el, an);
                if (!string.IsNullOrEmpty(val) &&
                    !string.Equals(val, "unset", StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals(val, "Nulref", StringComparison.OrdinalIgnoreCase))
                {
                    attrs[an] = val;
                }
            }
            snap["attributes"] = attrs;

            // 3. 可选祖先链（按从顶层 SITE 到直接父级排序，便于完整还原所属容器层级）
            if (includeAncestors)
            {
                List<object> ancestors = new List<object>();
                try
                {
                    DbElement cur = el.Owner;
                    int guard = 0;
                    while (cur != null && !cur.IsNull && cur.IsValid && guard++ < 16)
                    {
                        string ct = GetTypeName(cur);
                        if (string.Equals(ct, "WORL", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(ct, "WORLD", StringComparison.OrdinalIgnoreCase))
                            break;
                        string crn = GetRefNoString(cur);
                        string cprn = null;
                        try
                        {
                            DbElement co = cur.Owner;
                            if (co != null && !co.IsNull && co.IsValid)
                            {
                                string cot = GetTypeName(co);
                                if (!string.Equals(cot, "WORL", StringComparison.OrdinalIgnoreCase) &&
                                    !string.Equals(cot, "WORLD", StringComparison.OrdinalIgnoreCase))
                                    cprn = GetRefNoString(co);
                            }
                        }
                        catch { }
                        Dictionary<string, object> anc = new Dictionary<string, object>();
                        anc["refno"] = crn;
                        anc["parent_refno"] = cprn;
                        anc["type"] = ct;
                        anc["name"] = GetSafeAttr(cur, "NAME");
                        List<object> awp = TryGetWorldPos(cur, "POS", world);
                        if (awp != null) anc["world_pos"] = awp;
                        List<object> awa = TryGetWorldAxes(cur, "ORI", world);
                        if (awa != null) anc["world_axes"] = awa;
                        ancestors.Add(anc);
                        cur = cur.Owner;
                    }
                    ancestors.Reverse();
                }
                catch { }
                snap["ancestors"] = ancestors;
            }

            // 4. 可选有序子成员 RefNo 列表（确保 BRAN 内管件顺位与 PDMS 100% 一致）
            if (includeMemberRefnos)
            {
                List<object> mrefs = new List<object>();
                try
                {
                    DbElement[] kids = preloadedKids != null ? preloadedKids : el.Members();
                    if (kids != null)
                    {
                        int lim = Math.Min(kids.Length, 1000);
                        for (int i = 0; i < lim; i++)
                        {
                            string krn = GetRefNoString(kids[i]);
                            if (!string.IsNullOrEmpty(krn)) mrefs.Add(krn);
                        }
                    }
                }
                catch { }
                snap["member_refnos"] = mrefs;
            }

            return snap;
        }

        private static List<object> TryGetWorldPos(DbElement el, string attrName, DbElement world)
        {
            return TryGetWorldPosIndexed(el, attrName, 0, world);
        }

        private static List<object> TryGetWorldPosIndexed(DbElement el, string attrName, int index, DbElement world)
        {
            try
            {
                DbAttribute dba = DbAttribute.GetDbAttribute(attrName);
                if (dba == null || !el.IsAttributeValid(dba)) return null;
                Position p = (world != null && !world.IsNull && world.IsValid)
                    ? el.GetPosition(dba, index, world)
                    : el.GetPosition(dba, index);
                if (p == null) return null;
                return new List<object>
                {
                    Math.Round(p.X, 3),
                    Math.Round(p.Y, 3),
                    Math.Round(p.Z, 3)
                };
            }
            catch { return null; }
        }

        private static List<object> TryGetWorldAxes(DbElement el, string attrName, DbElement world)
        {
            try
            {
                DbAttribute dba = DbAttribute.GetDbAttribute(attrName);
                if (dba == null || !el.IsAttributeValid(dba)) return null;
                Orientation ori = (world != null && !world.IsNull && world.IsValid)
                    ? el.GetOrientation(dba, 0, world)
                    : el.GetOrientation(dba);
                if (ori == null) return null;
                Direction xd = ori.XDir();
                Direction yd = ori.YDir();
                Direction zd = ori.ZDir();
                if (xd == null || yd == null || zd == null) return null;
                return new List<object>
                {
                    new List<object> { Math.Round(xd.East, 6), Math.Round(xd.North, 6), Math.Round(xd.Up, 6) },
                    new List<object> { Math.Round(yd.East, 6), Math.Round(yd.North, 6), Math.Round(yd.Up, 6) },
                    new List<object> { Math.Round(zd.East, 6), Math.Round(zd.North, 6), Math.Round(zd.Up, 6) }
                };
            }
            catch { return null; }
        }

        private static List<object> TryGetWorldDir(DbElement el, string attrName, DbElement world)
        {
            return TryGetWorldDirIndexed(el, attrName, 0, world);
        }

        private static List<object> TryGetWorldDirIndexed(DbElement el, string attrName, int index, DbElement world)
        {
            try
            {
                DbAttribute dba = DbAttribute.GetDbAttribute(attrName);
                if (dba == null || !el.IsAttributeValid(dba)) return null;
                Direction d = (world != null && !world.IsNull && world.IsValid)
                    ? el.GetDirection(dba, index, world)
                    : el.GetDirection(dba, index);
                if (d == null) return null;
                return new List<object>
                {
                    Math.Round(d.East, 6),
                    Math.Round(d.North, 6),
                    Math.Round(d.Up, 6)
                };
            }
            catch { return null; }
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

        private static Dictionary<string, object> DescribeElement(DbElement el, bool includeChildren, int childrenLimit)
        {
            if (childrenLimit < 1) childrenLimit = 50;
            if (childrenLimit > 1000) childrenLimit = 1000;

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
                if (!string.IsNullOrEmpty(val) &&
                    !string.Equals(val, "unset", StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals(val, "Nulref", StringComparison.OrdinalIgnoreCase))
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
                        int limit = Math.Min(members.Length, childrenLimit);
                        for (int i = 0; i < limit; i++)
                            children.Add(SummarizeElement(members[i]));
                        d["children_total"] = members.Length;
                        d["children_truncated"] = (members.Length > limit);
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
