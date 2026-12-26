using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;

namespace JavaHeapDumpTool
{
    // =========================================================================
    // Eclipse MAT: how a leak suspect is held, and how large its holders were in each dump
    // =========================================================================

    // One object of the path from an accumulation point to its GC root.
    public class EclipseMatPathNode
    {
        public string FieldName { get; set; }    // the field of this object that refers to the previous node
        public string ClassName { get; set; }    // array lengths are removed: byte[]
        public string DisplayName { get; set; }  // byte[524288]
        public bool IsClassObject { get; set; }  // the field is static
        public string Label { get; set; }        // thread name, module name, ...
        public string GcRoot { get; set; }       // "Thread", "System Class", ...; "" when it is not a root
        public long ShallowBytes { get; set; }
        public long RetainedBytes { get; set; }
        public int OtherReferrers { get; set; }  // further objects that refer to the previous node
    }

    public class EclipseMatClassShare
    {
        public string ClassName { get; set; }
        public long Objects { get; set; }
        public long ShallowBytes { get; set; }
    }

    public class EclipseMatSuspectDetail
    {
        public string Phase { get; set; }        // "After", or "Before → During" for suspects2
        public bool IsDelta { get { return Phase != null && Phase.IndexOf('→') >= 0; } }
        public int SuspectIndex { get; set; }
        public string Subject { get; set; }      // short name of the suspect
        public double OccupiedPercent { get; set; }
        public long OccupiedBytes { get; set; }
        public List<EclipseMatPathNode> Path { get; set; } // accumulation point first
        public List<EclipseMatClassShare> Classes { get; set; }

        // The program element that keeps the data: "static", "instance", "threadlocal", "local" or "".
        public string HolderKind { get; set; }
        public string HolderClass { get; set; }
        public string HolderMember { get; set; }
        public string HolderThread { get; set; }
        // Fields that lead from the held object to the accumulation point: ".cache\n.map".
        public string HolderSteps { get; set; }
        // The first program element above the accumulation point (index in Path, -1 = none).
        public int HolderIndex { get; set; }

        public EclipseMatSuspectDetail()
        {
            Path = new List<EclipseMatPathNode>();
            Classes = new List<EclipseMatClassShare>();
            HolderKind = HolderClass = HolderMember = HolderThread = HolderSteps = "";
            HolderIndex = -1;
        }
    }

    // Retained size of one holder in each dump. null = MAT did not list it, which is not zero.
    public class EclipseMatHolderSize
    {
        public string Name { get; set; }
        public long? BeforeBytes { get; set; }
        public long? DuringBytes { get; set; }
        public long? AfterBytes { get; set; }
    }

    // First column of a MAT result table. Tree tables put their branches in front of the icon.
    internal sealed class MatNameCell
    {
        public int Depth;
        public string Field = "";
        public string Text = "";
        public string ClassName = "";
        public bool IsClassObject;
        public string Label = "";
        public string GcRoot = "";

        private static readonly Regex ItemRegex = new Regex(@"<li\b[^>]*>(.*?)</li>", RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline);
        private static readonly Regex LinkRegex = new Regex(@"<a\b[^>]*>(.*?)</a>", RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline);
        private static readonly Regex StrongRegex = new Regex(@"<strong>(.*?)</strong>", RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline);
        private static readonly Regex BreakRegex = new Regex(@"<br\b[^>]*>", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex AddressRegex = new Regex(@"\s*@\s*0x[0-9a-fA-F]+\s*", RegexOptions.Compiled);
        private static readonly Regex ArrayLengthRegex = new Regex(@"\[\d+\]", RegexOptions.Compiled);

        public static MatNameCell Parse(string html)
        {
            MatNameCell cell = new MatNameCell();
            Match item = ItemRegex.Match(html);
            int icon = html.IndexOf('<');
            cell.Depth = icon > 0 && item.Success ? html.Substring(0, icon).Trim().Length : 0;
            string body = item.Success ? item.Groups[1].Value : html;
            // Package tables write "name<br><a>All 2 objects</a>", class tables "<a>name</a><br><a>First 10 of 20 objects</a>".
            Match lineBreak = BreakRegex.Match(body);
            if (lineBreak.Success) body = body.Substring(0, lineBreak.Index);
            Match link = LinkRegex.Match(body);
            if (link.Success && item.Success)
            {
                Match field = StrongRegex.Match(body.Substring(0, link.Index));
                if (field.Success) cell.Field = EclipseMatReportParser.StripHtml(field.Groups[1].Value);
                Match root = StrongRegex.Match(body.Substring(link.Index + link.Length));
                if (root.Success) cell.GcRoot = EclipseMatReportParser.StripHtml(root.Groups[1].Value);
            }
            cell.SetName(EclipseMatReportParser.StripHtml(link.Success ? link.Groups[1].Value : body));
            return cell;
        }

        // "class a.B @ 0x1", "a.B @ 0x1 label" or, in comparison reports, "a.B label".
        public void SetName(string text)
        {
            Text = AddressRegex.Replace(text, " ").Trim();
            IsClassObject = Text.StartsWith("class ", StringComparison.Ordinal);
            string name = IsClassObject ? Text.Substring(6) : Text;
            int space = name.IndexOf(' ');
            // "<system class loader>" is one name.
            if (space > 0 && name[0] != '<')
            {
                Label = name.Substring(space + 1).Trim();
                name = name.Substring(0, space);
            }
            ClassName = ClassClassifier.NormalizeHiddenClassSuffix(ArrayLengthRegex.Replace(name, "[]"));
        }

        public string DisplayName
        {
            get
            {
                string name = IsClassObject ? Text.Substring(6) : Text;
                int space = name.IndexOf(' ');
                return space > 0 && name[0] != '<' ? name.Substring(0, space) : name;
            }
        }
    }

    internal static class EclipseMatDetailParser
    {
        private static readonly Regex TitleRegex = new Regex(@"<title>\s*Problem Suspect (\d+)\s*</title>", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex TableRegex = new Regex(@"<table\b[^>]*>(.*?)</table>", RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline);
        private static readonly Regex RowRegex = new Regex(@"<tr\b([^>]*)>(.*?)</tr>", RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline);
        private static readonly Regex CellRegex = new Regex(@"<(td|th)\b[^>]*>(.*?)</\1>", RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline);
        // The first emphasised name of the description: "The class <strong><q>a.B</q></strong>", "The thread <strong>java.lang.Thread @ 0x1 main</strong>".
        private static readonly Regex SubjectRegex = new Regex(@"<strong>(.*?)</strong>|<q>(.*?)</q>", RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.Singleline);
        private static readonly Regex TotalRegex = new Regex(@"^Total:\s*(?:[\d,]+ of )?([\d,]+) entries", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex InstancesRegex = new Regex(@"([\d,]+) instances of", RegexOptions.Compiled | RegexOptions.IgnoreCase);

        private sealed class Row
        {
            public MatNameCell Name;
            public string[] Cells;
        }

        private static List<Row> ReadTable(string tableHtml, out string[] headers)
        {
            headers = new string[0];
            List<Row> rows = new List<Row>();
            foreach (Match tr in RowRegex.Matches(tableHtml))
            {
                MatchCollection cells = CellRegex.Matches(tr.Groups[2].Value);
                if (cells.Count == 0) continue;
                string[] text = new string[cells.Count];
                for (int i = 0; i < cells.Count; i++) text[i] = EclipseMatReportParser.StripHtml(cells[i].Groups[2].Value);
                if (cells[0].Groups[1].Value.Equals("th", StringComparison.OrdinalIgnoreCase)) { headers = text; continue; }
                rows.Add(new Row { Name = MatNameCell.Parse(cells[0].Groups[2].Value), Cells = text });
            }
            return rows;
        }

        private static List<Row> TableAfter(string html, string heading, out string[] headers)
        {
            headers = new string[0];
            int start = html.IndexOf(heading, StringComparison.OrdinalIgnoreCase);
            if (start < 0) return new List<Row>();
            Match table = TableRegex.Match(html, start);
            return table.Success ? ReadTable(table.Groups[1].Value, out headers) : new List<Row>();
        }

        private static int Column(string[] headers, string name)
        {
            return Array.FindIndex(headers, delegate(string h) { return h.Equals(name, StringComparison.OrdinalIgnoreCase); });
        }

        private static long? Number(Row row, int column)
        {
            long value;
            return column >= 0 && column < row.Cells.Length && EclipseMatReportParser.TryParseSignedByteSize(row.Cells[column], out value)
                ? (long?)value : null;
        }

        public static List<EclipseMatSuspectDetail> ParseSuspects(Dictionary<string, string> pages, string phase, List<EclipseMatSuspectItem> items)
        {
            List<EclipseMatSuspectDetail> details = new List<EclipseMatSuspectDetail>();
            foreach (string html in pages.Values)
            {
                Match title = TitleRegex.Match(html);
                int index;
                if (!title.Success || !int.TryParse(title.Groups[1].Value, out index)) continue;
                EclipseMatSuspectDetail detail = new EclipseMatSuspectDetail { Phase = phase, SuspectIndex = index };
                foreach (EclipseMatSuspectItem item in items)
                    if (item.SuspectIndex == index) { detail.OccupiedPercent = item.OccupiedPercent; detail.OccupiedBytes = item.OccupiedBytes; }
                Match named = SubjectRegex.Match(html);
                MatNameCell subject = new MatNameCell();
                subject.SetName(EclipseMatReportParser.StripHtml(named.Success ? named.Value : "Problem Suspect " + index));
                Match instances = InstancesRegex.Match(EclipseMatReportParser.StripHtml(named.Success ? html.Substring(0, named.Index) : ""));
                detail.Subject = !named.Success ? subject.Text : HeapContentInspector.SimpleName(subject.ClassName) +
                    (instances.Success ? " × " + instances.Groups[1].Value : subject.Label.Length > 0 ? " " + subject.Label : "");
                ReadPath(html, detail);
                ReadClasses(html, detail);
                FindHolder(detail);
                details.Add(detail);
            }
            details.Sort(delegate(EclipseMatSuspectDetail a, EclipseMatSuspectDetail b) { return a.SuspectIndex.CompareTo(b.SuspectIndex); });
            return details;
        }

        private static void ReadPath(string html, EclipseMatSuspectDetail detail)
        {
            string[] headers;
            List<Row> rows = TableAfter(html, "Shortest Paths To the Accumulation Point", out headers);
            int shallow = Column(headers, "Shallow Heap"), retained = Column(headers, "Retained Heap");
            int current = rows.Count > 0 ? 0 : -1, others = 0;
            while (current >= 0)
            {
                Row row = rows[current];
                detail.Path.Add(new EclipseMatPathNode
                {
                    FieldName = row.Name.Field, ClassName = row.Name.ClassName, DisplayName = row.Name.DisplayName,
                    IsClassObject = row.Name.IsClassObject, Label = row.Name.Label, GcRoot = row.Name.GcRoot,
                    ShallowBytes = Number(row, shallow) ?? 0, RetainedBytes = Number(row, retained) ?? 0, OtherReferrers = others
                });
                // Several objects can refer to the same node. Follow the branch that MAT expanded,
                // then one that ends at a GC root.
                int best = -1, bestRank = -1, count = 0;
                for (int i = current + 1; i < rows.Count && rows[i].Name.Depth > row.Name.Depth; i++)
                {
                    if (rows[i].Name.Depth != row.Name.Depth + 1) continue;
                    Match total = TotalRegex.Match(rows[i].Name.Text);
                    if (total.Success)
                    {
                        long totalCount;
                        if (long.TryParse(total.Groups[1].Value.Replace(",", ""), NumberStyles.Integer, CultureInfo.InvariantCulture, out totalCount))
                            count = Math.Max(count, (int)Math.Min(totalCount, (long)int.MaxValue));
                        continue;
                    }
                    count++;
                    int rank = i + 1 < rows.Count && rows[i + 1].Name.Depth > rows[i].Name.Depth ? 3
                        : rows[i].Name.GcRoot == "System Class" ? 2 : rows[i].Name.GcRoot.Length > 0 ? 1 : 0;
                    if (rank > bestRank) { best = i; bestRank = rank; }
                }
                others = Math.Max(0, count - 1);
                current = best;
            }
        }

        private static void ReadClasses(string html, EclipseMatSuspectDetail detail)
        {
            string[] headers;
            foreach (Row row in TableAfter(html, "All Accumulated Objects by Class", out headers))
            {
                long? objects = Number(row, Column(headers, "Objects")), shallow = Number(row, Column(headers, "Shallow Heap"));
                if (objects.HasValue && shallow.HasValue && !row.Name.Text.StartsWith("Total:", StringComparison.Ordinal) && row.Name.Text.Length > 0)
                    detail.Classes.Add(new EclipseMatClassShare { ClassName = row.Name.ClassName, Objects = objects.Value, ShallowBytes = shallow.Value });
            }
        }

        private static bool IsNamedField(EclipseMatPathNode node)
        {
            return node.FieldName.Length > 0 && node.FieldName[0] != '[' && node.FieldName[0] != '<';
        }

        // Skip the collection's own nodes and stop at the first program element that a developer can look up.
        private static void FindHolder(EclipseMatSuspectDetail d)
        {
            int program = -1, local = -1, value = -1;
            for (int i = d.Path.Count - 1; i > 0; i--)
            {
                EclipseMatPathNode node = d.Path[i];
                if (IsNamedField(node) && !ClassClassifier.IsJdkClass(ClassClassifier.ExtractBaseClassName(node.ClassName))) program = i;
                if (node.FieldName == "<Java Local>") local = i;
                if (node.FieldName == "value" && node.ClassName == "java.lang.ThreadLocal$ThreadLocalMap$Entry") value = i;
            }
            int holder = value;
            if (value > 0)
            {
                d.HolderKind = "threadlocal";
                d.HolderClass = d.Path[value - 1].ClassName;
                foreach (EclipseMatPathNode node in d.Path)
                    if (node.FieldName == "threadLocals" || node.FieldName == "inheritableThreadLocals") d.HolderThread = node.Label;
            }
            else
            {
                // A static field that is reached through named fields only is the same place in every dump.
                // An array index or a local variable is not.
                for (int i = Math.Max(1, program); i < d.Path.Count && IsNamedField(d.Path[i]); i++)
                    if (d.Path[i].IsClassObject) { holder = i; break; }
                if (holder < 0) holder = program > 0 ? program : local;
                if (holder < 0) return;
                EclipseMatPathNode node = d.Path[holder];
                bool isLocal = holder == local;
                d.HolderKind = isLocal ? "local" : node.IsClassObject ? "static" : "instance";
                d.HolderClass = isLocal ? d.Path[holder - 1].ClassName : node.ClassName;
                d.HolderMember = isLocal ? "" : node.FieldName;
                d.HolderThread = isLocal ? node.Label : "";
            }
            d.HolderIndex = program > 0 ? program : holder;
            for (int i = holder - 1; i > 0 && IsNamedField(d.Path[i]); i--)
                d.HolderSteps += (d.HolderSteps.Length == 0 ? "." : "\n.") + d.Path[i].FieldName;
        }

        // =====================================================================
        // Retained size of a holder in each dump
        // =====================================================================

        // phase: 0 = Before, 1 = During, 2 = After. Two classes loaded under one name keep the larger value.
        private static void Add(Dictionary<string, EclipseMatHolderSize> sizes, string name, int phase, long bytes)
        {
            EclipseMatHolderSize size;
            if (!sizes.TryGetValue(name, out size)) sizes.Add(name, size = new EclipseMatHolderSize { Name = name });
            if (phase == 0) size.BeforeBytes = Math.Max(size.BeforeBytes ?? 0, bytes);
            else if (phase == 1) size.DuringBytes = Math.Max(size.DuringBytes ?? 0, bytes);
            else size.AfterBytes = Math.Max(size.AfterBytes ?? 0, bytes);
        }

        private static bool IsProgramClass(MatNameCell cell)
        {
            return cell.IsClassObject && !ClassClassifier.IsJdkClass(ClassClassifier.ExtractBaseClassName(cell.ClassName));
        }

        // Classes in MAT's "Compared Dominator Trees" (suspects2). A blank baseline means that the
        // object did not exist: MAT itself subtracts zero there.
        public static void ReadComparedTrees(Dictionary<string, string> pages, int fromPhase, int toPhase, Dictionary<string, EclipseMatHolderSize> sizes)
        {
            foreach (string html in pages.Values)
            {
                string[] headers;
                List<Row> rows = TableAfter(html, "Compared Dominator Trees", out headers);
                int baseline = Column(headers, "Retained Heap #1"), delta = Column(headers, "Retained Heap #2-#1");
                foreach (Row row in rows)
                {
                    long? change = Number(row, delta);
                    if (!change.HasValue || !IsProgramClass(row.Name)) continue;
                    long from = Number(row, baseline) ?? 0;
                    Add(sizes, row.Name.ClassName, fromPhase, from);
                    Add(sizes, row.Name.ClassName, toPhase, from + change.Value);
                }
            }
        }

        // "Biggest Objects" of the system overview and the paths of the suspects name classes with their exact retained size.
        public static void ReadBiggestObjects(Dictionary<string, string> pages, int phase, Dictionary<string, EclipseMatHolderSize> sizes)
        {
            foreach (string html in pages.Values)
                foreach (Match table in TableRegex.Matches(html))
                {
                    string[] headers;
                    List<Row> rows = ReadTable(table.Groups[1].Value, out headers);
                    int retained = Column(headers, "Retained Heap");
                    if (retained < 0 || Column(headers, "Class Name") != 0 || Column(headers, "Objects") >= 0) continue;
                    foreach (Row row in rows)
                    {
                        long? bytes = Number(row, retained);
                        if (bytes.HasValue && IsProgramClass(row.Name)) Add(sizes, row.Name.ClassName, phase, bytes.Value);
                    }
                }
        }

        public static void Merge(Dictionary<string, EclipseMatHolderSize> target, IEnumerable<EclipseMatHolderSize> source)
        {
            foreach (EclipseMatHolderSize s in source)
            {
                if (s.BeforeBytes.HasValue) Add(target, s.Name, 0, s.BeforeBytes.Value);
                if (s.DuringBytes.HasValue) Add(target, s.Name, 1, s.DuringBytes.Value);
                if (s.AfterBytes.HasValue) Add(target, s.Name, 2, s.AfterBytes.Value);
            }
        }

        public static List<EclipseMatHolderSize> Sorted(Dictionary<string, EclipseMatHolderSize> sizes)
        {
            List<EclipseMatHolderSize> list = new List<EclipseMatHolderSize>(sizes.Values);
            list.Sort(delegate(EclipseMatHolderSize a, EclipseMatHolderSize b) {
                int order = Largest(b).CompareTo(Largest(a));
                return order != 0 ? order : StringComparer.Ordinal.Compare(a.Name, b.Name);
            });
            return list;
        }

        private static long Largest(EclipseMatHolderSize s)
        {
            return Math.Max(s.BeforeBytes ?? 0, Math.Max(s.DuringBytes ?? 0, s.AfterBytes ?? 0));
        }
    }
}
