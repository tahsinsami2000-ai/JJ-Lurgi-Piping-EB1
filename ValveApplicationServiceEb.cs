// ValveApplicationServiceEb.cs — Module 3 (stable, null-safe, no Span<char>)
// Layout mapping (Python-inspired):
//   C = Valve Code
//   D–F = Valve Type (merged, one cell)
//   G = Description lines: "LABEL : VALUE" (1..4 dynamic rows, like Material 1–4)
//   L = Min Size
//   M = Max Size (capped by pipe class max, conceptually)
//   N = Rating (from pipe class or valve attribute)
//   O = Fluid codes (single cell, can grow horizontally)
//
// NOTE: We follow your Python module logic conceptually:
//   - One main row per valve holding line, code, type, sizes, rating, fluids.
//   - Several description rows below in column G, each "LABEL : VALUE".
//   - Spacing row between valves.
#nullable enable
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using ClosedXML.Excel;
using Aucotec.EngineeringBase.Client.Runtime;
// Avoid clash with WPF's Application
using EbApp = Aucotec.EngineeringBase.Client.Runtime.Application;

namespace JJ_Lurgi_Piping_EB
{
    public static class ValveApplicationServiceEb
    {
        public enum GenerationMode { AsmeOnly, DinOnly, All }

        // ======= Paths (edit if needed) =======
        private static readonly string ProjectRoot = @"E:\Aucotec Developer\Tahsin\JJ_Lurgi_Piping_EB";
        private static readonly string TemplatesRoot = Path.Combine(ProjectRoot, "templates");
        private static readonly string OutputRoot = Path.Combine(ProjectRoot, "output");

        // Template workbook (first sheet is the model)
        private const string ValveTemplateFile = "Valve applications template - for program.xlsx";

        // ======= Column mapping =======
        private const int COL_LINE = 1;  // A
        private const int COL_REV = 2;  // B
        private const int COL_CODE = 3;  // C
        private const int COL_TYPE_D = 4;  // D (Valve Type merged D..F)
        private const int COL_TYPE_E = 5;  // E
        private const int COL_TYPE_F = 6;  // F
        private const int COL_DESC_LABEL = 7;  // G (we store "LABEL : VALUE" here)
        private const int COL_MIN = 12; // L
        private const int COL_MAX = 13; // M
        private const int COL_RATING = 14; // N
        private const int COL_FLUID = 15; // O

        // Attributes that may carry class membership
        private static readonly string[] ClassAttrCandidates = new[]
        {
            "JLE Pipe Class","JLE Pipe Class 1","JLE Possible Pipe Class",
            "Piping class","Pipe class","Piping classes that use this item (for piping class)"
        };

        public static string Generate(EbApp app, GenerationMode mode, ClassGroups groups)
        {
            if (app == null) return "No EB instance.";
            Directory.CreateDirectory(OutputRoot);

            var templatePath = Path.Combine(TemplatesRoot, ValveTemplateFile);
            if (!File.Exists(templatePath))
                return "Template not found: " + templatePath;

            IEnumerable<string> classes = mode switch
            {
                GenerationMode.AsmeOnly => groups.Asme,
                GenerationMode.DinOnly => groups.Din,
                _ => groups.Ordered
            };

            string outPath = Path.Combine(OutputRoot, "VALVE_APPLICATION_SUMMARY.xlsx");
            int ok = 0, skipped = 0, fail = 0;

            using (var wb = new XLWorkbook(templatePath))
            {
                var model = wb.Worksheets.FirstOrDefault();
                if (model == null) return "Template workbook has no sheets.";

                foreach (var pclass in classes.Where(s => !string.IsNullOrWhiteSpace(s)))
                {
                    try
                    {
                        var valves = CollectValveItemsForClass(app, pclass);
                        if (valves.Count == 0)
                        {
                            skipped++;
                            continue;
                        }

                        var sheet = model.CopyTo(SafeSheetName(pclass));
                        TrySet(() => sheet.Cell("D3").Value = "VALVE APPLICATION - " + pclass);

                        FillValveSheetForClass(pclass, valves, sheet);
                        ok++;
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine("[JJLEM-M3] " + ex.Message);
                        fail++;
                    }
                }

                // remove template sheet
                TrySet(() => model.Delete());
                wb.SaveAs(outPath);
            }

            return $"Valve application summary generated: OK={ok}, Skipped(no valves)={skipped}, Failed={fail}. Output: {outPath}";
        }

        // === Fill one class sheet ===
        private static void FillValveSheetForClass(string pipeClass, List<ObjectItem> valves, IXLWorksheet s)
        {
            int row = 8;   // first data row
            int line = 1;

            foreach (var it in valves)
            {
                int blockStart = row; // main row for this valve

                // --- C: Valve Code — from Comment only (your rule) ---
                string valveCode = GetValveCode(it); // exact-only Comment / (optional) Tag

                // --- D–F: Valve Type (merge to one cell). Prefer Additional Comment split by comma; fallback to Type ---
                string[] typeParts = Array.Empty<string>();
                string addc = Attr(it, true, "Additional Comment", "Additional comment");
                if (!string.IsNullOrWhiteSpace(addc))
                {
                    typeParts = addc
                        .Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                        .Select(p => p.Trim())
                        .Where(p => p.Length > 0)
                        .ToArray();
                }
                if (typeParts.Length == 0)
                {
                    var t = Attr(it, true, "Type");
                    if (!string.IsNullOrWhiteSpace(t)) typeParts = new[] { t };
                }
                string typeText = string.Join(" ", typeParts);

                // --- G: Description lines (Python-exact from Description i (C1..C4)) ---
                // For i = 1..4: if C1 exists -> "<C1> : <C3 or C2>"
                var descLines = BuildDescLinesFromEb(it);

                // --- L/M: Sizes ---
                string szMin = FirstNonEmpty(
                    Attr(it, true, "Size (Min)", "Size min", "Size Min"),
                    AttrLike(it, "min size")
                );
                string szMax = FirstNonEmpty(
                    Attr(it, true, "Size (Max)", "Size max", "Size Max"),
                    AttrLike(it, "max size")
                );

                // --- N: Rating (prefer derived from class, else valve attributes) ---
                string rating = GetPressureRating(pipeClass);
                if (string.IsNullOrWhiteSpace(rating))
                {
                    rating = FirstNonEmpty(
                        Attr(it, true, "DIN/ANSI", "DIN / ANSI"),
                        Attr(it, true, "Rating"),
                        Attr(it, true, "Class"),
                        Attr(it, true, "Design code")
                    );
                }

                // --- O: Fluid codes (single cell; allow to extend) ---
                string fluidsRaw = FirstNonEmpty(
                    Attr(it, true, "JLE Possible Fluid Code", "JLE possible fluid code"),
                    Attr(it, true, "Fluid Code", "Possible fluid code"),
                    AttrLike(it, "fluid")
                );
                string fluids = string.Join("|",
                    (fluidsRaw ?? string.Empty)
                        .Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries)
                        .Select(t => t.Trim())
                        .Where(t => t.Length > 0)
                        .Take(50)
                );

                // ===== Write main row =====
                s.Cell(blockStart, 1).Value = line.ToString("00", CultureInfo.InvariantCulture); // A: Line
                s.Cell(blockStart, 2).Value = string.Empty;                                       // B: Rev
                s.Cell(blockStart, 3).Value = valveCode;                                          // C: Valve Code

                TrySet(() =>
                {
                    var typeRange = s.Range(blockStart, 4, blockStart, 6); // D..F
                    typeRange.Merge();
                    typeRange.FirstCell().Value = typeText;
                    typeRange.Style.Alignment.WrapText = true;
                    typeRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
                });

                s.Cell(blockStart, 12).Value = szMin;     // L
                s.Cell(blockStart, 13).Value = szMax;     // M
                s.Cell(blockStart, 14).Value = rating;    // N
                s.Cell(blockStart, 15).Value = fluids;    // O
                s.Cell(blockStart, 15).Style.Alignment.WrapText = false; // let fluid codes extend

                // ===== Write description lines in column G (one per row) =====
                int descRow = blockStart;
                foreach (var text in descLines)
                {
                    s.Cell(descRow, 7).Value = text; // G
                    s.Row(descRow).Height = Math.Max(18, s.Row(descRow).Height);
                    descRow++;
                }

                // Keep numeric columns centered
                s.Columns(12, 14).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

                // Advance: at least one row consumed + one spacer row
                int usedRows = Math.Max(1, descLines.Count);
                row = blockStart + usedRows + 1;
                line++;
            }

            // Set print area nicely
            TrySet(() =>
            {
                var last = s.LastCellUsed();
                if (last != null)
                {
                    int lastRow = last.Address.RowNumber;
                    s.PageSetup.PrintAreas.Clear();
                    s.PageSetup.PrintAreas.Add($"A1:O{lastRow}");
                }
            });
        }

        // ---- ALWAYS take valve code from Comment (exact-only), with optional Tag fallback ----
        private static string GetValveCode(ObjectItem it)
        {
            string v = AttrExact(it, "Comment");            // your rule
            if (!string.IsNullOrWhiteSpace(v)) return v.Trim();

            // optional legacy fallback
            v = AttrExact(it, "Item Tag", "Tag");
            return string.IsNullOrWhiteSpace(v) ? string.Empty : v.Trim();
        }

        // ---- Build description lines exactly like Python (Description i (C1..C4)) ----
        // For i = 1..4: if C1 exists -> "<C1> : <C3 or C2>"
        private static List<string> BuildDescLinesFromEb(ObjectItem it)
        {
            var lines = new List<string>();

            for (int i = 1; i <= 4; i++)
            {
                string c1 = AttrExact(it,
                    $"Description {i} (C1)", $"Description{i} (C1)", $"Description{i}(C1)");
                if (string.IsNullOrWhiteSpace(c1)) continue; // no label => skip row (Python behavior)

                string c3 = AttrExact(it,
                    $"Description {i} (C3)", $"Description{i} (C3)", $"Description{i}(C3)");
                string c2 = AttrExact(it,
                    $"Description {i} (C2)", $"Description{i} (C2)", $"Description{i}(C2)");

                string val = !string.IsNullOrWhiteSpace(c3) ? c3 : c2;

                string label = c1.Trim();
                string labelWithColon = label.EndsWith(":") ? label : (label + " :");
                lines.Add(string.IsNullOrWhiteSpace(val)
                    ? labelWithColon
                    : labelWithColon + " " + val.Trim());
            }

            return lines;
        }


        // === EB scan — ONLY Valves subtree (fast) ===
        private static List<ObjectItem> CollectValveItemsForClass(EbApp app, string pipeClass)
        {
            var list = new List<ObjectItem>();
            if (app == null || string.IsNullOrWhiteSpace(pipeClass)) return list;

            ObjectItem? catalogs = null;
            try { catalogs = app.Folders != null ? app.Folders.Catalogs : null; } catch { }
            if (catalogs == null) return list;

            var jle = GetChild(catalogs, "JLE");
            var materials = GetChild(jle, "Materials");
            var valves = GetChild(materials, "Valves");
            if (valves == null) return list;

            foreach (var obj in WalkDeep(valves))
            {
                if (ObjectBelongsToClass(obj, pipeClass))
                    list.Add(obj);
            }

            return list;
        }

        // === Helpers ===
        private static IEnumerable<ObjectItem> WalkDeep(ObjectItem? root)
        {
            var st = new Stack<ObjectItem>();
            if (root != null) st.Push(root);
            while (st.Count > 0)
            {
                var cur = st.Pop();
                yield return cur;

                foreach (var child in SafeChildren(cur))
                    st.Push(child);
            }
        }

        private static IEnumerable<ObjectItem> SafeChildren(ObjectItem? parent)
        {
            if (parent == null) return Enumerable.Empty<ObjectItem>();
            var acc = new List<ObjectItem>();
            try
            {
                var children = parent.Children;
                if (children == null) return acc;
                foreach (ObjectItem c in children)
                {
                    if (c != null) acc.Add(c);
                }
            }
            catch { /* ignore */ }
            return acc;
        }

        private static bool ObjectBelongsToClass(ObjectItem obj, string pipeClass)
        {
            if (obj == null || string.IsNullOrWhiteSpace(pipeClass)) return false;
            var attrs = obj.Attributes;
            if (attrs == null) return false;
            string want = pipeClass.Trim();

            try
            {
                foreach (AttributeItem a in attrs)
                {
                    if (a == null) continue;
                    string an = a.Name ?? string.Empty;
                    foreach (var cand in ClassAttrCandidates)
                    {
                        if (string.Equals(an, cand, StringComparison.OrdinalIgnoreCase))
                        {
                            string val = SafeAttrValue(a);
                            if (!string.IsNullOrWhiteSpace(val) &&
                                val.IndexOf(want, StringComparison.OrdinalIgnoreCase) >= 0)
                                return true;
                        }
                    }
                }
            }
            catch { }
            return false;
        }

        private static string Attr(ObjectItem obj, bool fuzzy, params string[] names)
        {
            string exact = AttrExact(obj, names);
            if (!fuzzy || !string.IsNullOrWhiteSpace(exact)) return exact;

            foreach (var n in names)
            {
                string like = AttrLike(obj, n);
                if (!string.IsNullOrWhiteSpace(like)) return like;
            }
            return string.Empty;
        }

        private static string AttrExact(ObjectItem obj, params string[] names)
        {
            if (obj == null || names == null || names.Length == 0) return string.Empty;
            var attrs = obj.Attributes;
            if (attrs == null) return string.Empty;

            try
            {
                foreach (string target in names)
                {
                    if (string.IsNullOrWhiteSpace(target)) continue;
                    foreach (AttributeItem a in attrs)
                    {
                        if (a == null) continue;
                        string an = a.Name ?? string.Empty;
                        if (string.Equals(an, target, StringComparison.OrdinalIgnoreCase))
                            return SafeAttrValue(a);
                    }
                }
            }
            catch { }
            return string.Empty;
        }

        private static string AttrLike(ObjectItem obj, string needle)
        {
            if (obj == null || obj.Attributes == null) return string.Empty;
            string n = NormalizeKey(needle);
            if (n.Length == 0) return string.Empty;

            try
            {
                foreach (AttributeItem a in obj.Attributes)
                {
                    if (a == null) continue;
                    string an = NormalizeKey(a.Name ?? string.Empty);
                    if (an.IndexOf(n, StringComparison.Ordinal) >= 0)
                        return SafeAttrValue(a);
                }
            }
            catch { }
            return string.Empty;
        }

        private static string SafeAttrValue(AttributeItem a)
        {
            try { return a?.Value?.ToString() ?? string.Empty; }
            catch { return string.Empty; }
        }

        // === Normalizers without Span<char> ===
        private static string NormalizeKey(string? s)
        {
            if (string.IsNullOrEmpty(s)) return string.Empty;
            var t = s.ToLowerInvariant();
            var sb = new StringBuilder(t.Length);
            foreach (char ch in t)
            {
                if (ch == ' ' || ch == '/' || ch == '\\' || ch == '-' || ch == '_' ||
                    ch == '.' || ch == ':' || ch == '(' || ch == ')' || ch == ',' ||
                    ch == '&' || ch == '\"' || ch == '\'')
                    continue;
                sb.Append(ch);
            }
            return sb.ToString();
        }

        private static string NormalizeFolderKey(string? s)
        {
            if (string.IsNullOrEmpty(s)) return string.Empty;
            var t = s.ToLowerInvariant();
            var sb = new StringBuilder(t.Length);
            foreach (char ch in t)
            {
                if (ch == ' ' || ch == '/' || ch == '\\' || ch == '-' || ch == '_' ||
                    ch == '.' || ch == ':' || ch == '(' || ch == ')' || ch == ',' ||
                    ch == '\'' || ch == '\"' || ch == '&')
                    continue;
                sb.Append(ch);
            }
            return sb.ToString();
        }

        private static ObjectItem? GetChild(ObjectItem? parent, string childName)
        {
            if (parent == null) return null;
            var want = NormalizeFolderKey(childName);
            try
            {
                var children = parent.Children;
                if (children == null) return null;
                foreach (ObjectItem c in children)
                {
                    var key = NormalizeFolderKey(c?.Name ?? string.Empty);
                    if (key == want) return c;
                }
            }
            catch { }
            return null;
        }

        private static string FirstNonEmpty(params string[] vals)
        {
            foreach (var v in vals)
            {
                if (!string.IsNullOrWhiteSpace(v)) return v;
            }
            return string.Empty;
        }

        private static string GetPressureRating(string pclassName)
        {
            string s = (pclassName ?? string.Empty).Trim().ToUpperInvariant();
            if (s.StartsWith("16J")) return "PN16";
            if (s.StartsWith("40J")) return "PN40";
            if (s.StartsWith("63J")) return "PN63";
            if (s.StartsWith("160J")) return "PN160";
            if (s.StartsWith("150J")) return "150#";
            if (s.StartsWith("300J")) return "300#";
            if (s.StartsWith("600J")) return "600#";
            if (s.StartsWith("900J")) return "900#";
            if (s.StartsWith("1500J")) return "1500#";
            return string.Empty;
        }

        private static string SafeSheetName(string name)
        {
            string n = string.IsNullOrWhiteSpace(name) ? "VALVE_APP" : name.Trim();
            foreach (char bad in Path.GetInvalidFileNameChars()) n = n.Replace(bad, '_');
            foreach (char bad in new[] { ':', '\\', '/', '?', '*', '[', ']' }) n = n.Replace(bad, '_');
            if (n.Length > 31) n = n.Substring(0, 31);
            return n;
        }

        private static void TrySet(Action act)
        {
            try { act(); } catch { /* ignore */ }
        }
    }
}
#nullable disable
