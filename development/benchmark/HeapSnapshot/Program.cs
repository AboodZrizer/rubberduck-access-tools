using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using Microsoft.Diagnostics.Runtime;

// Usage: HeapSnapshot <pid> [outFile.json] [topN]
// Uses a process snapshot (PssCaptureSnapshot) so the target is only paused for the copy, then walks the managed heap.
// Only type names, counts and sizes are recorded: no object contents (so no VBA source or user data).
internal static class Program
{
    private static readonly string[] Families =
    {
        "Rubberduck.Parsing.Symbols.", "Rubberduck.Parsing.Grammar.", "Rubberduck.VBEditor.SafeComWrappers.",
        "Rubberduck.CodeAnalysis.", "Rubberduck.Parsing.VBA.", "Rubberduck.UI.", "Antlr4.Runtime.", "System.String",
        "System.__ComObject"
    };

    private static int Main(string[] args)
    {
        if (args.Length < 1 || !int.TryParse(args[0], out var pid))
        {
            Console.Error.WriteLine("Usage: HeapSnapshot <pid> [outFile.json] [topN]");
            return 2;
        }
        if (args.Length > 2 && args[1] == "--who")
        {
            return Who(pid, args[2]);
        }
        if (args.Length > 2 && args[1] == "--path")
        {
            return RootPaths(pid, args[2], args.Length > 3 ? int.Parse(args[3]) : 5);
        }
        var outFile = args.Length > 1 ? args[1] : null;
        var top = args.Length > 2 ? int.Parse(args[2]) : 30;

        using (var target = DataTarget.CreateSnapshotAndAttach(pid))
        {
            var clr = target.ClrVersions.FirstOrDefault();
            if (clr == null)
            {
                Console.Error.WriteLine("No CLR in process.");
                return 3;
            }

            using (var runtime = clr.CreateRuntime())
            {
                var heap = runtime.Heap;

                // Mark phase from GC roots: only reachable objects are counted, so garbage that has not been
                // collected yet does not show up as "retained" memory.
                var live = new HashSet<ulong>();
                var pending = new Stack<ClrObject>();
                foreach (var root in heap.EnumerateRoots())
                {
                    if (root.Object.IsValid && live.Add(root.Object.Address))
                    {
                        pending.Push(root.Object);
                    }
                }
                while (pending.Count > 0)
                {
                    var current = pending.Pop();
                    foreach (var child in current.EnumerateReferences(carefully: true, considerDependantHandles: true))
                    {
                        if (child.IsValid && live.Add(child.Address))
                        {
                            pending.Push(child);
                        }
                    }
                }

                var byType = new Dictionary<string, (long Count, long Bytes)>();
                long total = 0, count = 0, rcw = 0, ccw = 0, allBytes = 0;
                foreach (var obj in heap.EnumerateObjects())
                {
                    if (!obj.IsValid || obj.IsFree)
                    {
                        continue;
                    }
                    allBytes += (long)obj.Size;
                    if (!live.Contains(obj.Address))
                    {
                        continue;
                    }
                    var name = obj.Type?.Name ?? "<unknown>";
                    var size = (long)obj.Size;
                    byType.TryGetValue(name, out var entry);
                    byType[name] = (entry.Count + 1, entry.Bytes + size);
                    total += size;
                    count++;
                    if (obj.HasComCallableWrapper) ccw++;
                    if (obj.HasRuntimeCallableWrapper) rcw++;
                }

                var segments = heap.Segments.GroupBy(s => s.IsLargeObjectSegment ? "large" : s.IsEphemeralSegment ? "ephemeral" : "gen2")
                    .ToDictionary(g => g.Key, g => g.Sum(s => (long)s.Length));

                var json = new StringBuilder();
                json.Append("{");
                json.Append($"\"pid\":{pid},\"clr\":\"{clr.Version}\",\"objects\":{count},\"liveObjectBytes\":{total},\"allObjectBytes\":{allBytes},\"rcw\":{rcw},\"ccw\":{ccw},");
                json.Append("\"segments\":{" + string.Join(",", segments.Select(s => $"\"{s.Key}\":{s.Value}")) + "},");
                json.Append("\"families\":{" + string.Join(",", Families.Select(f =>
                {
                    var matching = byType.Where(t => t.Key.StartsWith(f, StringComparison.Ordinal)).ToList();
                    return $"\"{f}\":{{\"count\":{matching.Sum(m => m.Value.Count)},\"bytes\":{matching.Sum(m => m.Value.Bytes)}}}";
                })) + "},");
                json.Append("\"topTypes\":[" + string.Join(",", byType.OrderByDescending(t => t.Value.Bytes).Take(top)
                    .Select(t => $"{{\"type\":\"{Escape(t.Key)}\",\"count\":{t.Value.Count},\"bytes\":{t.Value.Bytes}}}")) + "]");
                json.Append("}");

                if (outFile != null)
                {
                    File.WriteAllText(outFile, json.ToString());
                }
                Console.WriteLine(json.ToString());
            }
        }
        return 0;
    }

    // Usage: HeapSnapshot <pid> --who <exact type name>
    // Lists the types (and field names) of objects that reference instances of the given type.
    private static int Who(int pid, string typeName)
    {
        using (var target = DataTarget.CreateSnapshotAndAttach(pid))
        using (var runtime = target.ClrVersions.First().CreateRuntime())
        {
            var parents = new Dictionary<string, int>();
            foreach (var obj in runtime.Heap.EnumerateObjects())
            {
                if (!obj.IsValid || obj.IsFree || obj.Type == null)
                {
                    continue;
                }
                foreach (var field in obj.Type.Fields)
                {
                    if (!field.IsObjectReference)
                    {
                        continue;
                    }
                    var child = field.ReadObject(obj.Address, false);
                    if (child.IsValid && child.Type?.Name == typeName)
                    {
                        var key = obj.Type.Name + "." + field.Name;
                        parents.TryGetValue(key, out var n);
                        parents[key] = n + 1;
                    }
                }
            }
            foreach (var p in parents.OrderByDescending(p => p.Value).Take(20))
            {
                Console.WriteLine($"{p.Value,10}  {p.Key}");
            }
        }
        return 0;
    }

    // Usage: HeapSnapshot <pid> --path <exact type name> [maxDistinctPaths]
    // Breadth-first search from the GC roots; prints the distinct retention paths (root kind + chain of types/fields)
    // that keep objects of the given type alive. Shortest paths are found first.
    private static int RootPaths(int pid, string typeName, int maxPaths)
    {
        using (var target = DataTarget.CreateSnapshotAndAttach(pid))
        using (var runtime = target.ClrVersions.First().CreateRuntime())
        {
            var heap = runtime.Heap;
            var parent = new Dictionary<ulong, (ulong Parent, string Field)>();
            var rootOf = new Dictionary<ulong, string>();
            var queue = new Queue<ClrObject>();
            foreach (var root in heap.EnumerateRoots())
            {
                var obj = root.Object;
                if (obj.IsValid && !parent.ContainsKey(obj.Address))
                {
                    parent[obj.Address] = (0, null);
                    rootOf[obj.Address] = root.RootKind.ToString();
                    queue.Enqueue(obj);
                }
            }

            var signatures = new HashSet<string>();
            var examined = 0;
            while (queue.Count > 0 && signatures.Count < maxPaths)
            {
                var current = queue.Dequeue();
                if (current.Type?.Name == typeName)
                {
                    examined++;
                    var chain = new List<string>();
                    var address = current.Address;
                    string rootKind = null;
                    while (address != 0)
                    {
                        var (p, field) = parent[address];
                        var type = heap.GetObjectType(address)?.Name ?? "?";
                        chain.Add(field == null ? type : $"{type}  (via .{field})");
                        if (p == 0) { rootOf.TryGetValue(address, out rootKind); }
                        address = p;
                    }
                    chain.Reverse();
                    var signature = string.Join(" -> ", chain.Select(c => c.Split(' ')[0]));
                    if (signatures.Add(signature))
                    {
                        Console.WriteLine($"=== path {signatures.Count} (root: {rootKind}, depth {chain.Count})");
                        foreach (var step in chain)
                        {
                            Console.WriteLine("   " + step);
                        }
                    }
                    if (examined > 2000) break;
                    continue;
                }

                if (current.Type == null) continue;
                foreach (var reference in current.EnumerateReferencesWithFields(carefully: true, considerDependantHandles: false))
                {
                    var child = reference.Object;
                    if (child.IsValid && !parent.ContainsKey(child.Address))
                    {
                        var name = reference.Field?.Name ?? (reference.IsDependentHandle ? "<dependent>" : "[]");
                        parent[child.Address] = (current.Address, name);
                        queue.Enqueue(child);
                    }
                }
            }            Console.WriteLine($"examined {examined} instances, {signatures.Count} distinct paths");
        }
        return 0;
    }

    private static string Escape(string s) => s.Replace("\\", "\\\\").Replace("\"", "\\\"");
}
