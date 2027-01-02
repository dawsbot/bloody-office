using VbaNg.Compiler;
using VbaNg.Runtime.Hosting;
using System.Diagnostics;
using System.Reflection;

VbaNg.Runtime.Com.Provider = new VbaNg.Interop.ComProvider();
foreach (var dir in Directory.GetDirectories("cases").Order()) {
    var name = Path.GetFileName(dir);
    try {
        var sources = Directory.GetFiles(dir).Where(p => p.EndsWith(".bas") || p.EndsWith(".cls"))
            .Select(p => new SourceFile(Path.GetFullPath(p), File.ReadAllText(p))).ToList();
        var diagnostics = new List<Diagnostic>();
        var generated = ProjectCompiler.Generate("Test"+name, sources, diagnostics);
        if (generated == null) throw new Exception(string.Join("; ", diagnostics.Take(2)));
        var files = generated.Select(g => new GeneratedFile(Path.GetFullPath(g.Module + ".cs"), g.Text)).ToList();
        var dll = Path.GetFullPath(name+".dll");
        var errors = CSharpCompiler.Compile("Test"+name, files, dll, Path.ChangeExtension(dll, ".pdb"));
        if (errors.Count > 0) throw new Exception(string.Join("; ", errors.Take(2)));
        var asm = Assembly.LoadFrom(dll);
        var method = asm.GetType("Work").GetMethod("T", BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Static);
        var expected = double.Parse(File.ReadAllText(Path.Combine(dir, "expected.txt")));
        for (int i=0; i<40; ++i) {
            var start = Stopwatch.GetTimestamp();
            var result = method.Invoke(null,null);
            var elapsed = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
            if (result is not double n || n != expected) throw new Exception($"Wrong result {result}");
            if (i>=31) Console.WriteLine($"{name} {elapsed:F6}");
        }
    } catch (Exception e) { Console.WriteLine($"{name} failed {e.GetBaseException().Message}"); }
}
