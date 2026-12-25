using System.Collections.Immutable;
using System.Reflection;
using System.Reflection.Emit;
using System.Reflection.Metadata;
using System.Reflection.Metadata.Ecma335;
using System.Reflection.PortableExecutable;

namespace BundleCheck;

/// <summary>
/// Checks that the published exe has every class it can come to need, although parts of the .NET runtime are left out
/// (src\BetterNotepad\UnusedRuntime.props). From the program's own classes it follows every reference to other classes: base classes, fields,
/// signatures, attributes and the code of every method, whether anything calls it or not. What is only named in text (types loaded by name) it
/// cannot see: the program itself logs an assembly that is not found, and the self test fails on it.
///
///   BundleCheck BetterNotepad.exe             exit code 0 = nothing is missing
///   BundleCheck BetterNotepad.exe --unused    lists the assemblies no reference leads to
///   BundleCheck BetterNotepad.exe --why X     how the program comes to assembly X: every class outside of it that names one of it, and the way there
/// </summary>
internal static class Program
{
    /// <summary>What Windows Presentation Foundation loads by name: themes and the glue for XML classes.</summary>
    private static readonly string[] LoadedByName =
    [
        "PresentationFramework.Aero2", "PresentationFramework.AeroLite", "PresentationFramework.Classic", "PresentationFramework-SystemCore", "PresentationFramework-SystemXml", "PresentationFramework-SystemXmlLinq",
        "System.Resources.Extensions",
    ];

    /// <summary>Dead ends: the window of the old XPS viewer (only WPF's DocumentViewer leads there, and the program has none), and WebView2's bridge to WinRT.</summary>
    private static readonly HashSet<string> NotFollowed = ["MS.Internal.Documents.DocumentApplicationDocumentViewer", "Microsoft.Windows.SDK.NET", "WinRT.Runtime"];

    private static int Main(string[] args)
    {
        if (args.Length == 0)
        {
            Console.Error.WriteLine("BundleCheck <published exe> [--unused]");
            return 2;
        }
        var graph = new TypeGraph(Bundle.Read(args[0]), NotFollowed);
        graph.FollowAll(graph.Assemblies.Where(static a => a.StartsWith("BetterNotepad", StringComparison.Ordinal)).Concat(LoadedByName));
        if (args.Contains("--unused"))
        {
            foreach (var name in graph.Assemblies.Where(a => !graph.Used.Contains(a)).Order()) Console.WriteLine(name);
            return 0;
        }
        if (Array.IndexOf(args, "--why") is >= 0 and var why && why + 1 < args.Length)
        {
            foreach (var line in graph.WaysTo(args[why + 1])) Console.WriteLine(line);
            return 0;
        }
        foreach (var m in graph.Missing) Console.WriteLine("MISSING " + m);
        Console.WriteLine($"{graph.Assemblies.Count()} assemblies, {graph.TypesSeen} classes followed, {graph.Missing.Count} missing");
        return graph.Missing.Count == 0 ? 0 : 1;
    }
}

/// <summary>Follows references from class to class through the metadata and the code of assemblies, without loading any of them.</summary>
internal sealed class TypeGraph
{
    private sealed class Assembly(string name, MetadataReader metadata, PEReader image, bool native)
    {
        public readonly string Name = name;
        public readonly MetadataReader Metadata = metadata;
        public readonly PEReader Image = image;
        /// <summary>C++/CLI: its code cannot be read, so everything in it counts.</summary>
        public readonly bool IsMixed = native;
        /// <summary>Types that moved to another assembly.</summary>
        public readonly Dictionary<string, string> Forwards = [];
        public readonly Dictionary<string, TypeDefinitionHandle> Types = [];
        public bool Entered;
    }

    private static readonly OpCode[] OneByte = new OpCode[256], TwoBytes = new OpCode[256];

    private readonly Dictionary<string, Assembly> _assemblies = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _notFollowed;
    private readonly HashSet<(string, string)> _seen = [];
    private readonly Queue<(Assembly Assembly, string Type)> _next = new();
    /// <summary>Where each class was named first, and all namings that lead from one assembly into another.</summary>
    private readonly Dictionary<string, string> _first = [];
    private readonly HashSet<(string Assembly, string Type, string From)> _entries = [];

    static TypeGraph()
    {
        foreach (var f in typeof(OpCodes).GetFields(BindingFlags.Public | BindingFlags.Static))
        {
            var op = (OpCode)f.GetValue(null)!;
            var value = (ushort)op.Value;
            if (value < 0x100) OneByte[value] = op;
            else if (value >> 8 == 0xFE) TwoBytes[value & 0xFF] = op;
        }
    }

    public TypeGraph(IReadOnlyDictionary<string, byte[]> files, HashSet<string> notFollowed)
    {
        _notFollowed = notFollowed;
        foreach (var (file, content) in files)
        {
            if (!file.EndsWith(".dll", StringComparison.OrdinalIgnoreCase)) continue;
            var image = new PEReader(new MemoryStream(content));
            if (!image.HasMetadata || image.GetMetadataReader() is not { IsAssembly: true } md) continue;
            var header = image.PEHeaders.CorHeader!;
            var a = new Assembly(Path.GetFileNameWithoutExtension(file), md, image, (header.Flags & CorFlags.ILOnly) == 0 && header.ManagedNativeHeaderDirectory.Size == 0);
            foreach (var h in md.ExportedTypes)
                if (md.GetExportedType(h) is { Implementation.Kind: HandleKind.AssemblyReference } t) a.Forwards[md.GetString(t.Namespace) + "." + md.GetString(t.Name)] = md.GetString(md.GetAssemblyReference((AssemblyReferenceHandle)t.Implementation).Name);
            foreach (var h in md.TypeDefinitions) a.Types[NameOf(md, h)] = h;
            _assemblies[a.Name] = a;
        }
    }

    public IEnumerable<string> Assemblies => _assemblies.Keys;
    public HashSet<string> Used { get; } = new(StringComparer.OrdinalIgnoreCase);
    public SortedSet<string> Missing { get; } = [];
    public int TypesSeen => _seen.Count;

    public void FollowAll(IEnumerable<string> roots)
    {
        foreach (var root in roots)
        {
            if (!_assemblies.TryGetValue(root, out var a)) Missing.Add(root);
            else
                foreach (var t in a.Types.Keys) Reach(root, t, "the program");
        }
        while (_next.TryDequeue(out var n)) Follow(n.Assembly, n.Type);
    }

    private void Reach(string assembly, string type, string from)
    {
        var top = type.Split('+')[0];
        for (var hops = 0; hops < 8; hops++)
        {
            if (_notFollowed.Contains(assembly) || _notFollowed.Contains(top)) return;
            Used.Add(assembly);
            if (!_assemblies.TryGetValue(assembly, out var a))
            {
                Missing.Add($"{assembly}: {type}, used by {from}");
                return;
            }
            if (a.Forwards.TryGetValue(top, out var next))
            {
                assembly = next;
                continue;
            }
            if (!from.StartsWith(a.Name + "!", StringComparison.Ordinal)) _entries.Add((a.Name, type, from));
            _first.TryAdd(a.Name + "!" + type, from);
            if (!a.Types.ContainsKey(type)) Missing.Add($"{assembly} has no {type}, used by {from}");
            else if (_seen.Add((a.Name, type))) _next.Enqueue((a, type));
            return;
        }
    }

    public IEnumerable<string> WaysTo(string assembly)
    {
        foreach (var by in _entries.Where(e => e.Assembly.Equals(assembly, StringComparison.OrdinalIgnoreCase)).GroupBy(static e => e.From).OrderBy(static g => g.Key, StringComparer.Ordinal))
        {
            var way = new List<string>();
            for (var at = by.Key; way.Count < 30 && _first.TryGetValue(at, out var before) && !way.Contains(before); at = before) way.Add(before);
            yield return $"{by.Key}: {string.Join(", ", by.Select(static e => e.Type).Order())}\n    <- {string.Join(" <- ", way)}";
        }
    }

    /// <summary>Whether a class or one it is based on has a member of this name; true where that cannot be told.</summary>
    private bool HasMember(string assembly, string type, string member)
    {
        for (var hops = 0; hops < 40; hops++)
        {
            if (!_assemblies.TryGetValue(assembly, out var a)) return true; // reported already
            if (a.Forwards.TryGetValue(type.Split('+')[0], out var next))
            {
                assembly = next;
                continue;
            }
            if (!a.Types.TryGetValue(type, out var h)) return true;
            var md = a.Metadata;
            var t = md.GetTypeDefinition(h);
            if (t.GetMethods().Any(m => md.StringComparer.Equals(md.GetMethodDefinition(m).Name, member)) || t.GetFields().Any(f => md.StringComparer.Equals(md.GetFieldDefinition(f).Name, member))) return true;
            switch (t.BaseType)
            {
                case { IsNil: true }: return false;
                case { Kind: HandleKind.TypeDefinition } b: type = NameOf(md, (TypeDefinitionHandle)b); break;
                case { Kind: HandleKind.TypeReference } b:
                    var (home, name) = NameOf(md, (TypeReferenceHandle)b);
                    (assembly, type) = (home ?? assembly, name);
                    break;
                default: return true; // a generic base
            }
        }
        return true;
    }

    private void Follow(Assembly a, string name)
    {
        var md = a.Metadata;
        var type = md.GetTypeDefinition(a.Types[name]);
        var found = new FoundTypes();
        var from = a.Name + "!" + name;

        void Token(EntityHandle e)
        {
            if (e.IsNil) return;
            switch (e.Kind)
            {
                case HandleKind.TypeDefinition: Reach(a.Name, NameOf(md, (TypeDefinitionHandle)e), from); break;
                case HandleKind.TypeReference:
                    var (assembly, full) = NameOf(md, (TypeReferenceHandle)e);
                    Reach(assembly ?? a.Name, full, from);
                    break;
                case HandleKind.TypeSpecification: Signature(() => md.GetTypeSpecification((TypeSpecificationHandle)e).DecodeSignature(found, null)); break;
                case HandleKind.MemberReference:
                    var member = md.GetMemberReference((MemberReferenceHandle)e);
                    Token(member.Parent);
                    if (member.Parent.Kind == HandleKind.TypeReference)
                    {
                        var (home, owner) = NameOf(md, (TypeReferenceHandle)member.Parent);
                        if (home is not null && !HasMember(home, owner, md.GetString(member.Name))) Missing.Add($"{home}: {owner} has no {md.GetString(member.Name)}, used by {from}");
                    }
                    Signature(() => _ = member.GetKind() == MemberReferenceKind.Method ? member.DecodeMethodSignature(found, null).ReturnType : member.DecodeFieldSignature(found, null));
                    break;
                case HandleKind.MethodSpecification:
                    var m = md.GetMethodSpecification((MethodSpecificationHandle)e);
                    Token(m.Method);
                    Signature(() => m.DecodeSignature(found, null));
                    break;
                case HandleKind.MethodDefinition: Token(md.GetMethodDefinition((MethodDefinitionHandle)e).GetDeclaringType()); break;
                case HandleKind.FieldDefinition: Token(md.GetFieldDefinition((FieldDefinitionHandle)e).GetDeclaringType()); break;
                case HandleKind.StandaloneSignature:
                    var s = md.GetStandaloneSignature((StandaloneSignatureHandle)e);
                    Signature(() =>
                    {
                        if (s.GetKind() == StandaloneSignatureKind.LocalVariables) s.DecodeLocalSignature(found, null);
                        else s.DecodeMethodSignature(found, null);
                    });
                    break;
            }
        }

        void Signature(Action decode)
        {
            try
            {
                decode();
            }
            catch (BadImageFormatException)
            {
                // a C++ signature
            }
            while (found.Types.TryPop(out var t)) Token(t);
        }

        void Attributes(CustomAttributeHandleCollection attributes)
        {
            foreach (var c in attributes) Token(md.GetCustomAttribute(c).Constructor);
        }

        void Generics(GenericParameterHandleCollection parameters)
        {
            foreach (var g in parameters)
            {
                Attributes(md.GetGenericParameter(g).GetCustomAttributes());
                foreach (var c in md.GetGenericParameter(g).GetConstraints()) Token(md.GetGenericParameterConstraint(c).Type);
            }
        }

        if (!a.Entered)
        {
            a.Entered = true;
            Attributes(md.GetAssemblyDefinition().GetCustomAttributes());
            Attributes(md.GetModuleDefinition().GetCustomAttributes());
            if (a.IsMixed)
            {
                foreach (var t in a.Types.Keys) Reach(a.Name, t, from);
                foreach (var t in md.TypeReferences) Token(t);
            }
        }
        Token(type.BaseType);
        Generics(type.GetGenericParameters());
        Attributes(type.GetCustomAttributes());
        foreach (var i in type.GetInterfaceImplementations()) Token(md.GetInterfaceImplementation(i).Interface);
        foreach (var p in type.GetProperties()) Attributes(md.GetPropertyDefinition(p).GetCustomAttributes());
        foreach (var e in type.GetEvents()) Attributes(md.GetEventDefinition(e).GetCustomAttributes());
        foreach (var h in type.GetFields())
        {
            var f = md.GetFieldDefinition(h);
            Attributes(f.GetCustomAttributes());
            Signature(() => f.DecodeSignature(found, null));
        }
        foreach (var h in type.GetMethods())
        {
            var m = md.GetMethodDefinition(h);
            Attributes(m.GetCustomAttributes());
            Generics(m.GetGenericParameters());
            foreach (var p in m.GetParameters()) Attributes(md.GetParameter(p).GetCustomAttributes());
            Signature(() => m.DecodeSignature(found, null));
            if (m.RelativeVirtualAddress == 0 || (m.ImplAttributes & MethodImplAttributes.CodeTypeMask) != MethodImplAttributes.IL) continue;
            var body = a.Image.GetMethodBody(m.RelativeVirtualAddress);
            Token(body.LocalSignature);
            foreach (var r in body.ExceptionRegions)
                if (r.Kind == ExceptionRegionKind.Catch) Token(r.CatchType);
            foreach (var t in TokensOf(body.GetILBytes()!)) Token(t);
        }
    }

    private static IEnumerable<EntityHandle> TokensOf(byte[] code)
    {
        for (var at = 0; at < code.Length;)
        {
            var op = code[at] == 0xFE ? TwoBytes[code[++at]] : OneByte[code[at]];
            at++;
            switch (op.OperandType)
            {
                case OperandType.InlineNone: break;
                case OperandType.ShortInlineBrTarget or OperandType.ShortInlineI or OperandType.ShortInlineVar: at++; break;
                case OperandType.InlineVar: at += 2; break;
                case OperandType.InlineI8 or OperandType.InlineR: at += 8; break;
                case OperandType.InlineSwitch: at += 4 + 4 * BitConverter.ToInt32(code, at); break;
                case OperandType.InlineField or OperandType.InlineMethod or OperandType.InlineTok or OperandType.InlineType or OperandType.InlineSig:
                    yield return (EntityHandle)MetadataTokens.Handle(BitConverter.ToInt32(code, at));
                    at += 4;
                    break;
                default: at += 4; break;
            }
        }
    }

    private static string NameOf(MetadataReader md, TypeDefinitionHandle h)
    {
        var t = md.GetTypeDefinition(h);
        var outer = t.GetDeclaringType();
        return outer.IsNil ? md.GetString(t.Namespace) + "." + md.GetString(t.Name) : NameOf(md, outer) + "+" + md.GetString(t.Name);
    }

    private static (string? Assembly, string Name) NameOf(MetadataReader md, TypeReferenceHandle h)
    {
        var t = md.GetTypeReference(h);
        var name = md.GetString(t.Name);
        if (t.ResolutionScope.Kind == HandleKind.TypeReference)
        {
            var (assembly, outer) = NameOf(md, (TypeReferenceHandle)t.ResolutionScope);
            return (assembly, outer + "+" + name);
        }
        return (t.ResolutionScope.Kind == HandleKind.AssemblyReference ? md.GetString(md.GetAssemblyReference((AssemblyReferenceHandle)t.ResolutionScope).Name) : null, md.GetString(t.Namespace) + "." + name);
    }

    /// <summary>Collects the types a signature names; what they are combined to does not matter here.</summary>
    private sealed class FoundTypes : ISignatureTypeProvider<int, object?>
    {
        public readonly Stack<EntityHandle> Types = new();

        public int GetTypeFromDefinition(MetadataReader reader, TypeDefinitionHandle handle, byte rawTypeKind) => Add(handle);
        public int GetTypeFromReference(MetadataReader reader, TypeReferenceHandle handle, byte rawTypeKind) => Add(handle);
        public int GetTypeFromSpecification(MetadataReader reader, object? context, TypeSpecificationHandle handle, byte rawTypeKind) => Add(handle);

        private int Add(EntityHandle handle)
        {
            Types.Push(handle);
            return 0;
        }

        public int GetArrayType(int elementType, ArrayShape shape) => 0;
        public int GetByReferenceType(int elementType) => 0;
        public int GetFunctionPointerType(MethodSignature<int> signature) => 0;
        public int GetGenericInstantiation(int genericType, ImmutableArray<int> typeArguments) => 0;
        public int GetGenericMethodParameter(object? context, int index) => 0;
        public int GetGenericTypeParameter(object? context, int index) => 0;
        public int GetModifiedType(int modifier, int unmodifiedType, bool isRequired) => 0;
        public int GetPinnedType(int elementType) => 0;
        public int GetPointerType(int elementType) => 0;
        public int GetPrimitiveType(PrimitiveTypeCode typeCode) => 0;
        public int GetSZArrayType(int elementType) => 0;
    }
}
