using System.Reflection;
using System.Runtime.Loader;
using System.Windows.Forms;

namespace OfficeAiChat.RealOfficeTests;

/// <summary>
/// Loads the built add-in the way Office's .NET COM host does: into its own isolated AssemblyLoadContext
/// whose dependencies are resolved from the add-in's deps.json. Nothing of the add-in is loaded into the
/// default context, so bugs that only appear inside Office (type identity across contexts) show up here too.
/// </summary>
internal sealed class AddInHost
{
    private readonly IsolatedContext _context;

    public AddInHost(string addInDirectory)
    {
        var addInDll = Path.Combine(addInDirectory, "OfficeAiChat.AddIn.dll");
        if (!File.Exists(addInDll))
        {
            throw new FileNotFoundException("Build the add-in first (Release).", addInDll);
        }

        AddInDirectory = addInDirectory;
        _context = new IsolatedContext(addInDll);
        Adapters = _context.LoadFromAssemblyName(new AssemblyName("OfficeAiChat.Adapters"));
        Core = _context.LoadFromAssemblyName(new AssemblyName("OfficeAiChat.Core"));
    }

    public string AddInDirectory { get; }

    public Assembly Adapters { get; }

    public Assembly Core { get; }

    /// <summary>True when the add-in types live outside the default context (the Office situation).</summary>
    public bool IsIsolated => AssemblyLoadContext.GetLoadContext(Adapters) != AssemblyLoadContext.Default;

    public dynamic CreateAdapter(object officeApp, Control ui, object? boundWindow = null)
    {
        var factory = Adapters.GetType("OfficeAiChat.Adapters.OfficeAdapterFactory", throwOnError: true)!;
        return factory.GetMethod("Create")!.Invoke(null, [officeApp, ui, boundWindow])!;
    }

    /// <summary>The add-in's own window matching (one chat pane per document window), as Connect uses it.</summary>
    public bool IsSameWindow(object? a, object? b)
    {
        var type = Adapters.GetType("OfficeAiChat.Adapters.OfficeWindowIdentity", throwOnError: true)!;
        var method = type.GetMethod("IsSameWindow", [typeof(object), typeof(object)])!;
        return (bool)method.Invoke(null, [a, b])!;
    }

    public long WindowHandle(object? window)
    {
        var type = Adapters.GetType("OfficeAiChat.Adapters.OfficeWindowIdentity", throwOnError: true)!;
        return (long)type.GetMethod("HandleOf")!.Invoke(null, [window])!;
    }

    /// <summary>The finding the add-in's ActiveContentGate is waiting on (what the chat would ask the user), or null.</summary>
    public object? GateTakePending()
    {
        var gate = Core.GetType("OfficeAiChat.Core.Scripting.ActiveContentGate", throwOnError: true)!;
        return gate.GetMethod("TakePending")!.Invoke(null, null);
    }

    /// <summary>The user's answer to a finding ("Allow" / "AsText"), valid until the returned scope is disposed.</summary>
    public IDisposable GateGrant(object finding, string decision)
    {
        var gate = Core.GetType("OfficeAiChat.Core.Scripting.ActiveContentGate", throwOnError: true)!;
        var decisionType = Core.GetType("OfficeAiChat.Core.Scripting.ActiveContentDecision", throwOnError: true)!;
        return (IDisposable)gate.GetMethod("Grant")!.Invoke(null, [finding, Enum.Parse(decisionType, decision)])!;
    }

    private Type OriginalGate => Core.GetType("OfficeAiChat.Core.Scripting.OriginalDataGate", throwOnError: true)!;

    /// <summary>What the chat would ask the user before the AI changes original data, or null.</summary>
    public object? OriginalTakePending() => OriginalGate.GetMethod("TakePending")!.Invoke(null, null);

    public void OriginalClearPending() => OriginalGate.GetMethod("ClearPending")!.Invoke(null, null);

    /// <summary>The user approved: original data may be changed until the scope is disposed.</summary>
    public IDisposable OriginalGrant() => (IDisposable)OriginalGate.GetMethod("Grant")!.Invoke(null, null)!;

    public object CreateCore(string typeName, params object?[] args)
    {
        var type = Core.GetType(typeName, throwOnError: true)!;
        // OptionalParamBinding: callers pass only the leading arguments; optional constructor parameters get defaults.
        return Activator.CreateInstance(
            type,
            System.Reflection.BindingFlags.CreateInstance | System.Reflection.BindingFlags.Public |
            System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.OptionalParamBinding,
            binder: null,
            args,
            culture: null)!;
    }

    private sealed class IsolatedContext : AssemblyLoadContext
    {
        private readonly AssemblyDependencyResolver _resolver;

        public IsolatedContext(string componentPath)
            : base("OfficeAiChat isolated (like COM host)", isCollectible: false)
        {
            _resolver = new AssemblyDependencyResolver(componentPath);
        }

        protected override Assembly? Load(AssemblyName assemblyName)
        {
            var path = _resolver.ResolveAssemblyToPath(assemblyName);
            return path is null ? null : LoadFromAssemblyPath(path);
        }

        protected override IntPtr LoadUnmanagedDll(string unmanagedDllName)
        {
            var path = _resolver.ResolveUnmanagedDllToPath(unmanagedDllName);
            return path is null ? IntPtr.Zero : LoadUnmanagedDllFromPath(path);
        }
    }
}
