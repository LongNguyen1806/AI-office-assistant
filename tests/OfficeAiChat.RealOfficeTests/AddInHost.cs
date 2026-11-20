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

    public object CreateCore(string typeName, params object?[] args)
    {
        var type = Core.GetType(typeName, throwOnError: true)!;
        return Activator.CreateInstance(type, args)!;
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
