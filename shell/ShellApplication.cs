using System;
using System.IO;
using System.Reflection;
using Autodesk.Revit.UI;

namespace RevitBallet.Shell
{
    /// <summary>
    /// The only assembly Revit loads from the manifest (one "Unsigned Add-In" prompt, one file Revit locks). It is the add-in's Application entry and
    /// loads revit-ballet.dll from its own folder itself (Assembly.LoadFrom on .NET Framework, the shell's own load context on .NET 8), so that file is
    /// ordinary library code to Revit: same Location, same dependency probing and same update-folder migration as before, but never an add-in of its own.
    /// All behaviour lives in revit-ballet.dll (RevitBalletApplication); this class only starts it and stops it.
    /// </summary>
    public class ShellApplication : IExternalApplication
    {
        private static IExternalApplication inner;

        public Result OnStartup(UIControlledApplication application)
        {
            string path = null;
            try
            {
                path = Path.Combine(Path.GetDirectoryName(typeof(ShellApplication).Assembly.Location), "revit-ballet.dll");
#if NET8_0_OR_GREATER
                var asm = System.Runtime.Loader.AssemblyLoadContext.GetLoadContext(typeof(ShellApplication).Assembly).LoadFromAssemblyPath(path);
#else
                var asm = Assembly.LoadFrom(path);
#endif
                var type = asm.GetType("RevitBallet.Commands.RevitBalletApplication", true);
                inner = (IExternalApplication)Activator.CreateInstance(type);
                return inner.OnStartup(application);
            }
            catch (Exception ex)
            {
                var e = ex is TargetInvocationException && ex.InnerException != null ? ex.InnerException : ex;
                TaskDialog.Show("revit-ballet", "revit-ballet could not start" + (path != null ? " (" + path + ")" : "") + ":\n\n" + e.GetType().Name + ": " + e.Message);
                return Result.Failed;
            }
        }

        public Result OnShutdown(UIControlledApplication application)
        {
            try { return inner != null ? inner.OnShutdown(application) : Result.Succeeded; }
            catch { return Result.Succeeded; }
        }
    }
}
