using System;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using RevitBallet.Agents;

namespace RevitBallet.Shell
{
    /// <summary>
    /// The only logic in the lean add-in: hand the command to the current runtime (the hot-reloaded revit-ballet.dll that the Application hosts)
    /// and pass its result back to Revit. Keep this file tiny and stable; everything else can change without restarting Revit.
    /// </summary>
    public static class ShellDispatch
    {
        public static Result Run(string commandName, ExternalCommandData commandData, ref string message, ElementSet elements)
        {
            var rt = AgentRuntimeRegistry.Current;
            if (rt == null) return RunInstalled(commandName, commandData, ref message, elements);
            var r = rt.RunCommand(commandName, commandData, elements);
            if (!r.Found)
            {
                TaskDialog.Show("revit-ballet", r.Message);
                return Result.Failed;
            }
            if (!string.IsNullOrEmpty(r.Message)) message = r.Message;
            return (Result)r.Result;
        }

        /// <summary>
        /// The runtime starts at Revit's first idle moment. A command pressed before that runs from the installed revit-ballet.dll that hosts the
        /// Application (already loaded, same classes), so a shortcut never fails just because Revit has only just started.
        /// </summary>
        private static Result RunInstalled(string commandName, ExternalCommandData commandData, ref string message, ElementSet elements)
        {
            foreach (var a in AppDomain.CurrentDomain.GetAssemblies())
            {
                if (a.IsDynamic || a.GetName().Name != "revit-ballet") continue;
                var t = a.GetType("RevitBallet.Commands." + commandName, false);
                if (t == null || !typeof(IExternalCommand).IsAssignableFrom(t)) continue;
                return ((IExternalCommand)Activator.CreateInstance(t)).Execute(commandData, ref message, elements);
            }
            TaskDialog.Show("revit-ballet", "revit-ballet is still starting. Try again in a moment.");
            return Result.Cancelled;
        }
    }
}
