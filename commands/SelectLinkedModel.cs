using Autodesk.Revit.Attributes;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using Autodesk.Revit.UI.Selection;
using System.Collections.Generic;
using System.Linq;

namespace RevitBallet.Commands;

[Transaction(TransactionMode.Manual)]
[Regeneration(RegenerationOption.Manual)]
[CommandMeta("Linked Model")]
public class SelectLinkedModels : IExternalCommand
{
    public Result Execute(ExternalCommandData commandData, ref string message, ElementSet elements)
    {
        // Get application and document objects
        UIApplication uiApp = commandData.Application;
        UIDocument uidoc = uiApp.ActiveUIDocument;
        Document doc = uidoc.Document;

        // The link instances (cached). Rows keep the ElementId of the instance.
        List<Dictionary<string, object>> items = ModelCache.GetOrBuild(doc, "linkInstances", CacheKind.Catalog, () =>
        {
            var rows = new List<Dictionary<string, object>>();
            foreach (RevitLinkInstance link in new FilteredElementCollector(doc).OfClass(typeof(RevitLinkInstance)).Cast<RevitLinkInstance>())
                rows.Add(new Dictionary<string, object> { { "Name", link.Name }, { "ElementIdObject", link.Id } });
            return new CachedList { Rows = rows, Columns = new List<string> { "Name" } };
        }).Rows;

        var propertyNames = new List<string> { "Name" };
        var selectedDicts = CustomGUIs.DataGrid(items, propertyNames, false);

        // Select the linked models
        List<ElementId> linkedModelIds = selectedDicts.Select(x => (ElementId)x["ElementIdObject"]).ToList();

        // Get current selection
        ICollection<ElementId> currentSelection = uidoc.GetSelectionIds();

        // Add new selections to the existing selection
        foreach (var id in linkedModelIds)
        {
            if (!currentSelection.Contains(id))
            {
                currentSelection.Add(id);
            }
        }

        // Set the updated selection
        uidoc.SetSelectionIds(currentSelection);

        return Result.Succeeded;
    }
}
