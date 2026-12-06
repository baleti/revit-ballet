using Autodesk.Revit.UI;
using Autodesk.Revit.DB;
using Autodesk.Revit.Attributes;
using System.Collections.Generic;
using System.Linq;

namespace RevitBallet.Commands;

[Transaction(TransactionMode.Manual)]
[CommandMeta("")]
public class ListAllTypesInDocument : IExternalCommand
{
    public Result Execute(
        ExternalCommandData commandData,
        ref string message,
        ElementSet elements)
    {
        UIDocument uidoc = commandData.Application.ActiveUIDocument;
        Document doc = uidoc.Document;

        // Step 1: the types across all categories (cached), excluding null categories. Rows keep the ElementId of their type.
        List<Dictionary<string, object>> typeEntries = ModelCache.GetOrBuild(doc, "allTypes", CacheKind.Types, () =>
        {
            var rows = new List<Dictionary<string, object>>();
            foreach (var elementType in new FilteredElementCollector(doc).OfClass(typeof(ElementType)).Cast<ElementType>().Where(t => t.Category != null))
            {
                rows.Add(new Dictionary<string, object>
                {
                    { "Type Name", elementType.Name },
                    { "Family", elementType is FamilySymbol familySymbol ? familySymbol.Family.Name : "N/A" },
                    { "Category", elementType.Category.Name },
                    { "ElementIdObject", elementType.Id }
                });
            }
            return new CachedList { Rows = rows, Columns = new List<string> { "Type Name", "Family", "Category" } };
        }).Rows;

        // Step 2: Display the list of types using CustomGUIs.DataGrid
        var propertyNames = new List<string> { "Type Name", "Family", "Category" };
        var selectedEntries = CustomGUIs.DataGrid(typeEntries, propertyNames, false);

        if (selectedEntries.Count == 0)
        {
            return Result.Cancelled; // No selection made
        }

        // Step 3: Collect ElementIds of the selected types
        List<ElementId> selectedTypeIds = selectedEntries
            .Select(entry => (ElementId)entry["ElementIdObject"])
            .ToList();

        // Step 4: Collect all instances of the selected types in the model
        var selectedInstances = new FilteredElementCollector(doc)
            .WherePasses(new ElementMulticlassFilter(new List<System.Type> { typeof(FamilyInstance), typeof(ElementType) }))
            .Where(x => selectedTypeIds.Contains(x.GetTypeId())) // Filter elements by type
            .Select(x => x.Id)
            .ToList();

        // Step 5: Select the instances in the model
        uidoc.SetSelectionIds(selectedInstances);

        return Result.Succeeded;
    }
}
