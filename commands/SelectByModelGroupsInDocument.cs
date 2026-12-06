using Autodesk.Revit.Attributes;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using System.Collections.Generic;
using System.Linq;

namespace RevitBallet.Commands;

[Transaction(TransactionMode.Manual)]
[CommandMeta("")]
public class SelectByModelGroupsInDocument : IExternalCommand
{
    public Result Execute(
        ExternalCommandData commandData,
        ref string message,
        ElementSet elements)
    {
        UIApplication uiApp = commandData.Application;
        UIDocument uidoc = uiApp.ActiveUIDocument;
        Document doc = uidoc.Document;

        // Model group types with instance counts (cached). Rows keep the type id and the ids of its instances.
        List<Dictionary<string, object>> entries = ModelCache.GetOrBuild(doc, "modelGroups", CacheKind.Catalog, () =>
        {
            var modelGroupTypes = new FilteredElementCollector(doc)
                                    .OfCategory(BuiltInCategory.OST_IOSModelGroups)
                                    .WhereElementIsElementType()
                                    .Cast<GroupType>()
                                    .ToList();

            var allGroupInstances = new FilteredElementCollector(doc)
                                    .OfCategory(BuiltInCategory.OST_IOSModelGroups)
                                    .WhereElementIsNotElementType()
                                    .Cast<Group>()
                                    .ToList();

            var instanceIdsByTypeId = new Dictionary<ElementId, List<ElementId>>();
            foreach (var instance in allGroupInstances)
            {
                var typeId = instance.GroupType.Id;
                List<ElementId> list;
                if (!instanceIdsByTypeId.TryGetValue(typeId, out list)) instanceIdsByTypeId[typeId] = list = new List<ElementId>();
                list.Add(instance.Id);
            }

            var rows = new List<Dictionary<string, object>>();
            foreach (var groupType in modelGroupTypes)
            {
                List<ElementId> ids;
                if (!instanceIdsByTypeId.TryGetValue(groupType.Id, out ids)) ids = new List<ElementId>();
                rows.Add(new Dictionary<string, object>
                {
                    { "Group Name", groupType.Name },
                    { "Instances", ids.Count },
                    { "ElementIdObject", groupType.Id },
                    { "_InstanceIds", ids }
                });
            }
            return new CachedList { Rows = rows, Columns = new List<string> { "Group Name", "Instances" } };
        }).Rows;

        if (entries.Count == 0)
        {
            TaskDialog.Show("Error", "No model group types found in the project.");
            return Result.Failed;
        }

        // Define the columns to display in the DataGrid
        var propertyNames = new List<string> { "Group Name", "Instances" };

        // Prompt the user to select one or more group types using the custom DataGrid GUI
        var selectedEntries = CustomGUIs.DataGrid(entries, propertyNames, false);

        if (selectedEntries == null || selectedEntries.Count == 0)
        {
            TaskDialog.Show("Info", "No model group type selected.");
            return Result.Cancelled;
        }

        // Get the current selection of elements in the model
        var selection = uidoc.Selection;
        var currentSelectionIds = uidoc.GetSelectionIds();

        // Iterate over all selected group types
        foreach (var selectedEntry in selectedEntries)
        {
            string selectedGroupName = (string)selectedEntry["Group Name"];
            var groupInstanceIds = (List<ElementId>)selectedEntry["_InstanceIds"];

            if (groupInstanceIds.Count == 0)
            {
                TaskDialog.Show("Error", $"No instances of the selected group type: {selectedGroupName} found in the project.");
                continue; // Continue checking the other selected groups
            }

            // Add the new group instances to the current selection
            foreach (var id in groupInstanceIds)
            {
                if (!currentSelectionIds.Contains(id))
                {
                    currentSelectionIds.Add(id);
                }
            }
        }

        // Update the selection with the combined set of elements
        uidoc.SetSelectionIds(currentSelectionIds);

        return Result.Succeeded;
    }
}
