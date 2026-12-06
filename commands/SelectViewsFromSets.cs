using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using Autodesk.Revit.Attributes;
using System.Collections.Generic;
using System.Linq;

namespace RevitBallet.Commands;

[TransactionAttribute(TransactionMode.Manual)]
[CommandMeta("View")]
public class SelectViewsFromSets : IExternalCommand
{
    public Result Execute(ExternalCommandData commandData, ref string message, ElementSet elements)
    {
        UIApplication uiapp = commandData.Application;
        UIDocument uidoc = uiapp.ActiveUIDocument;
        Document doc = uidoc.Document;

        // View sheet sets with their contents summary (cached against Views, which also tracks the sets).
        // Rows keep the ElementId of the set; the views are read from the set when something is picked.
        List<Dictionary<string, object>> viewSetData = ModelCache.GetOrBuild(doc, "viewSheetSets", CacheKind.Views, () =>
        {
            var rows = new List<Dictionary<string, object>>();
            foreach (ViewSheetSet viewSet in new FilteredElementCollector(doc).OfClass(typeof(ViewSheetSet)).Cast<ViewSheetSet>())
            {
                // Get the views in this set
                var viewsInSet = viewSet.Views.Cast<View>().ToList();
                int viewCount = viewsInSet.Count;

                // Get sheet count (count ViewSheet types specifically)
                int sheetCount = viewsInSet.Count(v => v is ViewSheet);

                rows.Add(new Dictionary<string, object>
                {
                    { "Name", viewSet.Name },
                    { "Description", $"{viewCount} view(s), {sheetCount} sheet(s)" },
                    { "View Count", viewCount },
                    { "ElementIdObject", viewSet.Id }
                });
            }
            return new CachedList { Rows = rows, Columns = new List<string> { "Name", "Description", "View Count" } };
        }).Rows;

        if (viewSetData.Count == 0)
        {
            TaskDialog.Show("No View Sets", "No view sheet sets found in the document.");
            return Result.Cancelled;
        }

        // Define the column headers
        List<string> columns = new List<string> { "Name", "Description", "View Count" };

        // Show the selection dialog (using your custom GUI)
        List<Dictionary<string, object>> selectedViewSets = CustomGUIs.DataGrid(
            viewSetData,
            columns,
            false  // Don't span all screens
        );

        // If the user made a selection, add the views from those sets to the current selection
        if (selectedViewSets != null && selectedViewSets.Any())
        {
            // Get the current selection
            ICollection<ElementId> currentSelectionIds = uidoc.GetSelectionIds();
            
            // Get all views from the selected view sets
            HashSet<ElementId> newViewIds = new HashSet<ElementId>();
            
            foreach (var selectedSet in selectedViewSets)
            {
                if (doc.GetElement((ElementId)selectedSet["ElementIdObject"]) is ViewSheetSet viewSet)
                {
                    // Add all views from this set
                    foreach (View view in viewSet.Views.Cast<View>())
                    {
                        newViewIds.Add(view.Id);
                    }
                }
            }
            
            // Combine current selection with new view IDs
            foreach (ElementId id in currentSelectionIds)
            {
                newViewIds.Add(id);
            }
            
            // Update the selection with the combined set of elements
            uidoc.SetSelectionIds(newViewIds);
            
            return Result.Succeeded;
        }

        return Result.Cancelled;
    }
}
