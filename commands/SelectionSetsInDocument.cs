namespace RevitBallet.Commands;

#if REVIT2021 || REVIT2022 || REVIT2023 || REVIT2024 || REVIT2025 || REVIT2026
using System;
using System.Collections.Generic;
using System.Linq;
using Autodesk.Revit.Attributes;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;

[Transaction(TransactionMode.Manual)]
[CommandMeta("Selection Set")]
public class SelectionSetsInDocument : IExternalCommand
{
    // Static initializer to register the Name column handler for SelectionFilterElement
    static SelectionSetsInDocument()
    {
        RegisterSelectionSetNameHandler();
    }

    private static void RegisterSelectionSetNameHandler()
    {
        // Register handler for "Name" column to edit SelectionFilterElement names
        CustomGUIs.ColumnHandlerRegistry.Register(new CustomGUIs.ColumnHandler
        {
            ColumnName = "Name",
            IsEditable = true,
            Description = "Selection set name",
            Validator = CustomGUIs.ColumnValidators.All(
                CustomGUIs.ColumnValidators.NotEmpty,
                CustomGUIs.ColumnValidators.NoInvalidCharacters,
                CustomGUIs.ColumnValidators.NoLeadingTrailingWhitespace
            ),
            Getter = (elem, doc) =>
            {
                if (elem is SelectionFilterElement selectionSet)
                    return selectionSet.Name;
                return elem?.Name ?? "";
            },
            Setter = (elem, doc, newValue) =>
            {
                if (elem is SelectionFilterElement selectionSet)
                {
                    string strValue = newValue?.ToString()?.Trim() ?? "";
                    if (string.IsNullOrEmpty(strValue))
                        return false;

                    try
                    {
                        selectionSet.Name = strValue;
                        return true;
                    }
                    catch
                    {
                        return false;
                    }
                }
                return false;
            }
        });
    }

    public Result Execute(
        ExternalCommandData commandData,
        ref string message,
        ElementSet elements)
    {
        UIDocument uidoc = commandData.Application.ActiveUIDocument;
        Document doc = uidoc.Document;

        // Selection sets with element counts (cached; a set that is edited, added or deleted rebuilds the list)
        var gridData = ModelCache.GetOrBuild(doc, "selectionSets", CacheKind.Catalog, () =>
        {
            var rows = new List<Dictionary<string, object>>();
            foreach (var set in new FilteredElementCollector(doc)
                .OfClass(typeof(SelectionFilterElement))
                .Cast<SelectionFilterElement>()
                .OrderBy(s => s.Name))
            {
                rows.Add(new Dictionary<string, object>
                {
                    ["Name"] = set.Name,
                    ["Count"] = set.GetElementIds().Count,
                    ["ElementIdObject"] = set.Id, // Store ElementId for edit system
                    ["Id"] = set.Id.AsLong() // Also store as long for compatibility
                });
            }
            return new CachedList { Rows = rows, Columns = new List<string> { "Name", "Count" } };
        }).Rows;

        if (gridData.Count == 0)
        {
            TaskDialog.Show("Selection Sets",
                "No selection sets found in the current document.");
            return Result.Cancelled;
        }

        // Set UIDocument for automatic edit application
        CustomGUIs.SetCurrentUIDocument(uidoc);

        // Define columns to display
        var columns = new List<string> { "Name", "Count" };

        // Show DataGrid with delete callback
        var selected = CustomGUIs.DataGrid(
            entries: gridData,
            propertyNames: columns,
            spanAllScreens: false,
            onDeleteEntries: (entriesToDelete) =>
            {
                // Delete selection sets in a transaction
                try
                {
                    using (var trans = new Transaction(doc, "Delete Selection Sets"))
                    {
                        trans.Start();

                        foreach (var entry in entriesToDelete)
                        {
                            // Get the ElementId from the entry
                            if (entry.ContainsKey("ElementIdObject") &&
                                entry["ElementIdObject"] is ElementId elemId)
                            {
                                doc.Delete(elemId);
                            }
                            else if (entry.ContainsKey("Id"))
                            {
                                long id = Convert.ToInt64(entry["Id"]);
                                doc.Delete(id.ToElementId());
                            }
                        }

                        trans.Commit();
                    }
                    return true; // Deletion successful
                }
                catch (Exception ex)
                {
                    TaskDialog.Show("Delete Error", $"Failed to delete selection sets: {ex.Message}");
                    return false; // Deletion failed
                }
            }
        );

        // If user selected rows and pressed Enter, select the elements from those selection sets
        if (selected != null && selected.Count > 0)
        {
            var combinedElementIds = new HashSet<ElementId>();

            foreach (var entry in selected)
            {
                // Get the SelectionFilterElement ID
                ElementId selectionSetId = null;
                if (entry.ContainsKey("ElementIdObject") &&
                    entry["ElementIdObject"] is ElementId elemId)
                {
                    selectionSetId = elemId;
                }
                else if (entry.ContainsKey("Id"))
                {
                    long id = Convert.ToInt64(entry["Id"]);
                    selectionSetId = id.ToElementId();
                }

                if (selectionSetId != null)
                {
                    // Get the SelectionFilterElement
                    var selectionSet = doc.GetElement(selectionSetId) as SelectionFilterElement;
                    if (selectionSet != null)
                    {
                        // Add all element IDs from this selection set
                        foreach (var id in selectionSet.GetElementIds())
                        {
                            combinedElementIds.Add(id);
                        }
                    }
                }
            }

            // Select the combined elements using SelectionModeManager
            uidoc.SetSelectionIds(combinedElementIds);
        }

        return Result.Succeeded;
    }
}

#endif
