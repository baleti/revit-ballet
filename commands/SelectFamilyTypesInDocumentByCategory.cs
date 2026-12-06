#if REVIT2021 || REVIT2022 || REVIT2023 || REVIT2024 || REVIT2025 || REVIT2026
// SelectFamilyTypesInDocumentByCategory.cs
// C# 7.3 – Revit API 2024

using Autodesk.Revit.Attributes;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using System.Collections.Generic;
using System.Linq;

using TaskDialog = Autodesk.Revit.UI.TaskDialog;
namespace RevitBallet.Commands
{
    [Transaction(TransactionMode.Manual)]
    [CommandMeta("Family Type")]
    public class SelectFamilyTypesInDocumentByCategory : IExternalCommand
    {
        public Result Execute(
            ExternalCommandData commandData,
            ref string          message,
            ElementSet          elements)
        {
            UIDocument uidoc = commandData.Application.ActiveUIDocument;
            Document   doc   = uidoc.Document;

            /* ------------------------------------------------------------------
             * 1. Collect every ElementType in the project and build
             *    one Dictionary-row per distinct category.
             * -----------------------------------------------------------------*/

            // The type rows (cached; rebuilt when a type or family changed or elements were added or deleted).
            // Kept in collector order so the category grid lists categories as before. Rows hold ids and strings only.
            var allTypeRows = ModelCache.GetOrBuild(doc, "typesByCategory", CacheKind.Types, () =>
            {
                var rows = new List<Dictionary<string, object>>();
                foreach (ElementType et in new FilteredElementCollector(doc).OfClass(typeof(ElementType)).Cast<ElementType>())
                {
                    Category cat = et.Category;
                    if (cat == null) continue;

                    string familyName;
                    if (et is FamilySymbol fs)
                    {
                        familyName = fs.Family.Name;               // loaded family type
                    }
                    else
                    {
                        Parameter p = et.get_Parameter(BuiltInParameter.SYMBOL_FAMILY_NAME_PARAM);
                        familyName = (!string.IsNullOrEmpty(p?.AsString())) ? p.AsString() : "System Type";
                    }

                    rows.Add(new Dictionary<string, object>
                    {
                        { "Type Name",        et.Name },
                        { "Family",           familyName },
                        { "Category",         cat.Name },
                        { "CategoryId",       cat.Id },
                        { "ElementIdObject",  et.Id }
                    });
                }
                return new CachedList { Rows = rows, Columns = new List<string> { "Type Name", "Family", "Category" } };
            }).Rows;

            var categoryRows = new List<Dictionary<string, object>>();
            var seenIds      = new HashSet<ElementId>();

            foreach (var row in allTypeRows)
            {
                var catId = (ElementId)row["CategoryId"];
                if (seenIds.Add(catId))                         // only once per category
                {
                    categoryRows.Add(new Dictionary<string, object>
                    {
                        { "Id",   catId },                       // keep the ElementId!
                        { "Name", (string)row["Category"] }
                    });
                }
            }

            // Show the category DataGrid.  --- NOTE: keep "Id" so it returns!
            var categoryColumns = new List<string> { "Name", "Id" };

            List<Dictionary<string, object>> selectedCatRows =
                CustomGUIs.DataGrid(
                    categoryRows,
                    categoryColumns,
                    false);

            if (selectedCatRows.Count == 0)
                return Result.Cancelled;

            /* ------------------------------------------------------------------
             * 2. Filter the ElementTypes so we keep only those whose category
             *    matches the user’s selection.
             * -----------------------------------------------------------------*/

            HashSet<ElementId> allowedCategoryIds =
                selectedCatRows
                    .Select(r => (ElementId)r["Id"])
                    .ToHashSet();

            var typeRows = allTypeRows
                .Where(r => allowedCategoryIds.Contains((ElementId)r["CategoryId"]))
                .ToList();

            if (typeRows.Count == 0)
            {
                TaskDialog.Show("Select Types",
                                "No family or system types exist for the selected categories.");
                return Result.Cancelled;
            }

            /* ------------------------------------------------------------------
             * 3. Show the family-/system-type grid (Type | Family | Category).
             *    Rows carry the ElementId of their type.
             * -----------------------------------------------------------------*/

            var typeColumns = new List<string> { "Type Name", "Family", "Category" };

            var selectedTypeRows = CustomGUIs.DataGrid(
                                       typeRows,
                                       typeColumns,
                                       false);

            if (selectedTypeRows.Count == 0)
                return Result.Cancelled;

            /* ------------------------------------------------------------------
             * 5. Convert the selected rows into ElementIds and select them.
             * -----------------------------------------------------------------*/
            List<ElementId> idsToSelect = selectedTypeRows
                .Where(r => r.ContainsKey("ElementIdObject") && r["ElementIdObject"] is ElementId)
                .Select(r => (ElementId)r["ElementIdObject"])
                .ToList();

            uidoc.SetSelectionIds(idsToSelect);

            return Result.Succeeded;
        }
    }
}

#endif
