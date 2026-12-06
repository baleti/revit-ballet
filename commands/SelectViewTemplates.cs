using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using Autodesk.Revit.Attributes;
using System.Collections.Generic;
using System.Linq;

namespace RevitBallet.Commands;

[Transaction(TransactionMode.Manual)]
[CommandMeta("View Template")]
public class SelectViewTemplates : IExternalCommand
{
    public Result Execute(ExternalCommandData commandData, ref string message, ElementSet elements)
    {
        UIApplication uiapp = commandData.Application;
        UIDocument   uidoc = uiapp.ActiveUIDocument;
        Document     doc   = uidoc.Document;

        // ───────────────────────────────────────────────────────────────
        // 1-3. View templates with their usage counts (cached against Views).
        //      Rows keep the template's ElementId; no View references are cached.
        // ───────────────────────────────────────────────────────────────
        List<Dictionary<string, object>> templateData = ModelCache.GetOrBuild(doc, "viewTemplates", CacheKind.Views, () =>
        {
            IList<View> viewTemplates = new FilteredElementCollector(doc)
                .OfClass(typeof(View))
                .Cast<View>()
                .Where(v => v.IsTemplate)
                .ToList();

            Dictionary<ElementId, int> usageCount = new Dictionary<ElementId, int>();

            foreach (View v in new FilteredElementCollector(doc)
                                     .OfClass(typeof(View))
                                     .Cast<View>())
            {
                ElementId tid = v.ViewTemplateId;
                if (tid == ElementId.InvalidElementId) continue;

                usageCount[tid] = usageCount.TryGetValue(tid, out int n) ? n + 1 : 1;
            }

            var rows = new List<Dictionary<string, object>>();
            foreach (View tpl in viewTemplates)
            {
                int used = usageCount.TryGetValue(tpl.Id, out int cnt) ? cnt : 0;
                rows.Add(new Dictionary<string, object>
                {
                    { "Title",      tpl.Title },              // Human-readable name in the PB
                    { "View Type",  tpl.ViewType.ToString() },
                    { "Used By",    used },                   // number of views that reference this template
                    { "ElementIdObject", tpl.Id }
                });
            }
            return new CachedList { Rows = rows, Columns = new List<string> { "Title", "View Type", "Used By" } };
        }).Rows;

        // Column order for the grid
        List<string> columns = new List<string> { "Title", "View Type", "Used By" };

        // ───────────────────────────────────────────────────────────────
        // 4. Show the pick list and capture the user’s choice(s)
        // ───────────────────────────────────────────────────────────────
        List<Dictionary<string, object>> picked =
            CustomGUIs.DataGrid(templateData, columns, false);

        // ───────────────────────────────────────────────────────────────
        // 5. If anything was picked, merge into the current selection
        // ───────────────────────────────────────────────────────────────
        if (picked != null && picked.Any())
        {
            ICollection<ElementId> currentSel = uidoc.GetSelectionIds();

            foreach (Dictionary<string, object> row in picked)
            {
                ElementId id = (ElementId)row["ElementIdObject"];
                if (!currentSel.Contains(id))
                    currentSel.Add(id);
            }

            uidoc.SetSelectionIds(currentSel);
            return Result.Succeeded;
        }

        return Result.Cancelled;
    }
}
