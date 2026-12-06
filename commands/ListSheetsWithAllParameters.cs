using System;
using System.Collections.Generic;
using System.Linq;
using Autodesk.Revit.Attributes;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;

namespace RevitBallet.Commands;

[Transaction(TransactionMode.Manual)]
[CommandMeta("Sheet")]
public class ListSheetsWithAllParameters : IExternalCommand
{
    public Result Execute(
      ExternalCommandData commandData,
      ref string message,
      ElementSet elements)
    {
        UIApplication uiApp = commandData.Application;
        UIDocument uiDoc = uiApp.ActiveUIDocument;
        Document doc = uiDoc.Document;

        // All sheets with all their parameters (cached against Views, which also tracks revisions because
        // sheet parameters such as the current revision come from them). Rows keep the sheet's ElementId.
        var cached = ModelCache.GetOrBuild(doc, "sheetsAllParameters", CacheKind.Views, () =>
        {
            var rows = new List<Dictionary<string, object>>();
            HashSet<string> uniqueParameterNames = new HashSet<string>();

            foreach (ViewSheet sheet in new FilteredElementCollector(doc).OfClass(typeof(ViewSheet)).Cast<ViewSheet>())
            {
                Dictionary<string, object> sheetData = new Dictionary<string, object>();

                // Add basic info like Title and Sheet Number
                sheetData.Add("Sheet Title", sheet.Title);
                sheetData.Add("Sheet Number", sheet.SheetNumber);
                sheetData.Add("ElementIdObject", sheet.Id);

                // Iterate over all parameters for each sheet and add them to the dictionary
                foreach (Parameter param in sheet.Parameters)
                {
                    string paramName = param.Definition.Name;
                    if (!sheetData.ContainsKey(paramName)) // Avoid duplicates
                    {
                        sheetData[paramName] = GetParameterValue(param);
                        uniqueParameterNames.Add(paramName);
                    }
                }

                rows.Add(sheetData);
            }

            // Display all unique parameter names as column headers in the DataGrid
            List<string> props = new List<string> { "Sheet Title", "Sheet Number" };
            props.AddRange(uniqueParameterNames);
            return new CachedList { Rows = rows, Columns = props };
        });
        List<Dictionary<string, object>> sheetEntries = cached.Rows;
        List<string> sheetProperties = cached.Columns;

        if (sheetEntries.Count == 0)
        {
            TaskDialog.Show("Sheets", "No sheets found in the project.");
            return Result.Cancelled;
        }

        // Display the DataGrid and let the user select one or more sheets
        List<Dictionary<string, object>> selectedSheets = CustomGUIs.DataGrid(sheetEntries, sheetProperties, false);

        if (selectedSheets.Count == 0)
        {
            return Result.Cancelled;
        }

        // Open the selected sheets
        foreach (var selectedSheetEntry in selectedSheets)
        {
            // Use the stored id to retrieve the actual ViewSheet
            ViewSheet selectedSheet = doc.GetElement((ElementId)selectedSheetEntry["ElementIdObject"]) as ViewSheet;

            if (selectedSheet != null)
            {
                uiDoc.ActiveView = selectedSheet;
            }
        }

        return Result.Succeeded;
    }

    // Helper method to extract parameter values based on parameter type
    private object GetParameterValue(Parameter param)
    {
        switch (param.StorageType)
        {
            case StorageType.Double:
                return param.AsDouble().ToString("0.##"); // Formatting double values
            case StorageType.Integer:
                return param.AsInteger();
            case StorageType.String:
                return param.AsString();
            case StorageType.ElementId:
                ElementId id = param.AsElementId();
                return id.AsLong() != -1 ? id.AsLong().ToString() : "None";
            default:
                return "Unknown";
        }
    }
}
