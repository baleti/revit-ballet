// Export selected elements to a new Revit file
// Automatically resolves viewports to their underlying views
using Autodesk.Revit.Attributes;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using RevitBallet.Commands;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using TaskDialog = Autodesk.Revit.UI.TaskDialog;

namespace RevitBallet.Commands;

[Transaction(TransactionMode.Manual)]
[CommandMeta("Any")]
public class ExportToRvtFile : IExternalCommand
{
    public Result Execute(ExternalCommandData commandData, ref string message, ElementSet elements)
    {
        UIApplication uiApp = commandData.Application;
        UIDocument uiDoc = uiApp.ActiveUIDocument;
        Document doc = uiDoc.Document;

        // Get the selected elements
        ICollection<ElementId> selectedIds = uiDoc.GetSelectionIds();
        if (selectedIds.Count == 0)
        {
            TaskDialog.Show("Error", "Please select at least one element to export.");
            return Result.Failed;
        }

        // Resolve viewports to their underlying views
        List<ElementId> elementsToExport = new List<ElementId>();
        foreach (ElementId selectedId in selectedIds)
        {
            Element selectedElement = doc.GetElement(selectedId);

            // If it's a viewport, get the underlying view
            if (selectedElement is Viewport viewport)
            {
                elementsToExport.Add(viewport.ViewId);
            }
            else
            {
                elementsToExport.Add(selectedId);
            }
        }

        if (elementsToExport.Count == 0)
        {
            TaskDialog.Show("Error", "No valid elements to export after analysis.");
            return Result.Failed;
        }

        // Prompt user to choose location and file name
        SaveFileDialog saveFileDialog = new SaveFileDialog();
        saveFileDialog.Filter = "Revit File (*.rvt)|*.rvt";
        saveFileDialog.Title = "Save As";
        saveFileDialog.ShowDialog(new RevitWindow(Helpers.GetMainWindowHandle(commandData.Application)));

        // Check if the user cancelled the operation
        if (saveFileDialog.FileName == "")
            return Result.Cancelled;

        // Create a new Revit document
        var revitApp = uiApp.Application;
        Document newDoc = null;

        try
        {
            newDoc = revitApp.NewProjectDocument(UnitSystem.Imperial);
        }
        catch (Exception ex)
        {
            TaskDialog.Show("Error", $"Failed to create new document: {ex.Message}");
            return Result.Failed;
        }

        try
        {
            // Copy all elements to the new document in a single batch operation
            ICollection<ElementId> copiedElementIds = null;
            try
            {
                using (Transaction trans = new Transaction(newDoc, "Copy Elements"))
                {
                    trans.Start();

                    CopyPasteOptions copyOptions = new CopyPasteOptions();
                    copiedElementIds = ElementTransformUtils.CopyElements(
                        doc,
                        elementsToExport,
                        newDoc,
                        Transform.Identity,
                        copyOptions);

                    trans.Commit();
                }
            }
            catch (Exception ex)
            {
                TaskDialog.Show("Export Failed",
                    $"Failed to export elements.\n\n" +
                    $"Error: {ex.InnerException?.Message ?? ex.Message}");
                return Result.Failed;
            }

            // Save the new document as .rvt
            string filePath = saveFileDialog.FileName;

            try
            {
                SaveAsOptions saveAsOptions = new SaveAsOptions { OverwriteExistingFile = true };
                newDoc.SaveAs(filePath, saveAsOptions);
            }
            catch (Exception ex)
            {
                TaskDialog.Show("Error", $"Failed to save document: {ex.Message}");
                return Result.Failed;
            }

            return Result.Succeeded;
        }
        finally
        {
            // API-created docs are never shown in the UI; close it or it lingers in the
            // Revit session and keeps being re-registered by the document heartbeat.
            try { newDoc.Close(false); } catch { }
        }
    }
}
