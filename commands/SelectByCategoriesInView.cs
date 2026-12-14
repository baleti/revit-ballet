using Autodesk.Revit.Attributes;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using System.Collections.Generic;
using System.Linq;

namespace RevitBallet.Commands;


[Transaction(TransactionMode.Manual)]
[Regeneration(RegenerationOption.Manual)]
[CommandMeta("")]
public class SelectByCategoriesInView : IExternalCommand
{
    public Result Execute(ExternalCommandData commandData, ref string message, ElementSet elements)
    {
        UIApplication uiapp = commandData.Application;
        Document doc = uiapp.ActiveUIDocument.Document;
        UIDocument uiDoc = uiapp.ActiveUIDocument;
        
        // Get current selection using SelectionModeManager
        ICollection<ElementId> currentSelection = uiDoc.GetSelectionIds();
        
        // Determine which views to collect elements from
        List<View> viewsToProcess = new List<View>();
        
        if (currentSelection != null && currentSelection.Count > 0)
        {
            // Check if any selected elements are views or viewports
            foreach (ElementId id in currentSelection)
            {
                Element elem = doc.GetElement(id);
                
                // Check if it's a View
                if (elem is View view)
                {
                    // Add the view directly
                    viewsToProcess.Add(view);
                }
                // Check if it's a Viewport
                else if (elem is Viewport viewport)
                {
                    // Get the view from the viewport
                    ElementId viewId = viewport.ViewId;
                    View viewFromViewport = doc.GetElement(viewId) as View;
                    if (viewFromViewport != null)
                    {
                        viewsToProcess.Add(viewFromViewport);
                    }
                }
            }
        }
        
        // If no views or viewports were selected, use the active view
        if (viewsToProcess.Count == 0)
        {
            View activeView = uiapp.ActiveUIDocument.ActiveView;
            viewsToProcess.Add(activeView);
        }
        
        // Build a unique set of category IDs and track Direct Shapes and regular elements separately.
        HashSet<ElementId> categoryIds = new HashSet<ElementId>();
        Dictionary<ElementId, List<DirectShape>> directShapesByCategory = new Dictionary<ElementId, List<DirectShape>>();
        Dictionary<ElementId, List<ElementId>> regularElementsByCategory = new Dictionary<ElementId, List<ElementId>>();
        List<ElementId> elementsNotInGroups = new List<ElementId>();
        List<ElementId> sheetIds = new List<ElementId>();
        List<ElementId> filterIds = new FilteredElementCollector(doc)
            .OfClass(typeof(ParameterFilterElement))
            .Select(e => e.Id).ToList();

        List<ElementId> sharedParamIds = new FilteredElementCollector(doc)
            .OfClass(typeof(SharedParameterElement))
            .Select(e => e.Id).ToList();

        List<ElementId> globalParamIds = new FilteredElementCollector(doc)
            .OfClass(typeof(GlobalParameter))
            .Select(e => e.Id).ToList();

        List<ElementId> projectParamIds = new FilteredElementCollector(doc)
            .WhereElementIsNotElementType()
            .OfClass(typeof(ParameterElement))
            .Cast<ParameterElement>()
            .Where(e => !(e is SharedParameterElement) && !(e is GlobalParameter))
            .Select(e => e.Id).ToList();

        // Collect elements from all views to process
        foreach (View view in viewsToProcess)
        {
            // Skip invalid views
            if (view == null)
                continue;
            
            // Collect elements visible in this view
            FilteredElementCollector collector = new FilteredElementCollector(doc, view.Id);
            
            foreach (Element elem in collector)
            {
                Category category = elem.Category;
                if (category != null)
                {
                    categoryIds.Add(category.Id);
                    
                    // Check if this is a DirectShape
                    if (elem is DirectShape directShape)
                    {
                        if (!directShapesByCategory.ContainsKey(category.Id))
                        {
                            directShapesByCategory[category.Id] = new List<DirectShape>();
                        }
                        // Avoid duplicates when processing multiple views
                        if (!directShapesByCategory[category.Id].Any(ds => ds.Id == directShape.Id))
                        {
                            directShapesByCategory[category.Id].Add(directShape);
                        }
                    }
                    else
                    {
                        // Store regular (non-DirectShape) element IDs
                        if (!regularElementsByCategory.ContainsKey(category.Id))
                        {
                            regularElementsByCategory[category.Id] = new List<ElementId>();
                        }
                        // Avoid duplicates when processing multiple views
                        if (!regularElementsByCategory[category.Id].Contains(elem.Id))
                        {
                            regularElementsByCategory[category.Id].Add(elem.Id);
                        }
                    }
                }
            }
            
            // Additional logic for In-View mode to ensure Views (OST_Viewers) is included
            var viewElementsNotInGroups = new FilteredElementCollector(doc, view.Id)
                .WhereElementIsNotElementType()
                .Where(e => e.GroupId == ElementId.InvalidElementId)
                .Where(e => e.Category != null)
                .Where(e => e.Category.Id.AsLong() != (int)BuiltInCategory.OST_Cameras)
                .Select(e => e.Id)
                .ToList();
            
            // Add to overall list, avoiding duplicates
            foreach (var elemId in viewElementsNotInGroups)
            {
                if (!elementsNotInGroups.Contains(elemId))
                {
                    elementsNotInGroups.Add(elemId);
                }
            }

            // Collect any ViewSheets (sheets) in this view
            var viewSheets = new FilteredElementCollector(doc, view.Id)
                .OfClass(typeof(ViewSheet))
                .Select(e => e.Id)
                .ToList();

            foreach (var sheetId in viewSheets)
            {
                if (!sheetIds.Contains(sheetId))
                {
                    sheetIds.Add(sheetId);
                }
            }
        }
        
        // Check if any element belongs to the OST_Viewers category.
        var viewerElements = elementsNotInGroups
            .Select(id => doc.GetElement(id))
            .Where(e => e != null && e.Category != null &&
                      e.Category.Id.AsLong() == (int)BuiltInCategory.OST_Viewers)
            .ToList();
        
        if (viewerElements.Count > 0)
        {
            ElementId viewersCatId = ((long)BuiltInCategory.OST_Viewers).ToElementId();
            categoryIds.Add(viewersCatId);
            
            foreach (var viewer in viewerElements)
            {
                if (viewer is DirectShape ds)
                {
                    if (!directShapesByCategory.ContainsKey(viewersCatId))
                    {
                        directShapesByCategory[viewersCatId] = new List<DirectShape>();
                    }
                    if (!directShapesByCategory[viewersCatId].Any(d => d.Id == ds.Id))
                    {
                        directShapesByCategory[viewersCatId].Add(ds);
                    }
                }
                else
                {
                    if (!regularElementsByCategory.ContainsKey(viewersCatId))
                    {
                        regularElementsByCategory[viewersCatId] = new List<ElementId>();
                    }
                    if (!regularElementsByCategory[viewersCatId].Contains(viewer.Id))
                    {
                        regularElementsByCategory[viewersCatId].Add(viewer.Id);
                    }
                }
            }
        }
        
        // Collect revisions assigned to any selected sheets
        var revisionIdSet = new HashSet<ElementId>();
        foreach (View view in viewsToProcess)
        {
            if (view is ViewSheet sheet)
                foreach (ElementId revId in sheet.GetAllRevisionIds())
                    revisionIdSet.Add(revId);
        }
        List<ElementId> revisionIds = revisionIdSet.ToList();

        // Build a list of dictionaries for the DataGrid.
        List<Dictionary<string, object>> categoryList = new List<Dictionary<string, object>>();

        // Group viewer elements by their VIEW_FAMILY parameter, separating views from templates
        Dictionary<string, List<ElementId>> viewsByFamily = new Dictionary<string, List<ElementId>>();
        Dictionary<string, List<ElementId>> viewTemplatesByFamily = new Dictionary<string, List<ElementId>>();

        foreach (ElementId id in categoryIds)
        {
            // Handle OST_Viewers specially for in-view mode
            if (id.AsLong() == (int)BuiltInCategory.OST_Viewers)
            {

                // Group the viewer elements by their VIEW_FAMILY parameter, separating views from templates
                var viewers = elementsNotInGroups
                    .Select(eid => doc.GetElement(eid))
                    .Where(e => e != null && e.Category != null &&
                                e.Category.Id.AsLong() == (int)BuiltInCategory.OST_Viewers &&
                                e is View)
                    .Cast<View>()
                    .ToList();

                foreach (var view in viewers)
                {
                    string familyName = view.get_Parameter(BuiltInParameter.VIEW_FAMILY)?.AsValueString() ?? "Unknown";

                    if (view.IsTemplate)
                    {
                        if (!viewTemplatesByFamily.ContainsKey(familyName))
                        {
                            viewTemplatesByFamily[familyName] = new List<ElementId>();
                        }
                        if (!viewTemplatesByFamily[familyName].Contains(view.Id))
                        {
                            viewTemplatesByFamily[familyName].Add(view.Id);
                        }
                    }
                    else
                    {
                        if (!viewsByFamily.ContainsKey(familyName))
                        {
                            viewsByFamily[familyName] = new List<ElementId>();
                        }
                        if (!viewsByFamily[familyName].Contains(view.Id))
                        {
                            viewsByFamily[familyName].Add(view.Id);
                        }
                    }
                }

                // Handle Direct Shapes separately for OST_Viewers
                if (directShapesByCategory.ContainsKey(id))
                {
                    int directShapeCount = directShapesByCategory[id].Count;
                    string directShapeName = "Direct Shapes: Views";
                    var entry = new Dictionary<string, object>
                    {
                        { "Name", directShapeName },
                        { "Count", directShapeCount },
                        { "CategoryId", id },
                        { "IsDirectShape", true },
                        { "DirectShapes", directShapesByCategory[id] }
                    };
                    categoryList.Add(entry);
                }

                continue; // Skip regular processing for OST_Viewers
            }
            
            Category cat = Category.GetCategory(doc, id);
            if (cat != null)
            {
                // Only add the regular category entry if it has non-DirectShape elements
                bool hasRegularElements = regularElementsByCategory.ContainsKey(id) && 
                                        regularElementsByCategory[id].Count > 0;
                
                if (hasRegularElements)
                {
                    var entry = new Dictionary<string, object>
                    {
                        { "Name", cat.Name },
                        { "Count", regularElementsByCategory[id].Count },
                        { "CategoryId", cat.Id },
                        { "IsDirectShape", false },
                        { "ElementIds", regularElementsByCategory[id] }
                    };
                    categoryList.Add(entry);
                }
                
                // If this category contains Direct Shapes, add a separate entry for them
                if (directShapesByCategory.ContainsKey(id))
                {
                    int directShapeCount = directShapesByCategory[id].Count;
                    string directShapeName = $"Direct Shapes: {cat.Name}";
                    var entry = new Dictionary<string, object>
                    {
                        { "Name", directShapeName },
                        { "Count", directShapeCount },
                        { "CategoryId", cat.Id },
                        { "IsDirectShape", true },
                        { "DirectShapes", directShapesByCategory[id] }
                    };
                    categoryList.Add(entry);
                }
            }
        }
        
        // Add split viewer categories based on VIEW_FAMILY, separating views from templates
        foreach (var kvp in viewsByFamily)
        {
            var entry = new Dictionary<string, object>
            {
                { "Name", "Views: " + kvp.Key },
                { "Count", kvp.Value.Count },
                { "CategoryId", ((long)BuiltInCategory.OST_Viewers).ToElementId() },
                { "IsDirectShape", false },
                { "IsViewTemplate", false },
                { "IsViewerFamily", true },
                { "ViewFamilyName", kvp.Key },
                { "ElementIds", kvp.Value }
            };
            categoryList.Add(entry);
        }

        foreach (var kvp in viewTemplatesByFamily)
        {
            var entry = new Dictionary<string, object>
            {
                { "Name", "View Templates: " + kvp.Key },
                { "Count", kvp.Value.Count },
                { "CategoryId", ((long)BuiltInCategory.OST_Viewers).ToElementId() },
                { "IsDirectShape", false },
                { "IsViewTemplate", true },
                { "IsViewerFamily", true },
                { "ViewFamilyName", kvp.Key },
                { "ElementIds", kvp.Value }
            };
            categoryList.Add(entry);
        }

        // Explicit Sections / Elevations / Callouts entries: the markers (heads, elevation
        // marks, callout bubbles) visible in the processed views.
        {
            var sectionIds = new List<ElementId>();
            var elevationIds = new List<ElementId>();
            var calloutIds = new List<ElementId>();

            foreach (View pv in viewsToProcess)
            {
                if (pv == null) continue;

                // Section heads and callout bubbles are "viewer" elements (OST_Viewers), NOT View
                // objects. The matching View always has the viewer's id + 1 (name is the check).
                foreach (Element e in new FilteredElementCollector(doc, pv.Id)
                    .OfCategory(BuiltInCategory.OST_Viewers)
                    .WhereElementIsNotElementType())
                {
                    View v = e as View ?? doc.GetElement((e.Id.AsLong() + 1).ToElementId()) as View;
                    string viewerName = e.get_Parameter(BuiltInParameter.VIEW_NAME)?.AsString() ?? e.Name;
                    if (v == null || v.Name != viewerName)
                        v = new FilteredElementCollector(doc).OfClass(typeof(View)).Cast<View>()
                            .FirstOrDefault(x => !x.IsTemplate && x.Name == viewerName);
                    if (v == null || v.IsTemplate || v.Id == pv.Id) continue;

                    if (v.ViewType == ViewType.Section)
                        sectionIds.Add(e.Id);
                    else if (v.ViewType == ViewType.Elevation)
                    {
                        elevationIds.Add(e.Id);     // elevation viewer element
                        elevationIds.Add(v.Id);     // the elevation view itself
                    }
                    else
                        calloutIds.Add(e.Id);   // plan/detail/etc. views drawn as callouts
                }

                // Callout bubbles of section/elevation type live in OST_Callouts
                foreach (Element e in new FilteredElementCollector(doc, pv.Id)
                    .OfCategory(BuiltInCategory.OST_Callouts)
                    .WhereElementIsNotElementType())
                    calloutIds.Add(e.Id);

                // Elevation marks are ElevationMarker elements (OST_Elev)
                foreach (Element e in new FilteredElementCollector(doc, pv.Id)
                    .OfClass(typeof(ElevationMarker)))
                {
                    elevationIds.Add(e.Id);
                    ElevationMarker em = (ElevationMarker)e;
                    for (int i = 0; i < em.MaximumViewCount; i++)
                    {
                        ElementId evId = em.GetViewId(i);
                        if (evId != null && evId != ElementId.InvalidElementId) elevationIds.Add(evId);
                    }
                }
            }

            sectionIds = sectionIds.Distinct().ToList();
            elevationIds = elevationIds.Distinct().ToList();
            calloutIds = calloutIds.Distinct().ToList();

            // Drop generic entries for these so nothing is listed twice
            categoryList.RemoveAll(c => c["CategoryId"] is ElementId cid2 &&
                !(bool)c["IsDirectShape"] &&
                (cid2.AsLong() == (long)BuiltInCategory.OST_Elev ||
                 cid2.AsLong() == (long)BuiltInCategory.OST_Callouts ||
                 cid2.AsLong() == (long)BuiltInCategory.OST_Sections));

            void AddMarkerEntry(string name, BuiltInCategory bic, List<ElementId> ids)
            {
                if (ids.Count == 0) return;
                categoryList.Add(new Dictionary<string, object>
                {
                    { "Name", name },
                    { "Count", ids.Count },
                    { "CategoryId", ((long)bic).ToElementId() },
                    { "IsDirectShape", false },
                    { "ElementIds", ids }
                });
            }
            AddMarkerEntry("Sections", BuiltInCategory.OST_Sections, sectionIds);
            AddMarkerEntry("Elevations", BuiltInCategory.OST_Elev, elevationIds);
            AddMarkerEntry("Callouts", BuiltInCategory.OST_Callouts, calloutIds);
        }

        // Add Sheets category if any sheets were found
        if (sheetIds.Count > 0)
        {
            var sheetsEntry = new Dictionary<string, object>
            {
                { "Name", "Sheets" },
                { "Count", sheetIds.Count },
                { "CategoryId", ((long)BuiltInCategory.OST_Sheets).ToElementId() },
                { "IsDirectShape", false },
                { "IsSheet", true },
                { "ElementIds", sheetIds }
            };
            categoryList.Add(sheetsEntry);
        }

        if (filterIds.Count > 0)
        {
            var filtersEntry = new Dictionary<string, object>
            {
                { "Name", "View Filters" },
                { "Count", filterIds.Count },
                { "CategoryId", ElementId.InvalidElementId },
                { "IsDirectShape", false },
                { "IsViewFilter", true },
                { "ElementIds", filterIds }
            };
            categoryList.Add(filtersEntry);
        }

        if (sharedParamIds.Count > 0)
        {
            categoryList.Add(new Dictionary<string, object>
            {
                { "Name", "Shared Parameters" },
                { "Count", sharedParamIds.Count },
                { "CategoryId", ElementId.InvalidElementId },
                { "IsDirectShape", false },
                { "ElementIds", sharedParamIds }
            });
        }

        if (globalParamIds.Count > 0)
        {
            categoryList.Add(new Dictionary<string, object>
            {
                { "Name", "Global Parameters" },
                { "Count", globalParamIds.Count },
                { "CategoryId", ElementId.InvalidElementId },
                { "IsDirectShape", false },
                { "ElementIds", globalParamIds }
            });
        }

        if (projectParamIds.Count > 0)
        {
            categoryList.Add(new Dictionary<string, object>
            {
                { "Name", "Project Parameters" },
                { "Count", projectParamIds.Count },
                { "CategoryId", ElementId.InvalidElementId },
                { "IsDirectShape", false },
                { "ElementIds", projectParamIds }
            });
        }

        if (revisionIds.Count > 0)
        {
            categoryList.Add(new Dictionary<string, object>
            {
                { "Name", "Revisions" },
                { "Count", revisionIds.Count },
                { "CategoryId", ElementId.InvalidElementId },
                { "IsDirectShape", false },
                { "ElementIds", revisionIds }
            });
        }

        // Split the Walls category into Walls / Curtain Walls / Stacked Walls by WallKind
        var wallsEntry = categoryList.FirstOrDefault(c =>
            !(bool)c["IsDirectShape"] && c.ContainsKey("ElementIds") &&
            c["CategoryId"] is ElementId cid && cid.AsLong() == (long)BuiltInCategory.OST_Walls);
        if (wallsEntry != null)
        {
            var wallIds = (List<ElementId>)wallsEntry["ElementIds"];
            var curtainIds = new List<ElementId>();
            var stackedIds = new List<ElementId>();
            var basicIds = new List<ElementId>();
            foreach (ElementId wid in wallIds)
            {
                if (doc.GetElement(wid) is Wall w)
                {
                    if (w.WallType.Kind == WallKind.Curtain) curtainIds.Add(wid);
                    else if (w.WallType.Kind == WallKind.Stacked) stackedIds.Add(wid);
                    else basicIds.Add(wid);
                }
                else basicIds.Add(wid);
            }

            if (curtainIds.Count > 0 || stackedIds.Count > 0)
            {
                categoryList.Remove(wallsEntry);
                void AddWallEntry(string name, List<ElementId> ids)
                {
                    if (ids.Count == 0) return;
                    categoryList.Add(new Dictionary<string, object>
                    {
                        { "Name", name },
                        { "Count", ids.Count },
                        { "CategoryId", wallsEntry["CategoryId"] },
                        { "IsDirectShape", false },
                        { "ElementIds", ids }
                    });
                }
                AddWallEntry(((Category)Category.GetCategory(doc, (ElementId)wallsEntry["CategoryId"]))?.Name ?? "Walls", basicIds);
                AddWallEntry("Curtain Walls", curtainIds);
                AddWallEntry("Stacked Walls", stackedIds);
            }
        }

        // Sort the list to keep Direct Shapes grouped with their parent categories
        categoryList = categoryList.OrderBy(c => ((string)c["Name"]).Replace("Direct Shapes: ", "")).ToList();
        
        // Create a title that indicates which views are being processed
        string dialogTitle = null;
        if (viewsToProcess.Count == 1 && viewsToProcess[0] == uiapp.ActiveUIDocument.ActiveView)
        {
            dialogTitle = $"Select Categories from Active View: {viewsToProcess[0].Name}";
        }
        else if (viewsToProcess.Count == 1)
        {
            dialogTitle = $"Select Categories from View: {viewsToProcess[0].Name}";
        }
        else
        {
            dialogTitle = $"Select Categories from {viewsToProcess.Count} Selected Views";
        }
        
        // Define properties to display.
        var propertyNames = new List<string> { "Name", "Count" };
        
        // Show the DataGrid to let the user select one or more categories.
        // Note: CustomGUIs.DataGrid would need an overload that accepts a title parameter
        // If not available, use the standard version
        List<Dictionary<string, object>> selectedCategories = CustomGUIs.DataGrid(categoryList, propertyNames, false);
        if (selectedCategories.Count == 0)
            return Result.Cancelled;
        
        // Gather element IDs for each selected category.
        List<ElementId> elementIds = new List<ElementId>();
        foreach (var selectedCategory in selectedCategories)
        {
            bool isDirectShape = selectedCategory.ContainsKey("IsDirectShape") && (bool)selectedCategory["IsDirectShape"];
            
            if (isDirectShape)
            {
                // Get the Direct Shape IDs
                var directShapes = (List<DirectShape>)selectedCategory["DirectShapes"];
                elementIds.AddRange(directShapes.Select(ds => ds.Id));
            }
            else
            {
                // Get the regular element IDs
                var elementIdList = (List<ElementId>)selectedCategory["ElementIds"];
                elementIds.AddRange(elementIdList);
            }
        }
        
        // Clear the current selection before adding the new elements
        // (since we're now selecting from potentially different views)
        // Use Distinct() to remove any duplicates
        uiDoc.SetSelectionIds(elementIds.Distinct().ToList());
        
        return Result.Succeeded;
    }
}
