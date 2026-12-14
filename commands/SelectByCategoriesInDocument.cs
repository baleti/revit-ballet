using Autodesk.Revit.Attributes;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using System.Collections.Generic;
using System.Linq;

namespace RevitBallet.Commands;

[Transaction(TransactionMode.Manual)]
[Regeneration(RegenerationOption.Manual)]
[CommandMeta("")]
public class SelectByCategoriesInDocument : IExternalCommand
{
    public Result Execute(ExternalCommandData commandData, ref string message, ElementSet elements)
    {
        UIApplication uiapp = commandData.Application;
        Document doc = uiapp.ActiveUIDocument.Document;
        UIDocument uiDoc = uiapp.ActiveUIDocument;
        
        // The document-wide category list walks every element, so it is cached against any model change (CacheKind.Model).
        // Rows hold only ids (DirectShapes included), never Elements. The selection merge below is not cached.
        List<Dictionary<string, object>> categoryList = ModelCache.GetOrBuild(doc, "categoriesInDocument", CacheKind.Model, () =>
        {
            // Build a unique set of category IDs and track Direct Shapes and regular elements separately.
            HashSet<ElementId> categoryIds = new HashSet<ElementId>();
            Dictionary<ElementId, List<DirectShape>> directShapesByCategory = new Dictionary<ElementId, List<DirectShape>>();
            Dictionary<ElementId, List<ElementId>> regularElementsByCategory = new Dictionary<ElementId, List<ElementId>>();

            // Separate tracking for views, view templates, and sheets
            List<ElementId> viewIds = new List<ElementId>();
            List<ElementId> viewTemplateIds = new List<ElementId>();
            List<ElementId> sheetIds = new List<ElementId>();

            // Explicitly collect all sheets first
            FilteredElementCollector sheetCollector = new FilteredElementCollector(doc);
            sheetIds = sheetCollector.OfClass(typeof(ViewSheet)).Select(s => s.Id).ToList();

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

            List<ElementId> revisionIds = new FilteredElementCollector(doc)
                .OfClass(typeof(Revision))
                .Select(e => e.Id).ToList();

            // Explicitly collect all views and view templates
            FilteredElementCollector viewCollector = new FilteredElementCollector(doc);
            foreach (View view in viewCollector.OfClass(typeof(View)).Cast<View>())
            {
                // Skip sheets (they were already collected)
                if (view is ViewSheet)
                    continue;

                if (view.IsTemplate)
                {
                    viewTemplateIds.Add(view.Id);
                }
                else
                {
                    viewIds.Add(view.Id);
                }
            }

            // Collect all other elements from the entire document
            FilteredElementCollector collector = new FilteredElementCollector(doc);
            collector.WhereElementIsNotElementType();

            foreach (Element elem in collector)
            {
                // Skip views and sheets - already processed
                if (elem is View)
                    continue;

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
                        directShapesByCategory[category.Id].Add(directShape);
                    }
                    else
                    {
                        // Store regular (non-DirectShape, non-View) element IDs
                        if (!regularElementsByCategory.ContainsKey(category.Id))
                        {
                            regularElementsByCategory[category.Id] = new List<ElementId>();
                        }
                        regularElementsByCategory[category.Id].Add(elem.Id);
                    }
                }
            }
        
            // Build a list of dictionaries for the DataGrid.
            List<Dictionary<string, object>> builtList = new List<Dictionary<string, object>>();

            foreach (ElementId id in categoryIds)
            {
                // Skip OST_Viewers - we'll handle it separately below
                if (id.AsLong() == (int)BuiltInCategory.OST_Viewers)
                {
                    // Add direct shapes for OST_Viewers if any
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
                            { "DirectShapes", directShapesByCategory[id].Select(d => d.Id).ToList() }
                        };
                        builtList.Add(entry);
                    }
                    continue;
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
                        builtList.Add(entry);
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
                            { "DirectShapes", directShapesByCategory[id].Select(d => d.Id).ToList() }
                        };
                        builtList.Add(entry);
                    }
                }
            }

            // Explicit Sections / Elevations / Callouts entries: every marker (section head,
            // elevation mark, callout bubble) in the whole document.
            {
                var sectionIds = new List<ElementId>();
                var elevationIds = new List<ElementId>();
                var calloutIds = new List<ElementId>();

                // Section heads and callout bubbles are "viewer" elements (OST_Viewers), NOT View
                // objects. The matching View always has the viewer's id + 1 (name is the check).
                List<View> allViews = new FilteredElementCollector(doc).OfClass(typeof(View)).Cast<View>()
                    .Where(x => !x.IsTemplate && !(x is ViewSheet)).ToList();
                foreach (Element e in new FilteredElementCollector(doc)
                    .OfCategory(BuiltInCategory.OST_Viewers)
                    .WhereElementIsNotElementType())
                {
                    if (e is View) continue;
                    View v = doc.GetElement((e.Id.AsLong() + 1).ToElementId()) as View;
                    string viewerName = e.get_Parameter(BuiltInParameter.VIEW_NAME)?.AsString() ?? e.Name;
                    if (v == null || v.Name != viewerName)
                        v = allViews.FirstOrDefault(x => x.Name == viewerName);
                    if (v == null || v.IsTemplate) continue;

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

                foreach (Element e in new FilteredElementCollector(doc)
                    .OfCategory(BuiltInCategory.OST_Callouts)
                    .WhereElementIsNotElementType())
                    calloutIds.Add(e.Id);

                foreach (Element e in new FilteredElementCollector(doc)
                    .OfClass(typeof(ElevationMarker)))
                    elevationIds.Add(e.Id);

                // Elevation views themselves (as in the project browser's Elevations)
                foreach (View ev in allViews.Where(x => x.ViewType == ViewType.Elevation))
                    elevationIds.Add(ev.Id);

                sectionIds = sectionIds.Distinct().ToList();
                elevationIds = elevationIds.Distinct().ToList();
                calloutIds = calloutIds.Distinct().ToList();

                // Drop generic entries for these so nothing is listed twice
                builtList.RemoveAll(c => c["CategoryId"] is ElementId cid2 &&
                    !(bool)c["IsDirectShape"] &&
                    (cid2.AsLong() == (long)BuiltInCategory.OST_Elev ||
                     cid2.AsLong() == (long)BuiltInCategory.OST_Callouts ||
                     cid2.AsLong() == (long)BuiltInCategory.OST_Sections));

                void AddMarkerEntry(string name, BuiltInCategory bic, List<ElementId> ids)
                {
                    if (ids.Count == 0) return;
                    builtList.Add(new Dictionary<string, object>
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

            // Add separate entries for Views, View Templates, and Sheets
            ElementId viewsCategoryId = ((long)BuiltInCategory.OST_Viewers).ToElementId();
            ElementId sheetsCategoryId = ((long)BuiltInCategory.OST_Sheets).ToElementId();

            if (viewIds.Count > 0)
            {
                var viewsEntry = new Dictionary<string, object>
                {
                    { "Name", "Views" },
                    { "Count", viewIds.Count },
                    { "CategoryId", viewsCategoryId },
                    { "IsDirectShape", false },
                    { "IsViewTemplate", false },
                    { "ElementIds", viewIds }
                };
                builtList.Add(viewsEntry);
            }

            if (viewTemplateIds.Count > 0)
            {
                var viewTemplatesEntry = new Dictionary<string, object>
                {
                    { "Name", "View Templates" },
                    { "Count", viewTemplateIds.Count },
                    { "CategoryId", viewsCategoryId },
                    { "IsDirectShape", false },
                    { "IsViewTemplate", true },
                    { "ElementIds", viewTemplateIds }
                };
                builtList.Add(viewTemplatesEntry);
            }

            if (sheetIds.Count > 0)
            {
                var sheetsEntry = new Dictionary<string, object>
                {
                    { "Name", "Sheets" },
                    { "Count", sheetIds.Count },
                    { "CategoryId", sheetsCategoryId },
                    { "IsDirectShape", false },
                    { "IsSheet", true },
                    { "ElementIds", sheetIds }
                };
                builtList.Add(sheetsEntry);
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
                builtList.Add(filtersEntry);
            }

            if (sharedParamIds.Count > 0)
            {
                builtList.Add(new Dictionary<string, object>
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
                builtList.Add(new Dictionary<string, object>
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
                builtList.Add(new Dictionary<string, object>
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
                builtList.Add(new Dictionary<string, object>
                {
                    { "Name", "Revisions" },
                    { "Count", revisionIds.Count },
                    { "CategoryId", ElementId.InvalidElementId },
                    { "IsDirectShape", false },
                    { "ElementIds", revisionIds }
                });
            }

            // Sort the list to keep Direct Shapes grouped with their parent categories
            builtList = builtList.OrderBy(c => ((string)c["Name"]).Replace("Direct Shapes: ", "")).ToList();

            return new CachedList { Rows = builtList, Columns = new List<string> { "Name", "Count" } };
        }).Rows;

        // Define properties to display.
        var propertyNames = new List<string> { "Name", "Count" };
        
        // Show the DataGrid to let the user select one or more categories.
        List<Dictionary<string, object>> selectedCategories = CustomGUIs.DataGrid(categoryList, propertyNames, false);
        if (selectedCategories.Count == 0)
            return Result.Cancelled;
        
        // Gather element IDs for each selected category.
        List<ElementId> elementIds = new List<ElementId>();
        foreach (var selectedCategory in selectedCategories)
        {
            bool isDirectShape = (bool)selectedCategory["IsDirectShape"];
            
            if (isDirectShape)
            {
                // Get the Direct Shape IDs
                var directShapes = (List<ElementId>)selectedCategory["DirectShapes"];
                elementIds.AddRange(directShapes);
            }
            else
            {
                // Get the regular element IDs
                var elementIdList = (List<ElementId>)selectedCategory["ElementIds"];
                elementIds.AddRange(elementIdList);
            }
        }
        
        // Merge with any currently selected elements.
        ICollection<ElementId> currentSelection = uiDoc.GetSelectionIds();
        elementIds.AddRange(currentSelection);
        
        // Update the selection (using Distinct() to remove duplicates).
        uiDoc.SetSelectionIds(elementIds.Distinct().ToList());
        
        return Result.Succeeded;
    }
}
