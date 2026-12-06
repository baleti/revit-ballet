using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using Autodesk.Revit.Attributes;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using RevitBallet.Core.Dxf;
using RevitBallet.Core.Safe;

namespace RevitBallet.Commands;

/// <summary>
/// DWG to detail-item family. Imports a DWG into a scratch Detail Item family document, rebuilds its linework as
/// detail curves and its hatches as filled regions, maps DWG layers to real line-style subcategories, saves the .rfa
/// and optionally loads it into the active project. Nothing is written into the active project besides the load.
/// Text is not recoverable from import geometry (Revit turns DWG text into outlines); it is counted in the report.
/// </summary>
[Transaction(TransactionMode.Manual)]
[CommandMeta("ImportInstance")]
public class DwgToDetailFamily : IExternalCommand
{
    public class Options
    {
        public string DwgPath;                 // used when no ImportInstance is selected
        public string RfaPath;                 // output .rfa
        public string TemplatePath;            // optional explicit .rft
        public bool LoadIntoProject;
        public double LineWeight = 1;          // projection weight for created subcategories
        public Dictionary<string, string> LayerMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase); // layer -> style name
        public int MaxFaces = 10000;            // filled regions slow down slightly worse than linearly: 2000 took 38 s, 6000 took 167 s of building
        public int MaxCurves = 25000;           // refuse bigger drawings: Revit creates curves in O(n^2) time (20000 curves took 10 minutes, 6000 took 41 s)
        public bool VisibleLayersOnly = true;  // layers that are off or frozen in the drawing are not converted (curves, hatches, text)
        public string StylePrefix = "";
        public string TestFault;               // test only: "count" makes the report disagree with the saved file to prove the verification refuses it        // prefix for subcategory names
    }

    public class Report
    {
        public int Curves, FilledRegions, SkippedCurves, SkippedFaces, Texts, SkippedTexts;
        public List<string> Styles = new List<string>(), StyleDetail = new List<string>();
        public string RfaPath, Error, Readback, LoadInfo; public string Timing, Template, Note;
        public override string ToString() =>
            $"template={Template} curves={Curves} texts={Texts} skippedTexts={SkippedTexts} filledRegions={FilledRegions} skippedCurves={SkippedCurves} skippedFaces={SkippedFaces} " +
            $"styles=[{string.Join(",", Styles)}] styleDetail=[{string.Join(" ", StyleDetail)}] rfa={RfaPath}" + (Readback != null ? " readback=" + Readback : "") + (LoadInfo != null ? " load=" + LoadInfo : "") + (Timing != null ? " timing=" + Timing : "") + (Note != null ? " note=" + Note : "") + (Error != null ? " ERROR=" + Error : "");
    }

    public Result Execute(ExternalCommandData commandData, ref string message, ElementSet elements)
    {
        var uiapp = commandData.Application;
        var uidoc = uiapp.ActiveUIDocument;
        var opts = new Options();
        string dwg = null;
        // Non-interactive mode for tests/automation: %APPDATA%\revit-ballet\runtime\dwg2family.json {"dwg":..,"rfa":..,"load":false}, consumed once.
        // one pair of files per Revit version so two instances running side by side never steal each other's arguments
        string yr = uiapp.Application.VersionNumber;
        var argFile = Path.Combine(PathHelper.RuntimeDirectory, "dwg2family." + yr + ".json");
        if (!File.Exists(argFile)) argFile = Path.Combine(PathHelper.RuntimeDirectory, "dwg2family.json"); // legacy name
        if (File.Exists(argFile))
        {
            var j = Newtonsoft.Json.Linq.JObject.Parse(File.ReadAllText(argFile));
            File.Delete(argFile);
            opts.DwgPath = (string)j["dwg"]; opts.RfaPath = (string)j["rfa"]; opts.LoadIntoProject = (bool?)j["load"] ?? false; opts.VisibleLayersOnly = (bool?)j["visibleonly"] ?? true; opts.MaxCurves = (int?)j["maxcurves"] ?? 25000; opts.MaxFaces = (int?)j["maxfaces"] ?? 10000; opts.TestFault = File.Exists(Path.Combine(PathHelper.RuntimeDirectory, "dwg2family.testfaults")) ? (string)j["fault"] : null; // faults only with the flag file
            if (j["layermap"] is Newtonsoft.Json.Linq.JObject lm) foreach (var kv in lm) opts.LayerMap[kv.Key] = (string)kv.Value;
            var r0 = Convert(uiapp, opts);
            File.WriteAllText(Path.Combine(PathHelper.RuntimeDirectory, "dwg2family.result." + yr + ".txt"), r0.ToString());
            File.WriteAllText(Path.Combine(PathHelper.RuntimeDirectory, "dwg2family.result.txt"), r0.ToString());
            if (r0.Error != null) { message = r0.Error; return Result.Failed; }
            return Result.Succeeded;
        }
        if (uidoc != null)
        {
            var sel = uidoc.GetSelectionIds().Select(id => uidoc.Document.GetElement(id)).OfType<ImportInstance>().FirstOrDefault();
            if (sel != null && !sel.IsLinked)
                dwg = GetImportPath(uidoc.Document, sel);
        }
        if (dwg == null && File.Exists(Path.Combine(PathHelper.RuntimeDirectory, "dwg2family.noui")))
        {
            // automation lanes create this flag: a job that arrives without arguments (stale or duplicated) must fail instead of opening a modal dialog that blocks the agent
            message = "no automation arguments (dwg2family.<year>.json) and dwg2family.noui exists: refusing to open a file dialog";
            return Result.Failed;
        }
        if (dwg == null)
        {
            var ofd = new Microsoft.Win32.OpenFileDialog { Filter = "DWG files (*.dwg)|*.dwg", Title = "DWG to detail-item family" };
            if (ofd.ShowDialog() != true) return Result.Cancelled;
            dwg = ofd.FileName;
        }
        opts.DwgPath = dwg;
        var sfd = new Microsoft.Win32.SaveFileDialog
        {
            Filter = "Revit family (*.rfa)|*.rfa",
            FileName = Path.GetFileNameWithoutExtension(dwg) + ".rfa",
            InitialDirectory = Path.GetDirectoryName(dwg)
        };
        if (sfd.ShowDialog() != true) return Result.Cancelled;
        opts.RfaPath = sfd.FileName;
        opts.LoadIntoProject = uidoc != null && !uidoc.Document.IsFamilyDocument;
        var rep = Convert(uiapp, opts);
        if (rep.Error != null) { message = rep.Error; return Result.Failed; }
        return Result.Succeeded;
    }

    static string GetImportPath(Document doc, ImportInstance ii)
    {
        var t = doc.GetElement(ii.GetTypeId()) as CADLinkType;
        // Non-linked imports have no recoverable path; callers fall back to the file dialog.
        var ext = t?.GetExternalFileReference();
        if (ext != null && ext.ExternalFileReferenceType == ExternalFileReferenceType.CADLink)
        {
            var mp = ext.GetAbsolutePath();
            var s = ModelPathUtils.ConvertModelPathToUserVisiblePath(mp);
            if (File.Exists(s)) return s;
        }
        return null;
    }

    /// <summary>Callable from scripts: DwgToDetailFamily.Convert(UIApp, new DwgToDetailFamily.Options{...}).</summary>
    public static Report Convert(UIApplication uiapp, Options o)
    {
        var rep = ConvertCore(uiapp, o);
        if (rep.Error != null) // every refusal leaves a diagnostics file: the temp file that explains it is deleted
        {
            try
            {
                var dd = Path.Combine(PathHelper.RevitBalletDirectory, "diagnostics"); Directory.CreateDirectory(dd);
                File.WriteAllText(Path.Combine(dd, "DwgToDetailFamily_" + DateTime.Now.ToString("yyyyMMdd_HHmmss_fff") + ".txt"), $"{DateTime.Now:O}\r\nsource={o.DwgPath}\r\ntarget={o.RfaPath}\r\n{rep}\r\n");
            }
            catch { }
        }
        return rep;
    }

    static Report ConvertCore(UIApplication uiapp, Options o)
    {
        var rep = new Report { RfaPath = o.RfaPath };
        var sw = System.Diagnostics.Stopwatch.StartNew(); string tImport = "", tRead = "", tBuild = "";
        Document fam = null; string tmp = null;
        try
        {
            var app = uiapp.Application;
            // never let the output path point at the user's source drawing or at anything that is not a family; fail fast on an unusable folder
            var vErr = SafeFileSwap.ValidateOutput(o.RfaPath, o.DwgPath, Path.ChangeExtension(o.DwgPath, ".dxf"), Path.ChangeExtension(o.DwgPath, ".dwg"));
            if (vErr != null) { rep.Error = vErr; return rep; }
            string fullOut = Path.GetFullPath(o.RfaPath);
            var pErr = SafeFileSwap.ProbeFolder(fullOut);
            if (pErr != null) { rep.Error = pErr; return rep; }
            foreach (Document od in app.Documents)
                try { if (!string.IsNullOrEmpty(od.PathName) && string.Equals(Path.GetFullPath(od.PathName), fullOut, StringComparison.OrdinalIgnoreCase)) { rep.Error = "the target family is open in Revit; close it first (writing it would discard your open document or fail): " + fullOut; return rep; } } catch { }
            string tpl = o.TemplatePath ?? FindTemplate(app);
            if (tpl == null) { rep.Error = "Generic Detail Item .rft template not found under " + app.FamilyTemplatePath; return rep; }
            rep.Template = Path.GetFileName(tpl);
            fam = app.NewFamilyDocument(tpl);
            var view = new FilteredElementCollector(fam).OfClass(typeof(ViewPlan)).Cast<ViewPlan>().FirstOrDefault(v => !v.IsTemplate)
                       ?? (View)new FilteredElementCollector(fam).OfClass(typeof(View)).Cast<View>().FirstOrDefault(v => !v.IsTemplate && v.ViewType != ViewType.ProjectBrowser);
            if (view == null) { rep.Error = "no usable view in family template"; return rep; }

            DxfText.HideHiddenLayers = o.VisibleLayersOnly;
            {
                // Revit's import shows a blocking dialog ('extents greater than 1E9') for such drawings: refuse before it can stall the session (needs the DXF; a DWG alone is checked by Revit itself)
                var dxfx = o.DwgPath.EndsWith(".dxf", StringComparison.OrdinalIgnoreCase) ? o.DwgPath : Path.ChangeExtension(o.DwgPath, ".dxf");
                if (AsciiDxfExists(dxfx))
                {
                    try
                    {
                        double mx = MatchRules.MaxAbsCoordinate(DxfText.ReadDxfLines(dxfx));
                        if (mx >= MatchRules.RevitImportExtentLimit) { rep.Error = $"the drawing has coordinates up to {mx:E2} units; Revit cannot import extents above 1E9 (it would open a blocking dialog). Purge or move the far-away objects first."; return rep; }
                    }
                    catch { }
                }
            }
            ElementId importId;
            using (var t = new Transaction(fam, "Import DWG"))
            {
                t.Start();
                { var fh = t.GetFailureHandlingOptions(); fh.SetFailuresPreprocessor(new QuietFailures(rep)); t.SetFailureHandlingOptions(fh); }
                var io = new DWGImportOptions { ColorMode = ImportColorMode.Preserved, Placement = ImportPlacement.Origin, OrientToView = true, VisibleLayersOnly = o.VisibleLayersOnly };
                if (!fam.Import(o.DwgPath, io, view, out importId)) { rep.Error = "Revit could not import the file (empty drawing, corrupt or unsupported DWG/DXF); nothing was written"; return rep; }
                t.Commit();
            }
            tImport = sw.Elapsed.TotalSeconds.ToString("F1");
            var inst = fam.GetElement(importId) as ImportInstance;
            var geoOpts = new Autodesk.Revit.DB.Options { View = view, ComputeReferences = false, IncludeNonVisibleObjects = false };
            var ge = inst.get_Geometry(geoOpts);

            overrideIds.Clear(); collectSkipped = 0;
            var layerInfo = new Dictionary<string, (Color color, int? weight, ElementId pattern)>(StringComparer.OrdinalIgnoreCase);
            var curves = new List<(Curve c, string layer)>();
            var faces = new List<(Face f, string layer)>();
            Collect(fam, ge, curves, faces, layerInfo);
            rep.SkippedCurves += collectSkipped;
            if (curves.Count > o.MaxCurves) { rep.Error = $"the drawing has {curves.Count} curves; the limit is {o.MaxCurves} because Revit's curve creation slows down quadratically (about {Math.Round(41.0 * Math.Pow(curves.Count / 6000.0, 2) / 60.0, 0)} minutes here). Purge hatch patterns / simplify the drawing, or raise the limit."; return rep; }
            if (faces.Count > o.MaxFaces) { rep.Error = $"the drawing has {faces.Count} filled areas; the limit is {o.MaxFaces} because Revit would be blocked for many minutes (6000 took about 3 minutes). Split the drawing or hide layers and run again. Nothing was written."; return rep; }
            // a closed unbound curve that is not a circle (full ellipse, periodic spline) cannot become a detail curve as it is: cut it into two bound halves
            for (int ci = curves.Count - 1; ci >= 0; ci--)
            {
                var (cc, cl) = curves[ci];
                if (cc.IsBound || cc is Arc || !cc.IsCyclic) continue;
                try
                {
                    double per = cc.Period;
                    var h1 = cc.Clone(); h1.MakeBound(0, per / 2);
                    var h2 = cc.Clone(); h2.MakeBound(per / 2, per);
                    if (!h1.IsBound || !h2.IsBound || h1.Length < 0.0027 || h2.Length < 0.0027) throw new InvalidOperationException("bad halves");
                    curves[ci] = (h1, cl); curves.Insert(ci + 1, (h2, cl));
                }
                catch { rep.SkippedCurves++; curves.RemoveAt(ci); /* cannot be cut: left out, counted */ }
            }

            tRead = sw.Elapsed.TotalSeconds.ToString("F1");
            // colour of per-entity overrides: the import hides it, so match override-style curves to explicit-colour DXF segments by end points
            var overrideColor = new Dictionary<string, Color>(StringComparer.OrdinalIgnoreCase);
            var overridePattern = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var matchedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var overrideWeight = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var dxfc = o.DwgPath.EndsWith(".dxf", StringComparison.OrdinalIgnoreCase) ? o.DwgPath : Path.ChangeExtension(o.DwgPath, ".dxf");
            if (AsciiDxfExists(dxfc) && curves.Any(q => q.layer != null && q.layer.Contains(" (override ")))
            {
                try
                {
                    var segs = DxfText.ReadColoredSegments(dxfc);
                    foreach (var (c, layer) in curves)
                    {
                        if (layer == null || !layer.Contains(" (override ") || matchedKeys.Contains(layer)) continue;
                        if (c is Arc ar)
                        {
                            foreach (var sg in segs)
                                if (MatchRules.SegmentMatchesArc(sg, ar.Center.X, ar.Center.Y, ar.Radius))
                                { if (sg.HasColor) overrideColor[layer] = new Color((byte)sg.R, (byte)sg.G, (byte)sg.B); if (sg.Linetype != null) overridePattern[layer] = sg.Linetype; if (sg.Lineweight >= 0) overrideWeight[layer] = sg.Lineweight; matchedKeys.Add(layer); break; }
                            continue;
                        }
                        if (!c.IsBound) continue;
                        XYZ a = c.GetEndPoint(0), b = c.GetEndPoint(1);
                        foreach (var sg in segs)
                        {
                            if (MatchRules.SegmentMatchesEnds(sg, a.X, a.Y, b.X, b.Y)) { if (sg.HasColor) overrideColor[layer] = new Color((byte)sg.R, (byte)sg.G, (byte)sg.B); if (sg.Linetype != null) overridePattern[layer] = sg.Linetype; if (sg.Lineweight >= 0) overrideWeight[layer] = sg.Lineweight; matchedKeys.Add(layer); break; }
                        }
                    }
                }
                catch { }
            }
            var cats = fam.Settings.Categories;
            var owner = fam.OwnerFamily.FamilyCategory;
            var styleByLayer = new Dictionary<string, GraphicsStyle>(StringComparer.OrdinalIgnoreCase);
            GraphicsStyle StyleFor(string layer)
            {
                string name = o.StylePrefix + Sanitize(o.LayerMap.TryGetValue(layer ?? "", out var m) ? m : (layer ?? "0"));
                if (styleByLayer.TryGetValue(name, out var gs)) return gs;
                Category sub = null;
                if (owner.SubCategories.Contains(name)) sub = owner.SubCategories.get_Item(name);
                else
                {
                    sub = cats.NewSubcategory(owner, name);
                    int w = (int)Math.Max(1, o.LineWeight);
                    if (layerInfo.TryGetValue(layer ?? "", out var li))
                    {
                        if (li.weight.HasValue && li.weight.Value >= 1 && li.weight.Value <= 16) w = li.weight.Value;
                        if (li.color != null && li.color.IsValid) { try { sub.LineColor = li.color; } catch { } }
                    }
                    if (overridePattern.TryGetValue(layer ?? "", out var ltn))
                    {
                        var lp = new FilteredElementCollector(fam).OfClass(typeof(LinePatternElement)).Cast<LinePatternElement>().FirstOrDefault(q => q.Name.Equals("IMPORT-" + ltn, StringComparison.OrdinalIgnoreCase) || q.Name.Equals(ltn, StringComparison.OrdinalIgnoreCase));
                        if (lp != null) { try { sub.SetLinePatternId(lp.Id, GraphicsStyleType.Projection); } catch { } }
                    }
                    if (overrideColor.TryGetValue(layer ?? "", out var oc)) { try { sub.LineColor = oc; } catch { }
                    }
                    // measured on the Revit import: DXF lineweight (1/100 mm) <= 56 -> 1, <= 85 -> 2, <= 130 -> 3, <= 179 -> 4, above -> 5
                    if (overrideWeight.TryGetValue(layer ?? "", out var olw)) w = MatchRules.RevitWeight(olw);
                    sub.SetLineWeight(w, GraphicsStyleType.Projection);
                    if (li.pattern != null && li.pattern != ElementId.InvalidElementId && !overridePattern.ContainsKey(layer ?? "")) { try { sub.SetLinePatternId(li.pattern, GraphicsStyleType.Projection); } catch { } }
                }
                gs = sub.GetGraphicsStyle(GraphicsStyleType.Projection);
                styleByLayer[name] = gs; rep.Styles.Add(name);
                try { rep.StyleDetail.Add($"{name}:rgb({sub.LineColor.Red},{sub.LineColor.Green},{sub.LineColor.Blue}):w{sub.GetLineWeight(GraphicsStyleType.Projection)}:pat={(fam.GetElement(sub.GetLinePatternId(GraphicsStyleType.Projection))?.Name ?? "solid")}"); } catch { }
                return gs;
            }

            // Extract everything from the import, then remove it BEFORE creating geometry: a live 10k-curve import makes every later edit crawl.
            var faceLoops = new List<(List<CurveLoop> loops, string layer)>();
            foreach (var (f, layer) in faces)
            {
                try { faceLoops.Add((f.GetEdgesAsCurveLoops().Select(l => FlattenLoop(l)).Where(l => l != null).ToList(), layer)); }
                catch { faceLoops.Add((null, layer)); }
            }
            // hatch colour is not exposed by the import: take it from the sibling DXF HATCH entities, matched to each face by bounding box
            var hatchColor = new Dictionary<int, Color>();
            var dxf0 = o.DwgPath.EndsWith(".dxf", StringComparison.OrdinalIgnoreCase) ? o.DwgPath : Path.ChangeExtension(o.DwgPath, ".dxf");
            if (AsciiDxfExists(dxf0))
            {
                try
                {
                    var hs = DxfText.ReadHatches(dxf0);
                    var usedHatches = new HashSet<int>();
                    for (int i = 0; i < faceLoops.Count; i++)
                    {
                        var loops = faceLoops[i].loops; if (loops == null || loops.Count == 0) continue;
                        var pts = loops.SelectMany(l => l.SelectMany(c => c.Tessellate())).ToList(); if (pts.Count == 0) continue; // tessellated: round shapes have their extremes mid-curve
                        double x0 = pts.Min(q => q.X), x1 = pts.Max(q => q.X), y0 = pts.Min(q => q.Y), y1 = pts.Max(q => q.Y);
                        int hi = MatchRules.FindHatch(hs, x0, x1, y0, y1, usedHatches);
                        if (hi >= 0) hatchColor[i] = new Color((byte)hs[hi].R, (byte)hs[hi].G, (byte)hs[hi].B);
                    }
                }
                catch (Exception hex) { rep.Note = "hatch colour parse failed: " + hex.Message; }
            }
            for (int i = 0; i < faceLoops.Count; i++)
                if (hatchColor.TryGetValue(i, out var hc))
                {
                    string k = $"hatch-{hc.Red:X2}{hc.Green:X2}{hc.Blue:X2}";
                    layerInfo[k] = (hc, null, null);
                    faceLoops[i] = (faceLoops[i].loops, k);
                }
            using (var tdel = new Transaction(fam, "Remove DWG import"))
            {
                tdel.Start();
                { var fh = tdel.GetFailureHandlingOptions(); fh.SetFailuresPreprocessor(new QuietFailures(rep)); tdel.SetFailureHandlingOptions(fh); }
                try { fam.Delete(importId); }
                catch { try { fam.Delete(inst.GetTypeId()); } catch (Exception ex2) { rep.Error = "cannot remove DWG import: " + ex2.Message; return rep; } }
                tdel.Commit();
            }

            using (var t = new Transaction(fam, "Build detail geometry"))
            {
                t.Start();
                if (o.TestFault == "error") fam.PostFailure(new FailureMessage(TestErrorId.Value)); // test only: proves a Revit error rolls back quietly
                var fho = t.GetFailureHandlingOptions(); fho.SetFailuresPreprocessor(new QuietFailures(rep)); fho.SetClearAfterRollback(true); t.SetFailureHandlingOptions(fho);
                const int ChunkSize = 2000; // measured on 6000 curves: 50 -> 94 s, 500 -> 51 s, 2000 -> 41 s (Revit's curve creation cost grows with the number of curves already in the family)
                // group by layer style, create each group with one NewDetailCurveArray call (per-curve creation is superlinear on big files)
                foreach (var grp in curves.GroupBy(x => x.layer ?? ""))
                {
                    var style = StyleFor(grp.Key);
                    var pieces = new List<Curve>();
                    foreach (var x in grp)
                    {
                        var made = Prepare(x.c).ToList();
                        if (made.Count == 0) rep.SkippedCurves++;   // left out on purpose (infinite line/ray, below Revit's short-curve tolerance, cannot be flattened): never silent
                        pieces.AddRange(made);
                    }
                    for (int off = 0; off < pieces.Count; off += ChunkSize)
                    {
                        var chunk = pieces.Skip(off).Take(ChunkSize).ToList();
                        try
                        {
                            var arr = new CurveArray();
                            foreach (var pc in chunk) arr.Append(pc);
                            var made = fam.FamilyCreate.NewDetailCurveArray(view, arr);
                            rep.Curves += chunk.Count;                       // the curves exist now: a style failure below must never trigger the one-by-one retry (it would duplicate them)
                            foreach (DetailCurve dc in made) { try { dc.LineStyle = style; } catch { rep.StyleDetail.Add("lineStyleFailed:" + grp.Key); } }
                        }
                        catch
                        {
                            foreach (var pc in chunk)
                            {
                                try { var dc = fam.FamilyCreate.NewDetailCurve(view, pc); dc.LineStyle = style; rep.Curves++; }
                                catch { rep.SkippedCurves++; }
                            }
                        }
                    }
                }
                var frt = new FilteredElementCollector(fam).OfClass(typeof(FilledRegionType)).FirstOrDefault();
                var solid = new FilteredElementCollector(fam).OfClass(typeof(FillPatternElement)).Cast<FillPatternElement>()
                    .FirstOrDefault(fp => fp.GetFillPattern().IsSolidFill && fp.GetFillPattern().Target == FillPatternTarget.Drafting);
                var regionTypes = new Dictionary<string, ElementId>(StringComparer.OrdinalIgnoreCase);
                ElementId RegionTypeFor(string layer)
                {
                    string key = layer ?? "";
                    if (regionTypes.TryGetValue(key, out var id)) return id;
                    id = frt.Id;
                    try
                    {
                        if (solid != null && layerInfo.TryGetValue(key, out var li) && li.color != null && li.color.IsValid)
                        {
                            string rtName = "DWG " + Sanitize(o.LayerMap.TryGetValue(key, out var m) ? m : key); int rtn = 1;
                            var existingNames = new HashSet<string>(new FilteredElementCollector(fam).OfClass(typeof(FilledRegionType)).Select(q => q.Name));
                            string baseName = rtName; while (existingNames.Contains(rtName)) rtName = baseName + " (" + (++rtn) + ")";
                            var nt = (FilledRegionType)((FilledRegionType)frt).Duplicate(rtName);
                            nt.ForegroundPatternId = solid.Id;
                            nt.ForegroundPatternColor = li.color;
                            id = nt.Id;
                            rep.StyleDetail.Add($"region[{Sanitize(key)}]:rgb({li.color.Red},{li.color.Green},{li.color.Blue})");
                        }
                    }
                    catch (Exception rex) { rep.StyleDetail.Add("regionErr:" + rex.Message); }
                    if (solid == null && !regionTypes.ContainsKey("~nosolid")) { regionTypes["~nosolid"] = id; rep.Note = (rep.Note == null ? "" : rep.Note + " ") + "no solid drafting fill pattern in the template: hatch colours not applied"; }
                    regionTypes[key] = id;
                    return id;
                }
                foreach (var (flat, flayer) in faceLoops)
                {
                    try
                    {
                        if (frt == null || flat == null) { rep.SkippedFaces++; continue; }
                        if (flat.Count == 0) { rep.SkippedFaces++; continue; }
                        var fr = FilledRegion.Create(fam, RegionTypeFor(flayer), view.Id, flat);
                        rep.FilledRegions++;
                    }
                    catch { rep.SkippedFaces++; }
                }
                // DWG text is outlined by the importer; recover strings from a DXF (the file itself, or a sibling .dxf next to the DWG).
                var dxf = o.DwgPath.EndsWith(".dxf", StringComparison.OrdinalIgnoreCase) ? o.DwgPath : Path.ChangeExtension(o.DwgPath, ".dxf");
                if (File.Exists(dxf) && MatchRules.IsBinaryDxf(dxf)) rep.Note = "the sibling .dxf is a BINARY DXF, which is not supported: text, hatch colours and overrides are not recreated (save an ASCII DXF copy instead)";
                else if (File.Exists(dxf) && MatchRules.DxfTooLarge(dxf)) rep.Note = "the sibling .dxf is larger than " + MatchRules.MaxDxfBytes / (1024 * 1024) + " MB and is not read (it could exhaust Revit's memory): text, hatch colours and overrides are not recreated";
                else if (!File.Exists(dxf)) rep.Note = "no sibling .dxf next to the drawing, so any text in it is not recreated (save a DXF copy with the same name to carry the text)";
                if (AsciiDxfExists(dxf) && o.DwgPath.EndsWith(".dwg", StringComparison.OrdinalIgnoreCase))
                {
                    try { if (MatchRules.SiblingIsStale(File.GetLastWriteTimeUtc(o.DwgPath), File.GetLastWriteTimeUtc(dxf))) rep.Note = (rep.Note == null ? "" : rep.Note + " ") + "WARNING: the sibling .dxf is older than the .dwg, so text, hatch colours and overrides may not match the drawing (save a fresh DXF copy)"; } catch { }
                }
                if (AsciiDxfExists(dxf))
                {
                    var baseType = new FilteredElementCollector(fam).OfClass(typeof(TextNoteType)).FirstOrDefault() as TextNoteType;
                    var typeBySize = new Dictionary<long, ElementId>();
                    ElementId TypeFor(double h)
                    {
                        if (h < 0.0005) return baseType.Id; // < ~0.15 mm: unusable, keep template size
                        long key = (long)Math.Round(h * 100000);
                        if (typeBySize.TryGetValue(key, out var id)) return id;
                        id = baseType.Id;
                        try
                        {
                            var nt = (TextNoteType)baseType.Duplicate("DWG text " + Math.Round(key / 100000.0 * 304.8, 3).ToString(System.Globalization.CultureInfo.InvariantCulture) + " mm");
                            // Revit shows a blocking 'Value is out of range' dialog (not an exception) outside 0.2525..413.6451 mm, so clamp first
                            double lo = 0.26 / 304.8, hi = 413.0 / 304.8;
                            if (h < lo || h > hi) { rep.Note = (rep.Note == null ? "" : rep.Note + " ") + $"text height {Math.Round(h * 304.8, 1)} mm outside Revit's range, clamped"; h = Math.Min(hi, Math.Max(lo, h)); }
                            nt.get_Parameter(BuiltInParameter.TEXT_SIZE).Set(h);
                            id = nt.Id;
                        }
                        catch (Exception tex2) { rep.Note = (rep.Note == null ? "" : rep.Note + " ") + "text size " + Math.Round(h * 304.8, 2) + " mm could not be created (" + tex2.Message + "), template size used"; }
                        typeBySize[key] = id;
                        return id;
                    }
                    List<DxfText.Item> dxfTexts = new List<DxfText.Item>();
                    try { dxfTexts = DxfText.Read(dxf); }
                    catch (Exception tex) { rep.Note = (rep.Note == null ? "" : rep.Note + " ") + "DXF text could not be read (" + tex.Message + "); the rest was converted"; }
                    try
                    {
                        var dxfLines = DxfText.ReadDxfLines(dxf);
                        var xrefs = MatchRules.ListXrefs(dxfLines);
                        if (xrefs.Count > 0) rep.Note = (rep.Note == null ? "" : rep.Note + " ") + "WARNING: the drawing references " + xrefs.Count + " external drawing(s) (xref) that are not part of the family: " + string.Join("; ", xrefs.Take(5).Select(x => Path.GetFileName(x.Replace('\\', '/')))) + (xrefs.Count > 5 ? "; ..." : "") + " (bind or explode the xrefs in AutoCAD first)";
                        if (o.VisibleLayersOnly)
                        {
                            var hid = DxfText.HiddenLayers(dxfLines);
                            if (hid.Count > 0) rep.Note = (rep.Note == null ? "" : rep.Note + " ") + "NOTE: " + hid.Count + " layer(s) that are off or frozen in the drawing were left out: " + string.Join(", ", hid.OrderBy(x => x).Take(8)) + (hid.Count > 8 ? ", ..." : "") + " (set visibleonly=false to include them)";
                        }
                        if (MatchRules.InsUnits(dxfLines) == 0) rep.Note = (rep.Note == null ? "" : rep.Note + " ") + "NOTE: the drawing has no units ($INSUNITS 0); millimetres are assumed (a drawing drawn in other units would come out too small or too large)";
                        int paper = MatchRules.CountPaperSpace(dxfLines);
                        if (paper > 0) rep.Note = (rep.Note == null ? "" : rep.Note + " ") + "NOTE: " + paper + " entities in paper space (layouts) are not recreated; only model space is converted";
                        var unsup = MatchRules.CountUnsupported(dxfLines);
                        if (unsup.Count > 0) rep.Note = (rep.Note == null ? "" : rep.Note + " ") + "not recreated (a detail family cannot hold them): " + string.Join(", ", unsup.Select(kv => kv.Value + " " + kv.Key));
                    }
                    catch { }
                    if (DxfText.SkippedInBlocks > 0) rep.Note = (rep.Note == null ? "" : rep.Note + " ") + DxfText.SkippedInBlocks + " block insert(s) not expanded for text (unknown block or nesting deeper than 4)";
                    foreach (var tx in dxfTexts)
                    {
                        try
                        {
                            var opt = new TextNoteOptions(TypeFor(tx.Height)) { HorizontalAlignment = tx.H == 1 ? HorizontalTextAlignment.Center : tx.H == 2 ? HorizontalTextAlignment.Right : HorizontalTextAlignment.Left, VerticalAlignment = tx.V == 2 ? VerticalTextAlignment.Top : tx.V == 1 ? VerticalTextAlignment.Middle : VerticalTextAlignment.Bottom, Rotation = tx.Rotation };
                            TextNote.Create(fam, view.Id, new XYZ(tx.X, tx.Y, 0), tx.Text, opt);
                            rep.Texts++;
                        }
                        catch { rep.SkippedTexts++; }
                    }
                }
                var cst = t.Commit();
                if (cst != TransactionStatus.Committed) { rep.Error = "Revit rolled back the geometry build (" + cst + "); nothing was written. " + rep.Note; return rep; }
            }
            // an existing family must never be replaced by an empty one: a run that produced nothing is refused
            if (rep.Curves + rep.FilledRegions + rep.Texts == 0) { rep.Error = "the drawing produced no curves, filled regions or texts (unsupported entities only?); nothing was written"; return rep; }

            tBuild = sw.Elapsed.TotalSeconds.ToString("F1");
            // Never write the target directly: save beside it, verify by reopening, then swap in. The original is untouched on any failure.
            var full = Path.GetFullPath(o.RfaPath);
            SafeFileSwap.SweepStaleTemps(Path.GetDirectoryName(full), TimeSpan.FromDays(1));
            tmp = SafeFileSwap.NewTempPath(full);
            fam.SaveAs(tmp, new SaveAsOptions { OverwriteExistingFile = true });
            try { fam.Close(false); } catch (Exception cex) { rep.Error = "could not close the family after saving: " + cex.Message; return rep; }
            fam = null;
            if (o.TestFault == "count") rep.Curves += 5;
            var rb = ReadBack(app, tmp, out var cnt);
            // the saved file must contain what the run says it created (curves include 1 edge curve per filled-region boundary segment), and no leftover import
            if (cnt != null)
            {
                var vr = MatchRules.VerifyCounts(cnt[0], cnt[1], cnt[2], cnt[3], rep.Curves, rep.FilledRegions, rep.Texts);
                if (vr != null) { rep.Error = vr + "; target left untouched"; return rep; }
            }
            if (rb.StartsWith("READBACK FAILED")) { rep.Error = "saved family failed verification, target left untouched: " + rb; return rep; }
            rep.Readback = rb;
            if (rep.SkippedCurves > 0) rep.Note = (rep.Note == null ? "" : rep.Note + " ") + "NOTE: " + rep.SkippedCurves + " curve(s) were left out (shorter than Revit's tolerance, infinite lines, or 3D geometry that cannot be drawn flat in the detail plane)";
            rep.Timing = $"import={tImport}s read={tRead}s build={tBuild}s total={sw.Elapsed.TotalSeconds:F1}s";
            if (o.TestFault == "pausecommit") System.Threading.Thread.Sleep(25000); // test only: lets a test pull the network share away between the verified temp file and the swap
            var swapErr = SafeFileSwap.Commit(tmp, full);
            if (swapErr != null) { rep.Error = swapErr; return rep; }
            tmp = null;
            if (o.LoadIntoProject)
            {
                var ad = uiapp.ActiveUIDocument?.Document;
                Document target = ad != null && !ad.IsFamilyDocument ? ad : null;
                bool scratch = false;
                if (target == null) { target = app.NewProjectDocument(UnitSystem.Metric); scratch = true; } // headless/test: throwaway project
                try
                {
                    Family loaded;
                    Document fd = null;
                    try { fd = app.OpenDocumentFile(full); } catch (Exception lex) { rep.Error = "the family WAS written to " + full + " but could not be opened to load it into the project: " + lex.Message; return rep; }
                    try { fd.LoadFamily(target, new OverwriteLoadOptions()); }
                    catch (Exception lex2) { rep.Error = "the family WAS written to " + full + " but loading it into the project failed: " + lex2.Message; return rep; }
                    finally { fd.Close(false); }
                    loaded = new FilteredElementCollector(target).OfClass(typeof(Family)).Cast<Family>().FirstOrDefault(f => f.Name == Path.GetFileNameWithoutExtension(full));
                    if (loaded == null) rep.Error = "the family WAS written to " + full + " but was not found in the project after loading";
                    var nSyms = loaded?.GetFamilySymbolIds().Count ?? 0;
                    rep.LoadInfo = $"{(scratch ? "scratch project" : "active project")} family={loaded?.Name} category={loaded?.FamilyCategory?.Name} symbols={nSyms}";
                }
                finally { if (scratch) target.Close(false); }
            }
        }
        catch (Exception ex) { rep.Error = ex.GetType().Name + ": " + ex.Message; }
        finally
        {
            try { fam?.Close(false); } catch { }
            if (tmp != null) { try { File.Delete(tmp); } catch { } }
        }
        return rep;
    }

    /// <summary>Reopen the saved .rfa and count what is in it (detail curves, filled regions, leftover imports, line styles).</summary>
    static string ReadBack(Autodesk.Revit.ApplicationServices.Application app, string rfa, out int[] counts)
    {
        counts = null;
        Document d = null;
        try
        {
            d = app.OpenDocumentFile(rfa);
            int Count(Type t) => new FilteredElementCollector(d).OfClass(t).GetElementCount();
            counts = new[] { new FilteredElementCollector(d).OfClass(typeof(CurveElement)).GetElementCount(), Count(typeof(FilledRegion)), Count(typeof(TextNote)), Count(typeof(ImportInstance)) };
            try
            {
            var subs = d.OwnerFamily.FamilyCategory.SubCategories.Cast<Category>().Select(c => c.Name).OrderBy(n => n);
            var tinfo = new FilteredElementCollector(d).OfClass(typeof(TextNote)).Cast<TextNote>().Select(tn =>
                $"{Ascii(tn.Text.Trim().Replace("\r", "|"))}@{Math.Round((d.GetElement(tn.GetTypeId()).get_Parameter(BuiltInParameter.TEXT_SIZE).AsDouble()) * 304.8, 2)}mm/{Math.Round(Math.Atan2(tn.BaseDirection.Y, tn.BaseDirection.X) * 180 / Math.PI, 1)}deg@({Math.Round(tn.Coord.X * 304.8, 1)},{Math.Round(tn.Coord.Y * 304.8, 1)})").OrderBy(x => x);
            var rcol = new FilteredElementCollector(d).OfClass(typeof(FilledRegion)).Cast<FilledRegion>().Select(fr => { var t = d.GetElement(fr.GetTypeId()) as FilledRegionType; var c = t?.ForegroundPatternColor; return t == null ? "?" : $"{t.Name}:rgb({c?.Red},{c?.Green},{c?.Blue})"; }).OrderBy(x => x);
            return $"regionTypes=<{string.Join(";", rcol)}> texts=<{string.Join(";", tinfo)}> curveLenMm={Math.Round(new FilteredElementCollector(d).OfClass(typeof(CurveElement)).Cast<CurveElement>().Sum(ce => ce.GeometryCurve?.Length ?? 0) * 304.8, 1)} detailCurves={new FilteredElementCollector(d).OfClass(typeof(CurveElement)).GetElementCount()} filledRegions={Count(typeof(FilledRegion))} textNotes={Count(typeof(TextNote))} imports={Count(typeof(ImportInstance))} cadTypes={Count(typeof(CADLinkType))} subcats=[{string.Join(",", subs)}] category={d.OwnerFamily.FamilyCategory.Name}";
            }
            catch (Exception dx) { return $"detail unavailable ({dx.Message}) counts curves={counts[0]} regions={counts[1]} texts={counts[2]} imports={counts[3]}"; } // cosmetic detail must never reject a file whose counts were read
        }
        catch (Exception ex) { return "READBACK FAILED " + ex.Message; }
        finally { try { d?.Close(false); } catch { } }
    }

    /// <summary>Minimal ASCII DXF reader for TEXT / MTEXT (string, insertion point), coordinates converted to feet from $INSUNITS.</summary>


    /// <summary>Non-ASCII characters as \uXXXX so reports and tests compare them exactly whatever the console encoding.</summary>
    static bool AsciiDxfExists(string path) => File.Exists(path) && !MatchRules.IsBinaryDxf(path) && !MatchRules.DxfTooLarge(path);
    static string Ascii(string t) { var sb = new StringBuilder(); foreach (var c in t) sb.Append(c < 128 ? c.ToString() : "\\u" + ((int)c).ToString("X4")); return sb.ToString(); }

    static int collectSkipped;   // curves dropped while collecting the import geometry (counted into skippedCurves)
    static Dictionary<string, int> overrideIds = new Dictionary<string, int>();
    /// <summary>A thick solid has a top and a bottom face with the same outline: only the first one of them becomes a region.</summary>
    static bool IsDuplicateFootprint(PlanarFace f, List<BoundingBoxUV> seen)
    {
        var tess = f.Triangulate(); var vs = tess.Vertices; if (vs.Count == 0) return false;
        double x0 = vs.Min(v => v.X), x1 = vs.Max(v => v.X), y0 = vs.Min(v => v.Y), y1 = vs.Max(v => v.Y);
        var key = new BoundingBoxUV(x0, y0, x1, y1);
        foreach (var b in seen) if (Math.Abs(b.Min.U - x0) < 1e-6 && Math.Abs(b.Max.U - x1) < 1e-6 && Math.Abs(b.Min.V - y0) < 1e-6 && Math.Abs(b.Max.V - y1) < 1e-6) return true;
        seen.Add(key); return false;
    }

    static void Collect(Document fam, GeometryElement ge, List<(Curve, string)> curves, List<(Face, string)> faces, Dictionary<string, (Color color, int? weight, ElementId pattern)> info)
    {
        foreach (var go in ge)
        {
            if (go is GeometryInstance gi) { Collect(fam, gi.GetInstanceGeometry(), curves, faces, info); continue; }
            var gcat = (fam.GetElement(go.GraphicsStyleId) as GraphicsStyle)?.GraphicsStyleCategory;
            string layer = gcat?.Name;
            // an entity whose colour/weight/linetype differs from its layer gets its own hidden style id in the import (type is not Projection);
            // the API does not expose what the override is, so give each distinct one its own named line style the user can adjust by hand
            if (layer != null && fam.GetElement(go.GraphicsStyleId) is GraphicsStyle ogs && ogs.GraphicsStyleType != GraphicsStyleType.Projection && ogs.GraphicsStyleType != GraphicsStyleType.Cut)
            {
                string gid = go.GraphicsStyleId.ToString(); // ElementId.IntegerValue is gone in Revit 2026
                string ok = layer + " (override " + (overrideIds.TryGetValue(gid, out var n0) ? n0 : (overrideIds[gid] = overrideIds.Count + 1)) + ")";
                if (!info.ContainsKey(ok) && info.ContainsKey(layer)) info[ok] = info[layer];
                else if (!info.ContainsKey(ok)) { try { info[ok] = (gcat.LineColor, gcat.GetLineWeight(GraphicsStyleType.Projection), gcat.GetLinePatternId(GraphicsStyleType.Projection)); } catch { } }
                layer = ok;
            }
            if (layer != null && !info.ContainsKey(layer))
            {
                Color col = null; int? w = null; ElementId pat = null;
                try { col = gcat.LineColor; } catch { }
                try { w = gcat.GetLineWeight(GraphicsStyleType.Projection); } catch { }
                try { pat = gcat.GetLinePatternId(GraphicsStyleType.Projection); } catch { }
                info[layer] = (col, w, pat);
            }
            switch (go)
            {
                case PolyLine pl:
                    var pts = pl.GetCoordinates();
                    for (int i = 0; i + 1 < pts.Count; i++)
                    {
                        // Revit refuses lines below its short-curve tolerance (about 0.0026 ft): such a segment is left out and counted, it must not stop the conversion
                        if (pts[i].DistanceTo(pts[i + 1]) > 0.0027) { try { curves.Add((Line.CreateBound(pts[i], pts[i + 1]), layer)); } catch { collectSkipped++; } }
                        else collectSkipped++;
                    }
                    break;
                case Curve c: curves.Add((c.Clone(), layer)); break;
                case Solid s:
                    var solidBoxes = new List<BoundingBoxUV>();
                    foreach (Face f in s.Faces)
                        if (f is PlanarFace pf && Math.Abs(Math.Abs(pf.FaceNormal.Z) - 1) < 1e-6 && !IsDuplicateFootprint(pf, solidBoxes))
                        {
                            string fl = layer;
                            if (fl == null)
                            {
                                // solids carry no layer style; the import gives them a material whose colour is the hatch colour
                                var mat = fam.GetElement(pf.MaterialElementId) as Material;
                                if (mat?.Color != null && mat.Color.IsValid)
                                {
                                    fl = $"fill-{mat.Color.Red:X2}{mat.Color.Green:X2}{mat.Color.Blue:X2}";
                                    if (!info.ContainsKey(fl)) info[fl] = (mat.Color, null, null);
                                }
                            }
                            faces.Add((pf, fl));
                        }
                    break;
            }
        }
    }

    static IEnumerable<Curve> Prepare(Curve c)
    {
        if (!c.IsBound)
        {
            if (c is Arc ua)
            {
                var ctr = new XYZ(ua.Center.X, ua.Center.Y, 0);
                yield return Arc.Create(ctr, ua.Radius, 0, Math.PI, XYZ.BasisX, XYZ.BasisY);
                yield return Arc.Create(ctr, ua.Radius, Math.PI, 2 * Math.PI, XYZ.BasisX, XYZ.BasisY);
            }
            yield break;
        }
        Curve f = Flatten(c);
        if (f == null || f.Length < 0.0026) yield break; // below Revit short-curve tolerance (~1/32")
        yield return f;
    }

    static Curve Flatten(Curve c)
    {
        var z = c.GetEndPoint(0).Z;
        if (Math.Abs(z) < 1e-9 && Math.Abs(c.GetEndPoint(1).Z) < 1e-9 && !(c is NurbSpline)) return c.Clone();
        try { return c.CreateTransformed(Transform.CreateTranslation(new XYZ(0, 0, -z))); } catch { return null; }
    }

    static CurveLoop FlattenLoop(CurveLoop l)
    {
        var r = new CurveLoop();
        foreach (Curve c in l)
        {
            var f = Flatten(c);
            if (f == null) return null;
            r.Append(f);
        }
        return r;
    }

    static string FindTemplate(Autodesk.Revit.ApplicationServices.Application app)
    {
        // the configured template folder first, then the standard install location for this Revit version
        var roots = new List<string> { app.FamilyTemplatePath };
        roots.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "Autodesk", "RVT " + app.VersionNumber, "Family Templates"));
        foreach (var root in roots)
        {
            if (string.IsNullOrEmpty(root) || !Directory.Exists(root)) continue;
            var all = new List<string>();
            void Scan(string dir, int depth)
            {
                try { all.AddRange(Directory.GetFiles(dir, "*.rft")); } catch { }
                if (depth > 4) return;
                try { foreach (var sub in Directory.GetDirectories(dir)) Scan(sub, depth + 1); } catch { }   // an unreadable folder never aborts the search
            }
            Scan(root, 0);
            string N(string p) => Path.GetFileName(p);
            // exact names first (Generic = imperial template, Metric = metric one), then any 'detail' template that is not a line-based/tag variant (localised installs: 'Detail Item', 'Detailkomponente', 'Elemento de detalle'...)
            var hit = all.FirstOrDefault(p => N(p).Equals("Generic Detail Item.rft", StringComparison.OrdinalIgnoreCase))
                ?? all.FirstOrDefault(p => N(p).Equals("Metric Detail Item.rft", StringComparison.OrdinalIgnoreCase))
                ?? all.FirstOrDefault(p => N(p).IndexOf("Detail Item", StringComparison.OrdinalIgnoreCase) >= 0 && N(p).IndexOf("line based", StringComparison.OrdinalIgnoreCase) < 0 && N(p).IndexOf("tag", StringComparison.OrdinalIgnoreCase) < 0)
                ?? all.FirstOrDefault(p => N(p).IndexOf("detail", StringComparison.OrdinalIgnoreCase) >= 0 && N(p).IndexOf("line", StringComparison.OrdinalIgnoreCase) < 0 && N(p).IndexOf("tag", StringComparison.OrdinalIgnoreCase) < 0 && N(p).IndexOf("callout", StringComparison.OrdinalIgnoreCase) < 0 && N(p).IndexOf("title", StringComparison.OrdinalIgnoreCase) < 0 && N(p).IndexOf("symbol", StringComparison.OrdinalIgnoreCase) < 0);
            if (hit != null) return hit;
        }
        return null;
    }

    static string Sanitize(string s) => MatchRules.SanitizeStyleName(s);

    /// <summary>Keeps Revit from opening a failure dialog during the build: warnings are deleted, errors roll the transaction back (the count verification then refuses the file).</summary>
    static class TestErrorId
    {
        static FailureDefinitionId id;
        public static FailureDefinitionId Value
        {
            get
            {
                if (id == null)
                {
                    id = new FailureDefinitionId(new Guid("6f1b0c1e-2d4a-4c63-9d0f-2a7a1c4e9b11"));
                    FailureDefinition.CreateFailureDefinition(id, FailureSeverity.Error, "DwgToDetailFamily test error");
                }
                return id;
            }
        }
    }

    class QuietFailures : IFailuresPreprocessor
    {
        readonly Report rep;
        public QuietFailures(Report r) { rep = r; }
        public FailureProcessingResult PreprocessFailures(FailuresAccessor fa)
        {
            var msgs = fa.GetFailureMessages();
            bool error = false;
            foreach (var m in msgs)
            {
                if (m.GetSeverity() == FailureSeverity.Warning) fa.DeleteWarning(m);
                else { error = true; rep.Note = (rep.Note == null ? "" : rep.Note + " ") + "revit failure: " + m.GetDescriptionText(); }
            }
            return error ? FailureProcessingResult.ProceedWithRollBack : FailureProcessingResult.Continue;
        }
    }

    class OverwriteLoadOptions : IFamilyLoadOptions
    {
        public bool OnFamilyFound(bool familyInUse, out bool overwriteParameterValues) { overwriteParameterValues = true; return true; }
        public bool OnSharedFamilyFound(Family sharedFamily, bool familyInUse, out FamilySource source, out bool overwriteParameterValues)
        { source = FamilySource.Family; overwriteParameterValues = true; return true; }
    }
}
