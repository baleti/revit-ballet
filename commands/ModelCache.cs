using System;
using System.Collections.Generic;
using System.Linq;
using Autodesk.Revit.ApplicationServices;
using Autodesk.Revit.DB;

namespace RevitBallet.Commands
{
    /// <summary>What a cached list depends on. Each kind has its own version number per document.</summary>
    public enum CacheKind
    {
        /// <summary>Views, sheets, viewports and view templates: names, numbers, which view sits on which sheet. Also view filters, sheet sets, revisions and the browser organisation, because view and sheet lists show them.</summary>
        Views,
        /// <summary>Element types and families: renamed, loaded, deleted. Also changes when any element is added or deleted, because type lists show instance counts.</summary>
        Types,
        /// <summary>Small catalogues: levels, groups, view filters, selection sets, revisions, links, materials.</summary>
        Catalog,
        /// <summary>Anything in the model: bumped by every change. For lists built by walking all elements (material usage, category counts).</summary>
        Model,
    }

    /// <summary>
    /// A cached grid list: rows of plain values and ElementIds (never Element references, those die when the model is synchronised) plus columns.
    /// </summary>
    public sealed class CachedList
    {
        public List<Dictionary<string, object>> Rows;
        public List<string> Columns;
        public CachedList Clone()
        {
            return new CachedList { Rows = Rows.Select(r => new Dictionary<string, object>(r)).ToList(), Columns = new List<string>(Columns) };
        }
    }

    /// <summary>
    /// Whole-model lists that commands show in a picker, kept between runs and invalidated by what Revit tells us changed.
    ///
    /// Revit side stays minimal: one DocumentChanged handler per Revit application that does id lookups in HashSets and bumps a version
    /// number. It reads no model data (except the class of a small batch of added elements). The rebuild happens lazily on the next open,
    /// on the thread that is already running the command. Nothing here reads the model from a background thread (see docs/caching.md).
    /// A synchronise with central, a reload latest, or closing the model drops everything for that document.
    /// </summary>
    public static class ModelCache
    {
        private sealed class Entry { public long Version; public CachedList Data; }

        private sealed class State
        {
            public readonly long[] Version = new long[Kinds];
            public readonly HashSet<long>[] Tracked = new HashSet<long>[Kinds];   // ids whose change matters for the kind
            public readonly Dictionary<string, Entry> Entries = new Dictionary<string, Entry>();
        }

        private static readonly Dictionary<string, State> states = new Dictionary<string, State>();
        private static bool hooked;   // one Revit application per process; Application wrappers are new objects on every call, so they cannot be compared
        private const int MaxInspectedAdded = 200;
        private const int Kinds = 4;

        /// <summary>Counters for tests and the log: hits, misses.</summary>
        public static int Hits, Misses;

        private static long IdOf(ElementId id)
        {
#if REVIT2024 || REVIT2025 || REVIT2026
            return id.Value;
#else
            return id.IntegerValue;
#endif
        }

        private static string KeyOf(Document doc) { return string.IsNullOrEmpty(doc.PathName) ? "UNSAVED:" + doc.Title : doc.PathName; }

        private static void Hook(Application app)
        {
            if (hooked) return;
            hooked = true;
            app.DocumentChanged += OnChanged;
            app.DocumentSynchronizedWithCentral += (s, e) => { try { DropAll(e.Document); } catch { } };
            app.DocumentClosing += (s, e) => { try { states.Remove(KeyOf(e.Document)); } catch { } };
        }

        private static void DropAll(Document doc)
        {
            State st;
            if (doc != null && states.TryGetValue(KeyOf(doc), out st)) for (int i = 0; i < Kinds; i++) st.Version[i]++;
        }

        private static readonly CacheKind[] ViewsOnly = { CacheKind.Views };
        private static readonly CacheKind[] TypesOnly = { CacheKind.Types };
        private static readonly CacheKind[] CatalogOnly = { CacheKind.Catalog };
        private static readonly CacheKind[] CatalogAndViews = { CacheKind.Catalog, CacheKind.Views };

        private static CacheKind[] KindsOfElement(Element el)
        {
            if (el is View || el is Viewport || el is BrowserOrganization) return ViewsOnly;
            if (el is ElementType || el is Family) return TypesOnly;
            if (el is ParameterFilterElement || el is Revision || el is ViewSheetSet) return CatalogAndViews;
            if (el is Level || el is SelectionFilterElement || el is RevitLinkInstance || el is ParameterElement
                || el is Material || el is Group || el is GroupType) return CatalogOnly;
            return null;
        }

        private static void OnChanged(object sender, Autodesk.Revit.DB.Events.DocumentChangedEventArgs e)
        {
            try
            {
                var doc = e.GetDocument();
                State st;
                if (doc == null || !states.TryGetValue(KeyOf(doc), out st)) return;
                var bumped = new bool[Kinds];
                foreach (var set in new[] { e.GetModifiedElementIds(), e.GetDeletedElementIds() })
                    foreach (var id in set)
                        for (int k = 0; k < Kinds; k++)
                            if (!bumped[k] && st.Tracked[k] != null && st.Tracked[k].Contains(IdOf(id))) bumped[k] = true;
                var added = e.GetAddedElementIds();
                var deleted = e.GetDeletedElementIds();
                // type lists show instance counts: any addition or deletion changes them
                if (added.Count > 0 || deleted.Count > 0) bumped[(int)CacheKind.Types] = true;
                // the Model kind depends on everything
                if (added.Count > 0 || deleted.Count > 0 || e.GetModifiedElementIds().Count > 0) bumped[(int)CacheKind.Model] = true;
                if (added.Count > MaxInspectedAdded) { for (int k = 0; k < Kinds; k++) bumped[k] = true; }
                else foreach (var id in added)
                {
                    var kinds = KindsOfElement(doc.GetElement(id));
                    if (kinds != null) foreach (var k in kinds) bumped[(int)k] = true;
                }
                for (int k = 0; k < Kinds; k++) if (bumped[k]) st.Version[k]++;
            }
            catch (Exception) { }
        }

        private static HashSet<long> Collect(Document doc, CacheKind kind)
        {
            var ids = new HashSet<long>();
            Action<Type> add = t =>
            {
                try { foreach (var id in new FilteredElementCollector(doc).OfClass(t).ToElementIds()) ids.Add(IdOf(id)); }
                catch (Exception) { }
            };
            switch (kind)
            {
                case CacheKind.Views:
                    foreach (var t in new[] { typeof(View), typeof(Viewport), typeof(ParameterFilterElement), typeof(ViewSheetSet), typeof(Revision), typeof(BrowserOrganization) }) add(t);
                    break;
                case CacheKind.Types: add(typeof(ElementType)); add(typeof(Family)); break;
                case CacheKind.Model: break;   // any change bumps it
                default:
                    foreach (var t in new[] { typeof(Level), typeof(ParameterFilterElement), typeof(SelectionFilterElement), typeof(Revision), typeof(RevitLinkInstance), typeof(Material), typeof(Group), typeof(GroupType), typeof(ViewSheetSet), typeof(ParameterElement) }) add(t);
                    break;
            }
            return ids;
        }

        /// <summary>
        /// Returns the cached list when nothing it depends on changed, otherwise runs <paramref name="build"/>, caches and returns the result.
        /// The caller always gets its own copy, so editing rows in a grid never corrupts the cache.
        /// </summary>
        public static CachedList GetOrBuild(Document doc, string key, CacheKind kind, Func<CachedList> build)
        {
            var sw = System.Diagnostics.Stopwatch.StartNew();
            State st = null;
            try
            {
                Hook(doc.Application);
                string dk = KeyOf(doc);
                if (!states.TryGetValue(dk, out st)) states[dk] = st = new State();
            }
            catch (Exception) { st = null; }

            Entry en;
            if (st != null && st.Entries.TryGetValue(key, out en) && en.Version == st.Version[(int)kind])
            {
                Hits++;
                Log.Info("ModelCache", key + " hit in " + sw.ElapsedMilliseconds + " ms");
                return en.Data.Clone();
            }

            Misses++;
            long before = st == null ? 0 : st.Version[(int)kind];
            var data = build();
            long built = sw.ElapsedMilliseconds;
            if (st != null && data != null)
            {
                try
                {
                    st.Tracked[(int)kind] = Collect(doc, kind);
                    st.Entries[key] = new Entry { Version = before, Data = data.Clone() };
                }
                catch (Exception) { st.Entries.Remove(key); }
            }
            Log.Info("ModelCache", key + " built in " + built + " ms, cached in " + sw.ElapsedMilliseconds + " ms");
            return data;
        }
    }
}
