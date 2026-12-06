using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using Autodesk.Revit.ApplicationServices;
using Autodesk.Revit.DB;

namespace RevitBallet.Commands
{
    /// <summary>
    /// Caches view grid data for OpenViewsInDocument, OpenViewsInSession, OpenSheetsInDocument, and OpenSheetsInSession commands.
    /// Uses document fingerprints to detect changes and invalidate cache when needed.
    /// Supports separate cache keys (e.g., "views", "sheets") for different data types.
    /// </summary>
    public static class ViewDataCache
    {
        private class CachedViewData
        {
            public string Fingerprint { get; set; }
            public long Version { get; set; } = -1;                  // DocState.Version when saved; -1 = not watched, validate by fingerprint
            public List<Dictionary<string, object>> GridData { get; set; }
            public List<string> Columns { get; set; }
        }

        private class SessionCacheData
        {
            public string SessionFingerprint { get; set; }
            public List<Dictionary<string, object>> GridData { get; set; }
            public List<string> Columns { get; set; }
        }

        // Cache storage: key is "DocumentKey:CacheKey" (e.g., "C:\project.rvt:views", "C:\project.rvt:sheets")
        private static Dictionary<string, CachedViewData> documentCache =
            new Dictionary<string, CachedViewData>();

        // Session cache (for OpenViewsInSession and OpenSheetsInSession) - keyed by cacheKey
        private static Dictionary<string, SessionCacheData> sessionCache =
            new Dictionary<string, SessionCacheData>();

        // ---- event-driven validity -------------------------------------------------------------------------------------------
        // Instead of scanning every view and viewport on each open (about 100 ms on a model with 1300 views, more than rebuilding the rows),
        // a DocumentChanged handler bumps a per-document version when something that feeds these lists changed. The handler does the least
        // possible on Revit's UI thread: id lookups in a HashSet, no element reads except for small batches of added elements.
        private sealed class DocState
        {
            public long Version;
            public HashSet<long> Tracked = new HashSet<long>();      // ids of every View (sheets included) and Viewport as of the last cache save
            public bool Hooked;
        }

        private static readonly Dictionary<string, DocState> docStates = new Dictionary<string, DocState>();
        private static readonly HashSet<Application> hookedApps = new HashSet<Application>();
        private const int MaxInspectedAdded = 200;

        private static long IdOf(ElementId id)
        {
#if REVIT2024 || REVIT2025 || REVIT2026
            return id.Value;
#else
            return id.IntegerValue;
#endif
        }

        private static DocState StateOf(Document doc, bool create)
        {
            string key = GetDocumentKey(doc);
            DocState st;
            if (docStates.TryGetValue(key, out st)) return st;
            if (!create) return null;
            return docStates[key] = new DocState();
        }

        /// <summary>Makes sure the document is watched and its tracked id set is current. Called when a cache entry is saved.</summary>
        private static DocState EnsureState(Document doc)
        {
            var st = StateOf(doc, true);
            try
            {
                var app = doc.Application;
                if (hookedApps.Add(app))
                {
                    app.DocumentChanged += OnDocumentChanged;
                    app.DocumentClosing += (s, e) => { try { var k = GetDocumentKey(e.Document); docStates.Remove(k); foreach (var key in documentCache.Keys.Where(x => x.StartsWith(k + ":")).ToList()) documentCache.Remove(key); sessionCache.Clear(); } catch { } };
                }
                st.Hooked = true;
            }
            catch (Exception) { st.Hooked = false; }
            var tracked = new HashSet<long>();
            foreach (var e in new FilteredElementCollector(doc).WhereElementIsNotElementType().OfClass(typeof(View))) tracked.Add(IdOf(e.Id));
            foreach (var e in new FilteredElementCollector(doc).WhereElementIsNotElementType().OfClass(typeof(Viewport))) tracked.Add(IdOf(e.Id));
            st.Tracked = tracked;
            return st;
        }

        private static void OnDocumentChanged(object sender, Autodesk.Revit.DB.Events.DocumentChangedEventArgs e)
        {
            try
            {
                var doc = e.GetDocument();
                var st = doc == null ? null : StateOf(doc, false);
                if (st == null) return;
                bool relevant = false;
                foreach (var id in e.GetModifiedElementIds()) if (st.Tracked.Contains(IdOf(id))) { relevant = true; break; }
                if (!relevant) foreach (var id in e.GetDeletedElementIds()) if (st.Tracked.Contains(IdOf(id))) { relevant = true; break; }
                if (!relevant)
                {
                    var added = e.GetAddedElementIds();
                    if (added.Count > MaxInspectedAdded) relevant = true;                 // a bulk operation: do not read hundreds of elements here
                    else foreach (var id in added) { var el = doc.GetElement(id); if (el is View || el is Viewport) { relevant = true; break; } }
                }
                if (relevant) st.Version++;
            }
            catch (Exception) { }
        }

        /// <summary>The state string of every open model, or null when one of them is not watched (then the fingerprint is used).</summary>
        private static string SessionVersions(Application app)
        {
            var parts = new List<string>();
            foreach (Document doc in app.Documents)
            {
                if (doc.IsLinked || doc.IsFamilyDocument) continue;
                var st = StateOf(doc, false);
                if (st == null || !st.Hooked) return null;
                parts.Add(GetDocumentKey(doc) + "#" + st.Version);
            }
            parts.Sort(StringComparer.Ordinal);
            return "v:" + string.Join("||", parts);
        }

        /// <summary>
        /// Generates a fingerprint for a document's view state.
        /// Changes when views are added/deleted/renamed or viewports change.
        /// </summary>
        private static string GetDocumentFingerprint(Document doc)
        {
            // Collect view count and IDs
            var views = new FilteredElementCollector(doc)
                .OfClass(typeof(View))
                .Cast<View>()
                .Where(v => !v.IsTemplate &&
                           v.ViewType != ViewType.ProjectBrowser &&
                           v.ViewType != ViewType.SystemBrowser)
                .ToList();

            // Collect viewport count and IDs
            var viewports = new FilteredElementCollector(doc)
                .OfClass(typeof(Viewport))
                .Cast<Viewport>()
                .ToList();

            // Build fingerprint from counts and max IDs
            var sb = new StringBuilder();
            sb.Append($"Views:{views.Count}|");
            sb.Append($"Viewports:{viewports.Count}|");

            // Include max view ID as a proxy for changes
            if (views.Any())
            {
#if REVIT2024 || REVIT2025 || REVIT2026
                long maxViewId = views.Max(v => v.Id.Value);
#else
                long maxViewId = views.Max(v => v.Id.IntegerValue);
#endif
                sb.Append($"MaxViewId:{maxViewId}|");
            }

            // Include max viewport ID as a proxy for changes
            if (viewports.Any())
            {
#if REVIT2024 || REVIT2025 || REVIT2026
                long maxViewportId = viewports.Max(vp => vp.Id.Value);
#else
                long maxViewportId = viewports.Max(vp => vp.Id.IntegerValue);
#endif
                sb.Append($"MaxViewportId:{maxViewportId}|");
            }

            // Include view names hash (detects renames)
            if (views.Any())
            {
#if REVIT2024 || REVIT2025 || REVIT2026
                string viewNamesHash = GetStringHash(
                    string.Join("|", views.OrderBy(v => v.Id.Value).Select(v => v.Name))
                );
#else
                string viewNamesHash = GetStringHash(
                    string.Join("|", views.OrderBy(v => v.Id.IntegerValue).Select(v => v.Name))
                );
#endif
                sb.Append($"ViewNames:{viewNamesHash}|");
            }

            return sb.ToString();
        }

        /// <summary>
        /// Generates a session fingerprint for all open documents.
        /// </summary>
        private static string GetSessionFingerprint(Application app)
        {
            var docFingerprints = new List<string>();

            foreach (Document doc in app.Documents)
            {
                if (doc.IsLinked || doc.IsFamilyDocument)
                    continue;

                string docKey = GetDocumentKey(doc);
                string fingerprint = GetDocumentFingerprint(doc);
                docFingerprints.Add($"{docKey}:{fingerprint}");
            }

            return string.Join("||", docFingerprints.OrderBy(s => s));
        }

        /// <summary>
        /// Gets a unique key for a document (PathName or Title).
        /// </summary>
        private static string GetDocumentKey(Document doc)
        {
            return string.IsNullOrEmpty(doc.PathName)
                ? $"UNSAVED:{doc.Title}"
                : doc.PathName;
        }

        /// <summary>
        /// Computes MD5 hash of a string (for view names, etc.).
        /// </summary>
        private static string GetStringHash(string input)
        {
            using (MD5 md5 = MD5.Create())
            {
                byte[] inputBytes = Encoding.UTF8.GetBytes(input);
                byte[] hashBytes = md5.ComputeHash(inputBytes);
                return BitConverter.ToString(hashBytes).Replace("-", "").Substring(0, 16);
            }
        }

        /// <summary>
        /// Tries to get cached grid data for a document.
        /// Returns true if valid cache exists, false if cache needs to be rebuilt.
        /// </summary>
        public static bool TryGetDocumentCache(
            Document doc,
            out List<Dictionary<string, object>> gridData,
            out List<string> columns)
        {
            return TryGetDocumentCache(doc, "views", out gridData, out columns);
        }

        /// <summary>
        /// Tries to get cached grid data for a document with a specific cache key.
        /// Returns true if valid cache exists, false if cache needs to be rebuilt.
        /// </summary>
        public static bool TryGetDocumentCache(
            Document doc,
            string cacheKey,
            out List<Dictionary<string, object>> gridData,
            out List<string> columns)
        {
            gridData = null;
            columns = null;

            string docKey = GetDocumentKey(doc) + ":" + cacheKey;
            var sw = System.Diagnostics.Stopwatch.StartNew();

            // watched document: valid while nothing relevant changed, no scan of the model at all
            var st = StateOf(doc, false);
            if (st != null && st.Hooked && documentCache.TryGetValue(docKey, out var watched) && watched.Version >= 0)
            {
                bool ok = watched.Version == st.Version;
                Log.Info("ViewDataCache", cacheKey + (ok ? " hit" : " stale") + " (event versions) in " + sw.ElapsedMilliseconds + " ms");
                if (!ok) return false;
                gridData = watched.GridData; columns = watched.Columns;
                return true;
            }

            string currentFingerprint = GetDocumentFingerprint(doc);

            // Check if we have cached data
            if (documentCache.TryGetValue(docKey, out var cached))
            {
                // Validate fingerprint only - no time-based expiration
                if (cached.Fingerprint == currentFingerprint)
                {
                    gridData = cached.GridData;
                    columns = cached.Columns;
                    return true;
                }
            }

            return false;
        }

        /// <summary>
        /// Saves grid data to document cache.
        /// </summary>
        public static void SaveDocumentCache(
            Document doc,
            List<Dictionary<string, object>> gridData,
            List<string> columns)
        {
            SaveDocumentCache(doc, "views", gridData, columns);
        }

        /// <summary>
        /// Saves grid data to document cache with a specific cache key.
        /// </summary>
        public static void SaveDocumentCache(
            Document doc,
            string cacheKey,
            List<Dictionary<string, object>> gridData,
            List<string> columns)
        {
            string docKey = GetDocumentKey(doc) + ":" + cacheKey;
            var sw = System.Diagnostics.Stopwatch.StartNew();
            var st = EnsureState(doc);
            string fingerprint = st.Hooked ? "" : GetDocumentFingerprint(doc);
            Log.Info("ViewDataCache", cacheKey + " saved (" + gridData.Count + " rows) in " + sw.ElapsedMilliseconds + " ms, watched=" + st.Hooked);

            documentCache[docKey] = new CachedViewData
            {
                Version = st.Hooked ? st.Version : -1,
                Fingerprint = fingerprint,
                GridData = gridData,
                Columns = columns
            };
        }

        /// <summary>
        /// Tries to get cached grid data for session (all open documents).
        /// Returns true if valid cache exists, false if cache needs to be rebuilt.
        /// </summary>
        public static bool TryGetSessionCache(
            Application app,
            out List<Dictionary<string, object>> gridData,
            out List<string> columns)
        {
            return TryGetSessionCache(app, "views", out gridData, out columns);
        }

        /// <summary>
        /// Tries to get cached grid data for session (all open documents) with a specific cache key.
        /// Returns true if valid cache exists, false if cache needs to be rebuilt.
        /// </summary>
        public static bool TryGetSessionCache(
            Application app,
            string cacheKey,
            out List<Dictionary<string, object>> gridData,
            out List<string> columns)
        {
            gridData = null;
            columns = null;

            string currentFingerprint = SessionVersions(app) ?? GetSessionFingerprint(app);

            if (sessionCache.TryGetValue(cacheKey, out var cached))
            {
                // Validate fingerprint only - no time-based expiration
                if (cached.SessionFingerprint == currentFingerprint)
                {
                    gridData = cached.GridData;
                    columns = cached.Columns;
                    return true;
                }
            }

            return false;
        }

        /// <summary>
        /// Saves grid data to session cache.
        /// </summary>
        public static void SaveSessionCache(
            Application app,
            List<Dictionary<string, object>> gridData,
            List<string> columns)
        {
            SaveSessionCache(app, "views", gridData, columns);
        }

        /// <summary>
        /// Saves grid data to session cache with a specific cache key.
        /// </summary>
        public static void SaveSessionCache(
            Application app,
            string cacheKey,
            List<Dictionary<string, object>> gridData,
            List<string> columns)
        {
            foreach (Document d in app.Documents)
                if (!d.IsLinked && !d.IsFamilyDocument) { var st0 = StateOf(d, false); if (st0 == null || !st0.Hooked) EnsureState(d); }
            string fingerprint = SessionVersions(app) ?? GetSessionFingerprint(app);

            sessionCache[cacheKey] = new SessionCacheData
            {
                SessionFingerprint = fingerprint,
                GridData = gridData,
                Columns = columns
            };
        }

        /// <summary>
        /// Invalidates cache for a specific document.
        /// Useful when you know a document has changed.
        /// </summary>
        public static void InvalidateDocument(Document doc)
        {
            InvalidateDocument(doc, null);
        }

        /// <summary>
        /// Invalidates cache for a specific document with optional cache key.
        /// If cacheKey is null, invalidates all cache entries for the document.
        /// </summary>
        public static void InvalidateDocument(Document doc, string cacheKey)
        {
            string baseDocKey = GetDocumentKey(doc);

            if (cacheKey != null)
            {
                // Invalidate specific cache entry
                string fullKey = baseDocKey + ":" + cacheKey;
                documentCache.Remove(fullKey);

                // Also invalidate session cache for this key
                sessionCache.Remove(cacheKey);
            }
            else
            {
                // Invalidate all cache entries for this document
                var keysToRemove = documentCache.Keys
                    .Where(k => k.StartsWith(baseDocKey + ":"))
                    .ToList();

                foreach (var key in keysToRemove)
                {
                    documentCache.Remove(key);
                }

                // Also invalidate all session caches
                sessionCache.Clear();
            }
        }

        /// <summary>
        /// Invalidates all caches.
        /// </summary>
        public static void InvalidateAll()
        {
            InvalidateAll(null);
        }

        /// <summary>
        /// Invalidates all caches with optional cache key.
        /// If cacheKey is null, invalidates all cache entries.
        /// </summary>
        public static void InvalidateAll(string cacheKey)
        {
            if (cacheKey != null)
            {
                // Invalidate all document cache entries with this cache key
                var keysToRemove = documentCache.Keys
                    .Where(k => k.EndsWith(":" + cacheKey))
                    .ToList();

                foreach (var key in keysToRemove)
                {
                    documentCache.Remove(key);
                }

                // Also invalidate session cache for this key
                sessionCache.Remove(cacheKey);
            }
            else
            {
                // Invalidate all caches
                documentCache.Clear();
                sessionCache.Clear();
            }
        }

        /// <summary>
        /// Gets cache statistics for diagnostics.
        /// </summary>
        public static string GetCacheStats()
        {
            var sb = new StringBuilder();
            sb.AppendLine($"Document Cache Entries: {documentCache.Count}");
            sb.AppendLine($"Session Cache Entries: {sessionCache.Count}");

            if (documentCache.Any())
            {
                sb.AppendLine("\nDocument Cache Details:");
                foreach (var kvp in documentCache.OrderBy(k => k.Key))
                {
                    sb.AppendLine($"  {kvp.Key}: {kvp.Value.GridData.Count} rows (fingerprint: {kvp.Value.Fingerprint.Substring(0, 40)}...)");
                }
            }

            if (sessionCache.Any())
            {
                sb.AppendLine("\nSession Cache Details:");
                foreach (var kvp in sessionCache.OrderBy(k => k.Key))
                {
                    sb.AppendLine($"  {kvp.Key}: {kvp.Value.GridData.Count} rows");
                }
            }

            return sb.ToString();
        }
    }
}
