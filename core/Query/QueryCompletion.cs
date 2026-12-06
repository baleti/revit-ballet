using System;
using System.Collections.Generic;
using System.Linq;

namespace RevitBallet.Core.Query
{
    /// <summary>One row of the completion popup: what accepting inserts, plus the three display fields of the spec's "suggestion row anatomy".</summary>
    public sealed class CompletionItem
    {
        /// <summary>Replaces the text from <see cref="CompletionResult.Start"/> to the end of the query.</summary>
        public string Insert;
        /// <summary>What the row shows first (the command or key as typed).</summary>
        public string Label;
        /// <summary>Greyed long form: `/filter-type` for `/ft`.</summary>
        public string Alias;
        /// <summary>Greyed one-liner.</summary>
        public string Description;
    }

    public sealed class CompletionResult
    {
        /// <summary>"verb", "keys", "direction" or "value".</summary>
        public string Stage;
        public int Start;
        public List<CompletionItem> Items = new List<CompletionItem>();
    }

    /// <summary>
    /// The completion layer of the picker DSL (~/.config/docs/query-dsl.md, "Autocompletion"), over the same tokenizer as the parser.
    /// It completes the fragment at the END of the query: the verb stage (`/` + Tab lists every verb and every verb crossed with a column),
    /// the keys stage (`//`, `/fv/`, the token after a bare `/ft /at /rt /s`, and after each comma), the sort direction stage and the
    /// value stage (`//keys ` lists the values that column has). Anything else - a plain word - has no completion.
    /// </summary>
    public static class QueryCompletion
    {
        public const int MaxItems = 500;

        private sealed class Span { public int Start; public string Text; }

        private static readonly string[][] Verbs =
        {
            new[] { "fv", "filter-value", "keep the rows whose value matches" },
            new[] { "ft", "filter-type", "show only the matching columns" },
            new[] { "at", "add-type", "add the matching columns" },
            new[] { "rt", "remove-type", "hide the matching columns" },
            new[] { "s", "sort", "order the rows by the columns" },
            new[] { "rv", "reverse", "reverse the order" },
        };

        /// <summary>The key a column is written as in a query: spaces dropped (the grid's schema ignores spaces in names).</summary>
        public static string KeyOf(string field) { return field.Replace(" ", ""); }

        public static CompletionResult Complete(string text, QuerySchema schema, Func<IList<string>, IEnumerable<string>> valuesOf)
        {
            var res = new CompletionResult();
            text = text ?? "";
            var spans = SpansOf(text);
            bool endsOpen = text.Length > 0 && char.IsWhiteSpace(text[text.Length - 1]);
            Span cur;
            var prev = new List<Span>(spans);
            if (endsOpen || spans.Count == 0) cur = new Span { Start = text.Length, Text = "" };
            else { cur = spans[spans.Count - 1]; prev.RemoveAt(prev.Count - 1); }

            int start = cur.Start;
            string c = cur.Text;
            if (c.StartsWith("!", StringComparison.Ordinal)) { c = c.Substring(1); start++; }
            if (c.StartsWith("\"", StringComparison.Ordinal)) return res;          // a quoted run is always literal text

            Span last = prev.Count > 0 ? prev[prev.Count - 1] : null;
            string lastBody = last == null ? null : Body(last.Text);

            if (!c.StartsWith("/", StringComparison.Ordinal))
            {
                if (lastBody != null && IsClosedVerb(lastBody))
                {
                    int comma = c.LastIndexOf(',');
                    KeyItems(res, schema, c.Substring(comma + 1), start + comma + 1, "");
                    res.Stage = "keys";
                    return res;
                }
                if (prev.Count >= 2 && lastBody != null && !lastBody.StartsWith("/", StringComparison.Ordinal) && !last.Text.StartsWith("!", StringComparison.Ordinal)
                    && IsSortVerb(Body(prev[prev.Count - 2].Text)) && !IsDirectionWord(lastBody))
                {
                    res.Stage = "direction"; res.Start = start;
                    foreach (string d in new[] { "asc", "desc" })
                        if (d.StartsWith(c, StringComparison.OrdinalIgnoreCase))
                            res.Items.Add(new CompletionItem { Insert = d, Label = d, Description = d == "asc" ? "smallest first" : "largest first" });
                    return res;
                }
                string viaKeys = lastBody == null ? null : ViaKeys(lastBody);
                if (!string.IsNullOrEmpty(viaKeys) && valuesOf != null)
                {
                    res.Stage = "value"; res.Start = start;
                    var fields = schema.Resolve(viaKeys).Fields;
                    if (fields.Count > 0)
                        foreach (string v in valuesOf(fields))
                        {
                            if (c.Length > 0 && v.IndexOf(c, StringComparison.OrdinalIgnoreCase) < 0) continue;
                            res.Items.Add(new CompletionItem { Insert = Quote(v), Label = v });
                            if (res.Items.Count >= MaxItems) break;
                        }
                    return res;
                }
                return res;                                                       // a plain word
            }

            // a token that starts with '/'
            if (c.StartsWith("//", StringComparison.Ordinal)) return GluedKeys(res, schema, c, start, 2, " ");
            string rest = c.Substring(1);
            int slash = rest.IndexOf('/');
            if (slash < 0)
            {
                VerbItems(res, schema, rest, start);
                res.Stage = "verb";
                return res;
            }
            string verb = rest.Substring(0, slash);
            if (verb == "fv" || verb == "filter-value") return GluedKeys(res, schema, c, start, slash + 2, " ");
            if (IsClosedVerb("/" + verb) && rest.IndexOf('/', slash + 1) < 0) return GluedKeys(res, schema, c, start, slash + 2, "");   // legacy /at/keys
            return res;
        }

        private static CompletionResult GluedKeys(CompletionResult res, QuerySchema schema, string c, int start, int keysAt, string after)
        {
            string keys = c.Substring(keysAt);
            int comma = keys.LastIndexOf(',');
            KeyItems(res, schema, keys.Substring(comma + 1), start + keysAt + comma + 1, after);
            res.Stage = "keys";
            return res;
        }

        private static void KeyItems(CompletionResult res, QuerySchema schema, string frag, int start, string after)
        {
            res.Start = start;
            string f = KeyOf(frag);
            foreach (string field in schema.AllFields())
            {
                string key = KeyOf(field);
                if (f.Length > 0 && key.IndexOf(f, StringComparison.OrdinalIgnoreCase) < 0) continue;
                res.Items.Add(new CompletionItem { Insert = key + after, Label = key, Description = key == field ? "" : field });
                if (res.Items.Count >= MaxItems) break;
            }
        }

        private static void VerbItems(CompletionResult res, QuerySchema schema, string frag, int start)
        {
            res.Start = start;
            Action<string, CompletionItem> add = (full, item) =>
            {
                if (frag.Length > 0 && full.IndexOf(frag, StringComparison.OrdinalIgnoreCase) < 0) return;
                if (res.Items.Count < MaxItems) res.Items.Add(item);
            };
            foreach (var v in Verbs)
                add(v[0] + " " + v[1], new CompletionItem
                {
                    Insert = v[0] == "fv" ? "/fv/" : "/" + v[0] + (v[0] == "rv" ? "" : " "), Label = "/" + v[0], Alias = "/" + v[1], Description = v[2]
                });
            // every key-taking verb crossed with every column: a fragment of the column reaches the whole command
            foreach (var v in Verbs)
            {
                if (v[0] == "rv") continue;
                foreach (string field in schema.AllFields())
                {
                    string key = KeyOf(field);
                    string full = v[0] == "fv" ? "fv/" + key : v[0] + " " + key;
                    add(full, new CompletionItem
                    {
                        Insert = "/" + full + (v[0] == "fv" ? " " : ""), Label = "/" + full, Alias = "/" + v[1], Description = key == field ? "" : field
                    });
                }
            }
        }

        // ------------------------------------------------------------------ tokens

        private static List<Span> SpansOf(string text)
        {
            var list = new List<Span>();
            var sb = new System.Text.StringBuilder();
            int begin = -1; bool inQuote = false;
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (!inQuote && char.IsWhiteSpace(ch))
                {
                    if (begin >= 0) { list.Add(new Span { Start = begin, Text = sb.ToString() }); sb.Clear(); begin = -1; }
                    continue;
                }
                if (begin < 0) begin = i;
                if (ch == '"') inQuote = !inQuote;
                sb.Append(ch);
            }
            if (begin >= 0) list.Add(new Span { Start = begin, Text = sb.ToString() });
            return list;
        }

        private static string Body(string tok) { return tok.StartsWith("!", StringComparison.Ordinal) ? tok.Substring(1) : tok; }

        private static bool IsClosedVerb(string body)
        {
            switch (body) { case "/ft": case "/filter-type": case "/at": case "/add-type": case "/rt": case "/remove-type": case "/s": case "/sort": return true; }
            return false;
        }

        private static bool IsSortVerb(string body) { return body == "/s" || body == "/sort"; }

        private static bool IsDirectionWord(string w) { bool d; return QueryParser.TryParseDirection(w, out d); }

        /// <summary>The keys of a `//keys` or `/fv/keys` token, or null when the token is not one.</summary>
        private static string ViaKeys(string body)
        {
            if (body.StartsWith("//", StringComparison.Ordinal)) return body.Substring(2);
            if (body.StartsWith("/fv/", StringComparison.Ordinal)) return body.Substring(4);
            if (body.StartsWith("/filter-value/", StringComparison.Ordinal)) return body.Substring(14);
            return null;
        }

        private static string Quote(string v)
        {
            return v.IndexOfAny(new[] { ' ', '\t', '"' }) >= 0 ? "\"" + v.Replace("\"", "") + "\"" : v;
        }
    }
}
