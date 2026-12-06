using System;
using System.Collections.Generic;
using System.Linq;
using RevitBallet.Core.Query;
using Xunit;

namespace RevitBallet.Core.Tests
{
    public class QueryCompletionTests
    {
        private static QuerySchema Schema()
        {
            var s = QuerySchema.FromColumns(new[] { "Mark", "Type Name", "Level", "Area" });
            s.IgnoreSpacesInNames = true;
            return s;
        }

        private static IEnumerable<string> Values(IList<string> fields)
        {
            return fields.Contains("Level") ? new[] { "Level 1", "Level 2", "Roof" } : new[] { "x" };
        }

        private static CompletionResult C(string q) { return QueryCompletion.Complete(q, Schema(), Values); }
        private static string Apply(string q, CompletionResult r, int i) { return q.Substring(0, r.Start) + r.Items[i].Insert; }

        [Fact]
        public void DoubleSlashListsEveryColumnAsKeys()
        {
            var r = C("//");
            Assert.Equal("keys", r.Stage);
            Assert.Equal(new[] { "Mark", "TypeName", "Level", "Area" }, r.Items.Select(i => i.Label).ToArray());
            Assert.Equal("//Mark ", Apply("//", r, 0));          // a value follows, so a space is added
        }

        [Fact]
        public void KeyFragmentAndCommaListNarrow()
        {
            var r = C("//are");
            Assert.Equal(new[] { "Area" }, r.Items.Select(i => i.Label).ToArray());
            var r2 = C("//Mark,le");
            Assert.Equal(new[] { "Level" }, r2.Items.Select(i => i.Label).ToArray());
            Assert.Equal("//Mark,Level ", Apply("//Mark,le", r2, 0));
        }

        [Fact]
        public void KeysTokenOfClosedVerbs()
        {
            var r = C("/at ");
            Assert.Equal("keys", r.Stage);
            Assert.Equal(4, r.Items.Count);
            Assert.Equal("/at Area", Apply("/at are", C("/at are"), 0));
            Assert.Equal("/s Mark,Level", Apply("/s Mark,le", C("/s Mark,le"), 0));
            Assert.Equal("/at/Area", Apply("/at/are", C("/at/are"), 0));      // legacy glued spelling
        }

        [Fact]
        public void SortDirectionAfterKeys()
        {
            var r = C("/s Level ");
            Assert.Equal("direction", r.Stage);
            Assert.Equal(new[] { "asc", "desc" }, r.Items.Select(i => i.Insert).ToArray());
            Assert.Single(C("/s Level d").Items);
            Assert.Empty(C("/s Level desc ").Items);                         // already consumed
        }

        [Fact]
        public void ValueStageListsTheColumnsValues()
        {
            var r = C("//Level ");
            Assert.Equal("value", r.Stage);
            Assert.Equal(new[] { "\"Level 1\"", "\"Level 2\"", "Roof" }, r.Items.Select(i => i.Insert).ToArray());
            Assert.Equal(new[] { "Roof" }, C("//Level ro").Items.Select(i => i.Insert).ToArray());
            Assert.Equal(new[] { "Roof" }, C("/fv/Level ro").Items.Select(i => i.Insert).ToArray());
        }

        [Fact]
        public void VerbStageReachesVerbsAndVerbCrossColumn()
        {
            var r = C("/");
            Assert.Equal("verb", r.Stage);
            Assert.Equal("/fv", r.Items[0].Label);
            Assert.Equal("/filter-value", r.Items[0].Alias);
            Assert.Contains(r.Items, i => i.Label == "/s Level");
            var f = C("/ft");
            Assert.Contains(f.Items, i => i.Label == "/ft");
            var t = C("/lev");
            Assert.True(t.Items.Count >= 5);
            Assert.All(t.Items, i => Assert.Contains("Level", i.Label));
            Assert.Equal("/fv/Level ", Apply("/fv/le", C("/lev").Items.Count > 0 ? C("/fv/le") : t, 0).Replace("//", "/"));
        }

        [Fact]
        public void PlainWordsAndQuotesHaveNoCompletion()
        {
            Assert.Empty(C("wall").Items);
            Assert.Empty(C("\"//").Items);
            Assert.Empty(C("").Items);
        }

        [Fact]
        public void NegationPrefixIsKept()
        {
            var r = C("!//are");
            Assert.Equal("!//Area ", Apply("!//are", r, 0));
        }

        [Fact]
        public void KeyListsResolveAsAUnion()
        {
            var s = Schema();
            Assert.Equal(new[] { "Mark", "Area" }, s.Resolve("area,mark,,").Fields.ToArray());
            Assert.Empty(s.Resolve(",").Fields);
        }
    }
}
