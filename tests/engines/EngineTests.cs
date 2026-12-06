using System;
using System.Collections;
using System.IO;
using System.Linq;
using RevitBallet.Agents;
using Xunit;

namespace RevitBallet.Engines.Tests
{
    public class ManifestTests
    {
        [Theory, InlineData("roslyn"), InlineData("ironpython2"), InlineData("cpython3")]
        public void Each_engine_ships_a_valid_manifest_and_its_assembly(string name)
        {
            var m = EngineHarness.Manifest(name);
            Assert.Equal(name, m.Name);
            Assert.Equal(1, m.Protocol);
            Assert.True(File.Exists(Path.Combine(EngineHarness.EngineDir(name), m.Assembly)), m.Assembly + " missing");
        }

        [Theory, InlineData("roslyn"), InlineData("ironpython2"), InlineData("cpython3")]
        public void No_Autodesk_binaries_are_shipped_with_an_engine(string name)
        {
            var bad = Directory.GetFiles(EngineHarness.EngineDir(name), "*", SearchOption.AllDirectories)
                .Select(Path.GetFileName).Where(f => f.StartsWith("RevitAPI", StringComparison.OrdinalIgnoreCase) || f.StartsWith("AdWindows", StringComparison.OrdinalIgnoreCase) || f.StartsWith("UIFramework", StringComparison.OrdinalIgnoreCase)).ToList();
            Assert.Empty(bad);
        }
    }

    /// <summary>The same behaviours for every engine; code differs only by language.</summary>
    public class EngineBehaviourTests
    {
        public static System.Collections.Generic.IEnumerable<object[]> Engines()
        {
            yield return new object[] { "roslyn" };
            yield return new object[] { "ironpython2" };
            yield return new object[] { "cpython3" };
        }

        private static IScriptEngine Engine(string name)
        {
            Skip.If(name == "cpython3" && !EngineHarness.CPythonRuntimeAvailable, "the bundled Python runtime can only be loaded on Windows (run fetch-python first)");
            return EngineHarness.Load(name);
        }
        private static bool Py(string name) => name != "roslyn";

        [SkippableTheory, MemberData(nameof(Engines))]
        public void Value_and_output(string name)
        {
            var e = Engine(name);
            var o = EngineHarness.Run(e, Py(name) ? "print('hi')\nout.write('there\\n')\nresult = 6 * 7" : "Console.WriteLine(\"unused\"); Out.WriteLine(\"hi\"); Out.WriteLine(\"there\"); return 6 * 7;");
            Assert.True(o.Ok, o.Run?.ErrorMessage ?? o.FirstError?.Message);
            Assert.Equal(42L, Convert.ToInt64(o.Value));
            Assert.Contains("hi", o.Output); Assert.Contains("there", o.Output);
        }

        [SkippableTheory, MemberData(nameof(Engines))]
        public void Compile_errors_carry_a_line_number(string name)
        {
            var e = Engine(name);
            var o = EngineHarness.Run(e, Py(name) ? "x = 1\ny = (" : "int a = 1;\nint x = ;");
            Assert.False(o.Compile.Success);
            Assert.True(o.FirstError != null && o.FirstError.Line >= 1, "diagnostic line: " + o.FirstError?.Line);
        }

        [SkippableTheory, MemberData(nameof(Engines))]
        public void Runtime_errors_report_message_and_stack(string name)
        {
            var e = Engine(name);
            var o = EngineHarness.Run(e, Py(name) ? "def f():\n    raise ValueError('bad thing')\nf()" : "throw new System.InvalidOperationException(\"bad thing\");");
            Assert.True(o.Compile.Success);
            Assert.False(o.Run.Ok);
            Assert.Equal("runtime", o.Run.ErrorKind);
            Assert.Contains("bad thing", o.Run.ErrorMessage);
            Assert.False(string.IsNullOrEmpty(o.Run.ErrorStack));
        }

        [SkippableTheory, MemberData(nameof(Engines))]
        public void Sessions_carry_state_between_jobs_and_reset(string name)
        {
            var e = Engine(name);
            var s = new EngineSession { Name = "t" };
            Assert.True(EngineHarness.Run(e, Py(name) ? "counter = 5" : "var counter = 5;", s).Ok);
            var o = EngineHarness.Run(e, Py(name) ? "result = counter + 1" : "return counter + 1;", s);
            Assert.True(o.Ok, o.Run?.ErrorMessage ?? o.FirstError?.Message);
            Assert.Equal(6L, Convert.ToInt64(o.Value));
            e.ResetSession(s);
            var after = EngineHarness.Run(e, Py(name) ? "result = counter" : "return counter;", s);
            Assert.False(after.Ok);
        }

        [SkippableTheory, MemberData(nameof(Engines))]
        public void Scripts_see_the_Revit_globals(string name)
        {
            var e = Engine(name);
            var o = EngineHarness.Run(e, Py(name) ? "result = doc.Title + '/' + uiapp.VersionNumber" : "return Doc.Title + \"/\" + UIApp.VersionNumber;");
            Assert.True(o.Ok, o.Run?.ErrorMessage ?? o.FirstError?.Message);
            Assert.Equal("stub document/2026", Convert.ToString(o.Value));
        }

        [SkippableTheory, MemberData(nameof(Engines))]
        public void A_script_that_checks_the_cancellation_token_stops(string name)
        {
            var e = Engine(name);
            var code = Py(name) ? "import time\nwhile not cancel.is_set():\n    time.sleep(0.01)\nresult = 1" : "while (!Cancel.IsCancellationRequested) { System.Threading.Thread.Sleep(10); } return 1;";
            var o = EngineHarness.Run(e, code, cancelAfterMs: 400, hardLimitMs: 15000);
            Assert.True(o.Compile.Success);
            Assert.NotNull(o.Run);   // returned instead of hanging
        }

        [SkippableTheory, InlineData("ironpython2"), InlineData("cpython3")]
        public void Python_engines_stop_a_hot_loop_without_cooperation(string name)
        {
            var e = Engine(name);
            var o = EngineHarness.Run(e, "while True:\n    pass", cancelAfterMs: 500, hardLimitMs: 15000);
            Assert.False(o.Run.Ok);
            Assert.Equal("cancelled", o.Run.ErrorKind);
        }

        [SkippableTheory, InlineData("ironpython2"), InlineData("cpython3")]
        public void Python_engines_import_the_standard_library(string name)
        {
            var e = Engine(name);
            var o = EngineHarness.Run(e, "import os, re, json, collections\nresult = json.dumps({'a': 1})");
            Assert.True(o.Ok, o.Run?.ErrorMessage ?? o.FirstError?.Message);
            Assert.Equal("{\"a\": 1}", Convert.ToString(o.Value));
        }

        [SkippableTheory, MemberData(nameof(Engines))]
        public void Non_ascii_text_survives(string name)
        {
            var e = Engine(name);
            var code = Py(name) ? "result = u'h\\u00e9llo \\u20ac'" : "return \"h\\u00e9llo \\u20ac\";";
            var o = EngineHarness.Run(e, code);
            Assert.True(o.Ok, o.Run?.ErrorMessage ?? o.FirstError?.Message);
            Assert.Equal("h\u00e9llo \u20ac", Convert.ToString(o.Value));
        }

        // ---- cancellation points inserted by the Roslyn engine (CancelRewriter): no script has to check Cancel itself ----

        private static Outcome Cancelled(string code) => EngineHarness.Run(Engine("roslyn"), code, cancelAfterMs: 400, hardLimitMs: 15000);

        [Theory]
        [InlineData("while (true) { }")]
        [InlineData("for (long i = 0; ; i++) { var x = i * 2; }")]
        [InlineData("foreach (var i in System.Linq.Enumerable.Range(0, int.MaxValue)) { var x = i * 2; }")]
        [InlineData("do { } while (true);")]
        [InlineData("while (true) ;")]
        [InlineData("int n = 0; while (true) n++;")]
        public void Roslyn_stops_a_loop_that_never_checks_Cancel(string code)
        {
            var o = Cancelled(code);
            Assert.True(o.Compile.Success, o.FirstError?.Message);
            Assert.NotNull(o.Run);
            Assert.Equal("cancelled", o.Run.ErrorKind);
        }

        [Fact]
        public void Roslyn_stops_a_slow_expression_lambda_inside_LINQ()
        {
            var o = Cancelled("return System.Linq.Enumerable.Range(0, int.MaxValue).Where(i => i % 7 == 3).Select(i => i * 2).Count();");
            Assert.True(o.Compile.Success, o.FirstError?.Message);
            Assert.Equal("cancelled", o.Run.ErrorKind);
        }

        [Fact]
        public void Roslyn_stops_loops_inside_local_functions_and_lambdas()
        {
            var o = Cancelled("long F() { long n = 0; while (true) { n++; } } Func<long> g = () => F(); return g();");
            Assert.True(o.Compile.Success, o.FirstError?.Message);
            Assert.NotNull(o.Run);
            Assert.False(o.Run.Ok);
        }

        [Fact]
        public void Roslyn_cancellation_cannot_be_swallowed_by_a_catch_block()
        {
            var o = Cancelled("try { while (true) { } } catch (Exception) { } return 1;");
            Assert.True(o.Compile.Success, o.FirstError?.Message);
            Assert.Equal("cancelled", o.Run.ErrorKind);
        }

        [Fact]
        public void Roslyn_runs_finally_blocks_when_cancelled()
        {
            var o = Cancelled("try { while (true) { } } finally { Out.WriteLine(\"cleanup ran\"); }");
            Assert.Equal("cancelled", o.Run.ErrorKind);
            Assert.Contains("cleanup ran", o.Output);
        }

        [Fact]
        public void Roslyn_instrumentation_keeps_results_and_void_lambdas_working()
        {
            var o = EngineHarness.Run(Engine("roslyn"), "var l = new List<int> { 1, 2, 3 }; l.ForEach(x => Out.WriteLine(x)); return l.Select(x => x * 2).Sum();");
            Assert.True(o.Ok, o.Run?.ErrorMessage ?? o.FirstError?.Message);
            Assert.Equal(12, Convert.ToInt32(o.Value));
            Assert.Contains("2", o.Output);
            Assert.DoesNotContain(o.Compile.Diagnostics, d => d.Id == "cancel-not-instrumented");
        }

        [Fact]
        public void Roslyn_compile_errors_keep_their_line_number_after_instrumentation()
        {
            var o = EngineHarness.Run(Engine("roslyn"), "var a = 1;\nforeach (var i in new[] { 1, 2 }) { a += i; }\nvar b = nope;\nreturn a;");
            Assert.False(o.Compile.Success);
            Assert.Equal(3, o.FirstError.Line);
        }

        [Fact]
        public void Roslyn_sessions_still_carry_state_with_instrumented_scripts()
        {
            var e = Engine("roslyn");
            var s = new EngineSession { Name = "cancel-rewrite" };
            var a = EngineHarness.Run(e, "int total = 0; for (int i = 1; i <= 4; i++) { total += i; }", s);
            Assert.True(a.Ok, a.Run?.ErrorMessage ?? a.FirstError?.Message);
            var b = EngineHarness.Run(e, "foreach (var k in new[] { 10 }) { total += k; } return total;", s);
            Assert.True(b.Ok, b.Run?.ErrorMessage ?? b.FirstError?.Message);
            Assert.Equal(20, Convert.ToInt32(b.Value));
        }

        [Fact]
        public void Roslyn_scripts_can_use_common_framework_types()
        {
            // on .NET Framework a script used to see only mscorlib and System.Core: System.Diagnostics.Process did not even compile
            var e = EngineHarness.Load("roslyn");
            var o = EngineHarness.Run(e, "return System.Diagnostics.Process.GetCurrentProcess().Id > 0 && new System.Xml.XmlDocument() != null;");
            Assert.True(o.Ok, o.Run?.ErrorMessage ?? o.FirstError?.Message);
            Assert.Equal(true, o.Value);
        }

        [SkippableTheory, MemberData(nameof(Engines))]
        public void A_script_can_be_compiled_and_run_many_times(string name)
        {
            var e = Engine(name);
            for (int i = 0; i < 5; i++)
            {
                var o = EngineHarness.Run(e, Py(name) ? "result = " + i : "return " + i + ";");
                Assert.True(o.Ok); Assert.Equal((long)i, Convert.ToInt64(o.Value));
            }
        }
    }
}
