var dir = System.IO.Path.GetDirectoryName(@"__DLL__");
if (AppDomain.CurrentDomain.GetData("gridlab.resolver") == null) {
  AppDomain.CurrentDomain.SetData("gridlab.resolver", true);
  AppDomain.CurrentDomain.AssemblyResolve += (s, e) => { var n = new System.Reflection.AssemblyName(e.Name).Name; foreach (var d in new[] { dir, System.IO.Path.Combine(dir, "x64") }) { var f = System.IO.Path.Combine(d, n + ".dll"); if (System.IO.File.Exists(f)) return System.Reflection.Assembly.LoadFrom(f); } return null; };
}
var asm = (System.Reflection.Assembly)AppDomain.CurrentDomain.GetData("gridlab.asm");
if (asm == null) { asm = System.Reflection.Assembly.LoadFrom(@"__DLL__"); AppDomain.CurrentDomain.SetData("gridlab.asm", asm); }
var t = asm.GetType("GridLab.RevitProbe");
object res = null;
try { __CALL__ } catch (System.Reflection.TargetInvocationException e) { res = "EXC: " + e.InnerException; } catch (Exception e) { res = "EXC: " + e; }
return res;
