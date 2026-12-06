class LabAlc : System.Runtime.Loader.AssemblyLoadContext {
  readonly System.Runtime.Loader.AssemblyDependencyResolver r;
  public LabAlc(string p) : base("gridlab", false) { r = new System.Runtime.Loader.AssemblyDependencyResolver(p); }
  protected override System.Reflection.Assembly Load(System.Reflection.AssemblyName n) { var f = r.ResolveAssemblyToPath(n); return f == null ? null : LoadFromAssemblyPath(f); }
  protected override IntPtr LoadUnmanagedDll(string n) { var f = r.ResolveUnmanagedDllToPath(n); return f == null ? IntPtr.Zero : LoadUnmanagedDllFromPath(f); }
}
var asm = (System.Reflection.Assembly)AppDomain.CurrentDomain.GetData("gridlab.asm");
if (asm == null) { asm = new LabAlc(@"__DLL__").LoadFromAssemblyPath(@"__DLL__"); AppDomain.CurrentDomain.SetData("gridlab.asm", asm); }
var t = asm.GetType("GridLab.RevitProbe");
object res = null;
try { __CALL__ } catch (System.Reflection.TargetInvocationException e) { res = "EXC: " + e.InnerException; } catch (Exception e) { res = "EXC: " + e; }
return res;
