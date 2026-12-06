// the shipped default: no environment override, no settings file: the new grid, modeless navigators enabled
Environment.SetEnvironmentVariable("REVIT_BALLET_DATAGRID_UI", null);
Environment.SetEnvironmentVariable("REVIT_BALLET_DATAGRID_MODELESS", null);
var bf = System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Static;
string mode = (string)gui.GetMethod("DataGridUiMode", bf).Invoke(null, null);
bool modeless = (bool)gui.GetMethod("DataGridModelessEnabled", bf).Invoke(null, null);
return "mode=" + mode + " modeless=" + modeless;
