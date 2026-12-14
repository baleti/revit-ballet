param([int]$Port=23717,[string]$Step="open")
$tok=(Get-Content "$env:APPDATA\revit-ballet\runtime\network\token" -Raw).Trim()
if($Step -eq "open"){
$code=@'
import clr
clr.AddReference("RevitAPI")
from Autodesk.Revit.DB import *
app=uiapp.Application
d=app.NewProjectDocument(UnitSystem.Metric)
p=r"C:\ci\dwg2family\proj-load.rvt"
import os
if os.path.exists(p): os.remove(p)
d.SaveAs(p)
d.Close(False)
uiapp.OpenAndActivateDocument(p)
result=uiapp.ActiveUIDocument.Document.Title
'@
} elseif($Step -eq "place"){
$code=@'
import clr
clr.AddReference("RevitAPI")
from Autodesk.Revit.DB import *
doc=uiapp.ActiveUIDocument.Document
fam=[f for f in FilteredElementCollector(doc).OfClass(Family) if f.Name=="projfam"][0]
sym=doc.GetElement(list(fam.GetFamilySymbolIds())[0])
view=[v for v in FilteredElementCollector(doc).OfClass(ViewPlan) if not v.IsTemplate][0]
t=Transaction(doc,"place"); t.Start()
if not sym.IsActive: sym.Activate()
doc.Create.NewFamilyInstance(XYZ(0,0,0),sym,view)
t.Commit()
result="placed"
'@
} elseif($Step -eq "geometry"){
$code=@'
import clr
clr.AddReference("RevitAPI")
from Autodesk.Revit.DB import *
doc=uiapp.ActiveUIDocument.Document
fam=[f for f in FilteredElementCollector(doc).OfClass(Family) if f.Name=="projfam"][0]
fd=doc.EditFamily(fam)
try:
    n=lambda t: FilteredElementCollector(fd).OfClass(t).GetElementCount()
    result="projfam in project: curveElements=%d regions=%d texts=%d" % (n(CurveElement),n(FilledRegion),n(TextNote))
finally:
    fd.Close(False)
'@
} else {
$code=@'
import clr
clr.AddReference("RevitAPI")
from Autodesk.Revit.DB import *
doc=uiapp.ActiveUIDocument.Document
fams=[f.Name for f in FilteredElementCollector(doc).OfClass(Family)]
inst=FilteredElementCollector(doc).OfClass(FamilyInstance).GetElementCount()
syms=FilteredElementCollector(doc).OfClass(FamilySymbol).GetElementCount()
result="doc=%s families_named_projfam=%d instances=%d symbols=%d" % (doc.Title, fams.count("projfam"), inst, syms)
'@
}
$body=@{engine="cpython3";code=$code;timeoutMs=60000;wait=60000}|ConvertTo-Json
$f="$env:TEMP\proj-job.json"; [IO.File]::WriteAllText($f,$body,(New-Object Text.UTF8Encoding $false))
$r=curl.exe -sk -m 90 -X POST -H "X-Auth-Token: $tok" -H "Content-Type: application/json" --data-binary "@$f" "https://127.0.0.1:$Port/v1/jobs"
$j=$r | ConvertFrom-Json; "state=$($j.state) value=$($j.value.text) err=$($j.error.message)"
