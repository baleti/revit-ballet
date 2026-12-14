param([int]$Port=23717)
$tok=(Get-Content "$env:APPDATA\revit-ballet\runtime\network\token" -Raw).Trim()
$code=@'
import clr
clr.AddReference("RevitAPI")
from Autodesk.Revit.DB import *
res=[]
import os
for f in sorted(os.listdir(r"C:\ci\dwg2family")):
    if not (f.endswith(".rfa") or f.endswith(".rfa.bak")) or "bakcheck" in f: continue
    p=os.path.join(r"C:\ci\dwg2family",f)
    if f.endswith(".bak"):
        import shutil
        shutil.copyfile(p, p[:-4]+".bakcheck.rfa"); p=p[:-4]+".bakcheck.rfa"; f=f+"(as .rfa)"
    try:
        d=uiapp.Application.OpenDocumentFile(p)
        try:
            n=lambda t: FilteredElementCollector(d).OfClass(t).GetElementCount()
            w=len(list(d.GetWarnings()))
            res.append("%s ok curves=%d regions=%d texts=%d imports=%d warnings=%d" % (f,n(CurveElement),n(FilledRegion),n(TextNote),n(ImportInstance),w))
        finally:
            d.Close(False)
            if "bakcheck" in p: os.remove(p)
    except Exception as e:
        res.append("%s FAIL %s" % (f,str(e)[:80]))
result="\n".join(res)
'@
$body=@{engine="cpython3";code=$code;timeoutMs=300000;wait=280000}|ConvertTo-Json
$f="$env:TEMP\sweep-job.json"; [IO.File]::WriteAllText($f,$body,(New-Object Text.UTF8Encoding $false))
$r=curl.exe -sk -m 290 -X POST -H "X-Auth-Token: $tok" -H "Content-Type: application/json" --data-binary "@$f" "https://127.0.0.1:$Port/v1/jobs"
($r | ConvertFrom-Json).value.text
($r | ConvertFrom-Json).error.message
