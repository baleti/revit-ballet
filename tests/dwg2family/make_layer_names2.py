import ezdxf, sys
d=sys.argv[1]
cases={"long":["L"*250],"brk":["A[1]"],"brace":["A{B}"],"tilde":["A~B","A_B"],"lead":[" lead"],"uni":["caf\u00e9-\u65e5\u672c"],"mid":["L"*120]}
for k,names in cases.items():
    doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace(); y=0
    for n in names:
        doc.layers.add(n); m.add_line((0,y),(10,y),dxfattribs={"layer":n}); y+=5
    doc.saveas(f"{d}/e-ln-{k}.dxf")
