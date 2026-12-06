import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
names=["L"*250, "A[1]", "A{B}", "A;B", "A<B>", "A?B", "A`B", "A~B", "A_B", " lead", "caf\u00e9-\u65e5\u672c", "A\\B"]
y=0
for n in names:
    try:
        doc.layers.add(n)
        m.add_line((0,y),(10,y),dxfattribs={"layer":n}); y+=5
    except Exception as e: print("skip",repr(n),e)
doc.saveas(d+"/e-layers.dxf")
