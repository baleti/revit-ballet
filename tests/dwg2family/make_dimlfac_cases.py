import ezdxf, sys
d=sys.argv[1]
for name,hv,ds in (("h100d1",100.0,1.0),("h1d100",1.0,100.0),("h2d2",2.0,2.0)):
    doc=ezdxf.new("R2010", setup=True); doc.units=4
    doc.header["$DIMLFAC"]=hv
    for s in doc.dimstyles: s.dxf.dimlfac=ds
    m=doc.modelspace(); m.add_line((0,0),(100,0)); m.add_text("T",dxfattribs={"height":10}).set_placement((0,20))
    doc.saveas(f"{d}/e-lfac-{name}.dxf")
