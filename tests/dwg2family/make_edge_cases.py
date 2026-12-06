import ezdxf, sys
d=sys.argv[1]
# empty
doc=ezdxf.new("R2010"); doc.saveas(d+"/e-empty.dxf")
# far origin
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
m.add_line((1e7,1e7),(1e7+100,1e7)); m.add_line((0,0),(100,0)); doc.saveas(d+"/e-far.dxf")
# metres
doc=ezdxf.new("R2010"); doc.units=6; m=doc.modelspace()
m.add_line((0,0),(2,0)); m.add_text("M",dxfattribs={"height":0.1}).set_placement((0,1)); doc.saveas(d+"/e-metres.dxf")
# odd layer names
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
for n in ("Wall","A$B","A B","A-B_c"):
    doc.layers.add(n)
m.add_line((0,0),(10,0),dxfattribs={"layer":"Wall"}); m.add_line((0,5),(10,5),dxfattribs={"layer":"A B"})
m.add_line((0,9),(10,9),dxfattribs={"layer":"A$B"}); m.add_line((0,12),(10,12),dxfattribs={"layer":"A-B_c"}); doc.saveas(d+"/e-names.dxf")
# truncated
t=open(d+"/e-names.dxf").read(); open(d+"/e-trunc.dxf","w").write(t[:len(t)//3])
open(d+"/e-zero.dwg","wb").close()
