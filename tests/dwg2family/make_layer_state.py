import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
for n in ("ON","OFF","FROZEN","LOCKED"): doc.layers.add(n)
doc.layers.get("OFF").off()
doc.layers.get("FROZEN").freeze()
doc.layers.get("LOCKED").lock()
for i,n in enumerate(("ON","OFF","FROZEN","LOCKED")):
    m.add_line((0,i*10),(100,i*10),dxfattribs={"layer":n})
    m.add_text("T_"+n,dxfattribs={"layer":n,"height":3}).set_placement((120,i*10))
    h=m.add_hatch(color=i+1,dxfattribs={"layer":n,"color":i+1}); h.set_solid_fill(color=i+1)
    h.paths.add_polyline_path([(200,i*10),(210,i*10),(210,i*10+5),(200,i*10+5)],is_closed=True)
doc.saveas(d+"/e-layerstate.dxf")
