import ezdxf, sys, math
d=sys.argv[1]
# 1. beyond Revit's 20-mile limit (1e9 mm = 1000 km) plus a normal line
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
m.add_line((0,0),(100,0)); m.add_line((1e9,1e9),(1e9+100,1e9)); m.add_text("FAR",dxfattribs={"height":5}).set_placement((1e9,1e9))
doc.saveas(d+"/e-hugecoord.dxf")
# 2. 20000-vertex polyline (a long wiggle)
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
m.add_lwpolyline([(i*2.0, 20*math.sin(i/50.0)) for i in range(20000)])
doc.saveas(d+"/e-manyverts.dxf")
# 3. six nested block levels, text in the innermost
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
b=doc.blocks.new("L6"); b.add_text("DEEP",dxfattribs={"height":5}).set_placement((1,1))
prev="L6"
for lvl in range(5,0,-1):
    nb=doc.blocks.new(f"L{lvl}"); nb.add_blockref(prev,(10,0)); prev=f"L{lvl}"
m.add_blockref("L1",(0,0))
doc.saveas(d+"/e-nest6.dxf")
