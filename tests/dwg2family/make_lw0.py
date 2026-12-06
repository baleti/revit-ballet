import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
doc.layers.add("HEAVY",lineweight=100)   # 1.00 mm layer -> Revit weight 3
m.add_line((0,0),(100,0),dxfattribs={"layer":"HEAVY"})
m.add_line((0,10),(100,10),dxfattribs={"layer":"HEAVY","lineweight":0})    # explicit 0.00 mm override -> weight 1
m.add_line((0,20),(100,20),dxfattribs={"layer":"HEAVY","lineweight":211})  # 2.11 mm override -> weight 5
doc.saveas(d+"/e-lw0.dxf")
