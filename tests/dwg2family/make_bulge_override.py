import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; doc.header["$DIMLFAC"]=1.0
doc.layers.add("BU",color=7)
m=doc.modelspace()
m.add_line((0,0),(100,0),dxfattribs={"layer":"BU"})                                              # by layer
m.add_lwpolyline([(0,50,0,0,1),(100,50,0,0,0),(100,100,0,0,0)],format="xyseb",dxfattribs={"layer":"BU","color":3})   # first segment a semicircle (bulge 1), green override
doc.saveas(d+"/e-bulgeoverride.dxf")
