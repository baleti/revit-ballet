import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010", setup=True); doc.units=4; doc.header["$DIMLFAC"]=1.0
for ds in doc.dimstyles: ds.dxf.dimlfac=1.0
doc.layers.add("WALL",color=7)
m=doc.modelspace()
m.add_line((0,0),(100,0),dxfattribs={"layer":"WALL"})                              # by layer
m.add_line((0,10),(100,10),dxfattribs={"layer":"WALL","color":1})                  # red override
m.add_line((0,20),(100,20),dxfattribs={"layer":"WALL","lineweight":100})           # 1.00 mm override
m.add_line((0,30),(100,30),dxfattribs={"layer":"WALL","linetype":"DASHED"})        # dashed override
m.add_lwpolyline([(0,50),(100,50),(100,80)],dxfattribs={"layer":"WALL","color":3})   # green override polyline (2 segments)
m.add_circle((300,300),20,dxfattribs={"layer":"WALL","color":5})   # blue override circle
m.add_arc((400,300),30,0,90,dxfattribs={"layer":"WALL","color":2}) # yellow override arc
m.add_spline([(500,0),(540,40),(580,-20),(620,30)],dxfattribs={"layer":"WALL","color":6})   # magenta override spline
doc.saveas(d+"/e-override.dxf")
