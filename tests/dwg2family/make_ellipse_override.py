import ezdxf, sys, math
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; doc.header["$DIMLFAC"]=1.0
doc.layers.add("EL",color=7)
m=doc.modelspace()
m.add_line((0,0),(100,0),dxfattribs={"layer":"EL"})
m.add_ellipse((300,50),major_axis=(40,0),ratio=0.5,dxfattribs={"layer":"EL","color":3})                                   # full ellipse, green
m.add_ellipse((300,200),major_axis=(40,0),ratio=0.5,start_param=0,end_param=math.pi/2,dxfattribs={"layer":"EL","color":5})  # quarter ellipse, blue
doc.saveas(d+"/e-ellipseoverride.dxf")
