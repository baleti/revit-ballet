import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
h=m.add_hatch(color=1,dxfattribs={"color":1}); h.set_solid_fill(color=1)
h.paths.add_polyline_path([(0,0),(100,100),(100,0),(0,100)],is_closed=True)   # bow-tie
h2=m.add_hatch(color=2,dxfattribs={"color":2}); h2.set_solid_fill(color=2)
h2.paths.add_polyline_path([(200,0),(300,0),(300,0),(200,0)],is_closed=True)  # zero area
h3=m.add_hatch(color=3,dxfattribs={"color":3}); h3.set_solid_fill(color=3)
h3.paths.add_polyline_path([(400,0),(500,0),(500,100),(400,100)],is_closed=True)
h4=m.add_hatch(color=4,dxfattribs={"color":4}); h4.set_solid_fill(color=4)
h4.paths.add_polyline_path([(450,50),(550,50),(550,150),(450,150)],is_closed=True)  # overlaps h3
for i in range(3): m.add_line((0,300),(100,300))     # duplicate lines
m.add_text("",dxfattribs={"height":5}).set_placement((0,400))
m.add_text("  ",dxfattribs={"height":5}).set_placement((0,420))
doc.saveas(d+"/e-bad.dxf")
