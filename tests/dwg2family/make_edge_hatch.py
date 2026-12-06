import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
h=m.add_hatch(color=1,dxfattribs={"color":1}); h.set_solid_fill(color=1)
ep=h.paths.add_edge_path(); ep.add_arc((100,100),50,0,360)
h2=m.add_hatch(color=3,dxfattribs={"color":3}); h2.set_solid_fill(color=3)
ep=h2.paths.add_edge_path(); ep.add_line((300,0),(400,0)); ep.add_arc((400,50),50,270,90); ep.add_line((400,100),(300,100)); ep.add_line((300,100),(300,0))
h3=m.add_hatch(color=5,dxfattribs={"color":5}); h3.set_pattern_fill("ANSI31",color=5,scale=10)
h3.paths.add_polyline_path([(600,0),(700,0),(700,100),(600,100)],is_closed=True)
doc.saveas(d+"/e-edgehatch.dxf")
