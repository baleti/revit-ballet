import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
h=m.add_hatch(color=1,dxfattribs={"color":1}); h.set_solid_fill(color=1)
h.paths.add_polyline_path([(0,0),(100,100),(100,0),(0,100)],is_closed=True)   # bow-tie: the import drops the face
m.add_text("  ",dxfattribs={"height":5}).set_placement((0,200))              # blank text: skipped
doc.saveas(d+"/e-zero-content.dxf")
