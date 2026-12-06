import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=0; m=doc.modelspace()
m.add_line((0,0),(100,0)); m.add_text("U",dxfattribs={"height":10}).set_placement((0,20)); doc.saveas(d+"/e-unitless.dxf")
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
m.add_line((0,0),(50,0)); m.add_point((5,5)); m.add_ellipse((100,100),major_axis=(30,0),ratio=0.5)
m.add_mesh(); m.add_leader([(0,0),(10,10)]); m.add_image_def if False else None
m.add_solid([(0,0),(5,0),(0,5),(5,5)]); m.add_3dface([(0,0,0),(5,0,0),(5,5,0),(0,5,0)])
m.add_xline((0,0),(1,1)); m.add_ray((0,0),(1,0))
doc.saveas(d+"/e-misc.dxf")
