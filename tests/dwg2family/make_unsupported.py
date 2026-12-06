import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
m.add_line((0,0),(100,0))
m.add_wipeout([(0,10),(50,10),(50,40),(0,40)])
m.add_mesh().dxf.subdivision_levels=0
mesh=m.add_mesh()
with mesh.edit_data() as md:
    md.vertices=[(0,0,0),(10,0,0),(10,10,0)]; md.faces=[[0,1,2]]
doc.saveas(d+"/e-unsupported.dxf")
