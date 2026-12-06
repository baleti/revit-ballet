import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010", setup=True); doc.units=4; doc.header["$DIMLFAC"]=1.0
for ds in doc.dimstyles: ds.dxf.dimlfac=1.0
m=doc.modelspace()
m.add_line((0,0),(500,0)); m.add_line((0,0),(0,300))
dim=m.add_linear_dim(base=(0,-60),p1=(0,0),p2=(500,0),dimstyle="EZDXF"); dim.render()
dim2=m.add_aligned_dim(p1=(0,0),p2=(0,300),distance=-60,dimstyle="EZDXF"); dim2.render()
m.add_circle((300,150),40); dim3=m.add_radius_dim(center=(300,150),radius=40,angle=45,dimstyle="EZDXF"); dim3.render()
doc.saveas(d+"/e-dims.dxf")
