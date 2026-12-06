import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
for i,c in enumerate((30,100,200)):
    h=m.add_hatch(color=c,dxfattribs={"color":c}); h.set_solid_fill(color=c)
    x=i*200; h.paths.add_polyline_path([(x,0),(x+100,0),(x+100,100),(x,100)],is_closed=True)
doc.saveas(d+"/e-aci.dxf")
