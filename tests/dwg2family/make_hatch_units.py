import ezdxf, sys
d=sys.argv[1]
for name,u,size in (("mm",4,100),("m",6,1),("in",1,4)):
    doc=ezdxf.new("R2010"); doc.units=u; m=doc.modelspace()
    h=m.add_hatch(color=1); h.set_solid_fill(); h.paths.add_polyline_path([(0,0),(size,0),(size,size),(0,size)],is_closed=True)
    m.add_line((0,0),(size,0))
    doc.saveas(f"{d}/e-hatch-{name}.dxf")
