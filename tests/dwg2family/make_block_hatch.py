import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
b=doc.blocks.new("HB"); h=b.add_hatch(color=3,dxfattribs={"color":3}); h.set_solid_fill(color=3); h.paths.add_polyline_path([(0,0),(100,0),(100,100),(0,100)],is_closed=True)
m.add_blockref("HB",(500,0))
t=m.add_hatch(color=1,dxfattribs={"color":1}); t.set_solid_fill(color=1); t.paths.add_polyline_path([(0,0),(100,0),(100,100),(0,100)],is_closed=True)
doc.saveas(d+"/e-blockhatch.dxf")
