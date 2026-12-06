import ezdxf, sys, random
d=sys.argv[1]; random.seed(2)
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
for i in range(1000):
    m.add_text(f"T{i}",dxfattribs={"height":random.choice([3,5,8])}).set_placement((random.uniform(0,3000),random.uniform(0,3000)))
for i in range(500):
    x,y=random.uniform(0,3000),random.uniform(0,3000)
    h=m.add_hatch(color=1+i%7,dxfattribs={"color":1+i%7}); h.set_solid_fill(color=1+i%7)
    h.paths.add_polyline_path([(x,y),(x+20,y),(x+20,y+20),(x,y+20)],is_closed=True)
doc.saveas(d+"/e-volume.dxf")
