import ezdxf, sys
from ezdxf.enums import TextEntityAlignment, MTextEntityAlignment
d=sys.argv[1]
doc=ezdxf.new("R2010", setup=True); doc.units=4; doc.header["$DIMLFAC"]=1.0
for ds in doc.dimstyles: ds.dxf.dimlfac=1.0
m=doc.modelspace()
# 1. rounded rectangle hatch as an edge path ending in an ARC (seed point must not become a phantom arc)
h=m.add_hatch(color=3,dxfattribs={"color":3}); h.set_solid_fill(color=3)
ep=h.paths.add_edge_path()
ep.add_line((0,0),(80,0)); ep.add_arc((80,10),10,270,360); ep.add_line((90,10),(90,40)); ep.add_line((90,40),(0,40)); ep.add_line((0,40),(0,0))
# 2. circle as a two-vertex polyline with bulge 1
h2=m.add_hatch(color=5,dxfattribs={"color":5}); h2.set_solid_fill(color=5)
h2.paths.add_polyline_path([(200,50,1),(300,50,1)],is_closed=True)
# 3. long MTEXT (> 250 chars: DXF chunks)
long="".join(f"w{i:03d} " for i in range(80)).strip()
m.add_mtext(long,dxfattribs={"insert":(0,200),"char_height":3,"width":400})
# 4. centred TEXT and bottom-centre MTEXT
t=m.add_text("CENTRE",dxfattribs={"height":4}); t.set_placement((500,500),align=TextEntityAlignment.MIDDLE_CENTER)
mt=m.add_mtext("ATTACH",dxfattribs={"insert":(600,600),"char_height":4}); mt.dxf.attachment_point=8
# 5. paper space text (must not appear)
ps=doc.layout("Layout1"); ps.add_text("PAPERONLY",dxfattribs={"height":4}).set_placement((10,10))
# 6. unicode escape
m.add_text("Caf\\U+00E9",dxfattribs={"height":4}).set_placement((0,300))
# 7. ACI 250 and 177 hatches
for i,c in enumerate((250,177)):
    x=1000+i*200; hh=m.add_hatch(color=c,dxfattribs={"color":c}); hh.set_solid_fill(color=c)
    hh.paths.add_polyline_path([(x,0),(x+100,0),(x+100,100),(x,100)],is_closed=True)
doc.saveas(d+"/e-review.dxf")
