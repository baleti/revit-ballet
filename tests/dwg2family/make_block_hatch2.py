import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
b=doc.blocks.new("HB2"); h=b.add_hatch(color=3,dxfattribs={"color":3}); h.set_solid_fill(color=3); h.paths.add_polyline_path([(0,0),(100,0),(100,40),(0,40)],is_closed=True)
m.add_blockref("HB2",(1000,0))                                                         # green, as is
m.add_blockref("HB2",(1500,0),dxfattribs={"rotation":90,"xscale":2,"yscale":2})        # rotated 90, scaled 2 (still axis-aligned)
doc.saveas(d+"/e-blockhatch2.dxf")
