import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010", setup=True); doc.units=4; doc.header["$DIMLFAC"]=1.0
for ds in doc.dimstyles: ds.dxf.dimlfac=1.0
doc.layers.add("BL",color=7)
b=doc.blocks.new("OV")
b.add_line((0,0),(100,0),dxfattribs={"layer":"BL"})                       # by layer
b.add_line((0,10),(100,10),dxfattribs={"layer":"BL","color":1})           # red override inside the block
m=doc.modelspace()
m.add_blockref("OV",(0,200))
m.add_blockref("OV",(300,200),dxfattribs={"rotation":30,"xscale":2,"yscale":2})
doc.saveas(d+"/e-blockoverride.dxf")
