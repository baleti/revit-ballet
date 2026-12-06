import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
b=doc.blocks.new("LBL"); b.add_text("BLK",dxfattribs={"height":5}).set_placement((2,3)); b.add_line((0,0),(20,0))
m.add_blockref("LBL",(100,0)); m.add_blockref("LBL",(300,50),dxfattribs={"rotation":90,"xscale":2,"yscale":2})
m.add_text("TOP",dxfattribs={"height":5}).set_placement((0,0))
doc.saveas(d+"/e-blocktext.dxf")
