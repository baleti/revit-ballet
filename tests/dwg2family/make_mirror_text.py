import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
b=doc.blocks.new("LBL"); b.add_text("MIR",dxfattribs={"height":5}).set_placement((2,3)); b.add_line((0,0),(20,0))
m.add_blockref("LBL",(100,0),dxfattribs={"xscale":-1})
m.add_blockref("LBL",(100,100),dxfattribs={"yscale":-1})
m.add_blockref("LBL",(300,0),dxfattribs={"xscale":-2,"yscale":-2,"rotation":30})
doc.saveas(d+"/e-mirror.dxf")
