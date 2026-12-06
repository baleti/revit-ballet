import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
b=doc.blocks.new("TB"); b.add_attdef("TITLE",(5,5),text="default",dxfattribs={"height":4}); b.add_line((0,0),(100,0))
ins=m.add_blockref("TB",(200,200)); ins.add_attrib("TITLE","Sky-Frame Head",(205,205),dxfattribs={"height":4})
m.add_mtext("{\\fArial|b1;Bold\\fCalibri;} and \\H2x;big\\P2nd line",dxfattribs={"insert":(0,100),"char_height":5})
m.add_text("45%%d  %%p0.5  %%c20",dxfattribs={"height":5}).set_placement((0,150))
doc.saveas(d+"/e-attrib.dxf")
