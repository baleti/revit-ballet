import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2000"); doc.units=4; doc.encoding="cp1252"
m=doc.modelspace()
m.add_line((0,0),(100,0))
m.add_text("Caf\u00e9 m\u00fcnchen",dxfattribs={"height":5}).set_placement((0,10))
doc.saveas(d+"/e-cp1252.dxf")
raw=open(d+"/e-cp1252.dxf","rb").read()
print("raw 0xE9 present:", b"\xe9" in raw, "| escape form present:", b"\\U+00E9" in raw)
