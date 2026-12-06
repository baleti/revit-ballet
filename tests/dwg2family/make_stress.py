import ezdxf, sys
doc = ezdxf.new("R2010"); doc.units = 4; doc.header["$DIMLFAC"] = 1; m = doc.modelspace()
for i in range(300):
    doc.layers.add("L%03d" % i, color=(i % 250) + 1)
    m.add_line((i, 0), (i, 50), dxfattribs={"layer": "L%03d" % i})
for i in range(500):
    m.add_text("T%d" % i, dxfattribs={"height": 3, "insert": ((i % 25) * 20, 60 + (i // 25) * 6), "layer": "L%03d" % (i % 300)})
m.add_mtext(("lorem ipsum dolor sit amet " * 200)[:5000], dxfattribs={"insert": (0, 400), "char_height": 3, "width": 400})
doc.saveas(sys.argv[1] + "/e-stress.dxf")
