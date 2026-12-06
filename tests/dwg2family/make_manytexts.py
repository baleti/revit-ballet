import ezdxf, sys
n = int(sys.argv[2])
doc = ezdxf.new("R2010"); doc.units = 4; doc.header["$DIMLFAC"] = 1; m = doc.modelspace()
m.add_line((0, 0), (100, 0))
for i in range(n):
    m.add_text("T%d" % i, dxfattribs={"height": 3, "insert": ((i % 100) * 20, 10 + (i // 100) * 6)})
doc.saveas("%s/e-texts%d.dxf" % (sys.argv[1], n))
